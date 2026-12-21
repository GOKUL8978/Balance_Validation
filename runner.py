"""BAI2 current-day balance automation - transaction rounds.

Round n = the BAI_n transaction of EVERY account, dropped together. The next round starts only after the
current round is complete (file in S3 + DynamoDB updated) and every transaction has been validated."""
import argparse, logging, os, random, shutil, sys, time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import yaml
from bai2_builder import build_bai2, make_filename, parse_bai_cell, resolve_amount
from excel_io import TestSheet
from formula import evaluate
import report

log = logging.getLogger("bai2")


@dataclass
class TC:
    r: int
    row: dict
    no: str
    account: str
    window: str
    specs: list = field(default_factory=list)      # parsed BAI_n cells, index 0 = BAI_1
    last: tuple = None                              # (values, entire row) of the latest Balance Control read
    verify: dict = field(default_factory=dict)
    blocked: bool = False
    status: str = ""
    remarks: list = field(default_factory=list)


@dataclass
class Txn:
    tc_no: str
    account: str
    window: str
    round: int
    code: str = ""
    amount: Decimal = None
    source: str = ""
    filename: str = ""
    s3_status: str = ""
    s3_key: str = ""
    status: str = "PENDING"
    pre: dict = field(default_factory=dict)
    post: dict = field(default_factory=dict)
    cols: list = field(default_factory=list)
    remarks: list = field(default_factory=list)
    txn_before: int = 0
    txn_found: bool = False
    bal_changed: bool = False
    txn_check: str = ""
    verify: dict = field(default_factory=dict)
    pre_row: dict = field(default_factory=dict)       # ENTIRE Balance Control row before / after
    post_row: dict = field(default_factory=dict)
    txn_rows: list = field(default_factory=list)      # ENTIRE Transactions table row(s) found


def waves(tcs):
    """An account used by two test cases can't be in the same round (balances would mix) -> later wave."""
    out = []
    for tc in tcs:
        for w in out:
            if tc.account not in {t.account for t in w}:
                w.append(tc); break
        else:
            out.append([tc])
    return out


def aggregates(code, amt, codes):
    """What ONE transaction contributes to each bucket (used by the balance formulas)."""
    if code not in codes:
        raise ValueError(f"BAI code {code} missing from 'bai_codes' in config.yaml")
    spec, z = codes[code], Decimal(0)
    v = {"credits": z, "debits": z, "ach_credits": z, "ach_debits": z, "amount": amt,
         "credit_count": z, "debit_count": z, "ach_credit_count": z, "ach_debit_count": z}
    side = "credit" if spec["type"] == "credit" else "debit"
    v[side + "s"] = amt
    v[side + "_count"] = Decimal(1)
    if spec.get("ach"):
        v["ach_" + side + "s"] = amt
        v["ach_" + side + "_count"] = Decimal(1)
    v["bai_" + code] = amt
    v["net"] = v["credits"] - v["debits"]
    return v


def split(vals):
    """Balance Control read -> (values, entire row)."""
    vals = dict(vals)
    return vals, vals.pop("_row", None) or {}


def flags(cfg, row):
    """Which validation points to verify: config 'validations', overridable per test case (Verify_* columns, Y/N)."""
    base = cfg.get("validations") or {}

    def one(key, col):
        v = row.get(col)
        return str(v).strip().upper() in ("Y", "YES", "TRUE", "1") if v not in (None, "") else bool(base.get(key, True))
    return {"s3": one("s3_file_present", "Verify_S3"), "txn": one("transaction_present", "Verify_Transaction"),
            "bal": one("balance_control", "Verify_Balance")}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default="config.yaml")
    ap.add_argument("--dry-run", action="store_true", help="generate files locally only (no S: drive/AWS)")
    ap.add_argument("--simulate", action="store_true", help="run against an in-memory fake S3/DynamoDB (demo)")
    ap.add_argument("--simulate-bug", action="store_true", help="with --simulate: Balance Control ignores ACH debit counts")
    ap.add_argument("--simulate-missing-txn", action="store_true", help="with --simulate: Transactions table loses BAI 475 records")
    ap.add_argument("--seed", type=int, help="seed for random amounts (re-run the same amounts)")
    ap.add_argument("--only", help="comma separated Test case No. list")
    a = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    cfg = yaml.safe_load(open(a.config, encoding="utf-8"))
    xl, fd, amap, dcfg = cfg["excel"], cfg["file_drop"], cfg["attribute_map"], cfg["dynamodb"]
    validated = [(m["key"], m["sheet_column"], m.get("kind", "amount")) for m in amap if m.get("validate")]
    seed = a.seed if a.seed is not None else cfg["random_amount"].get("seed") or int(time.time())
    rng = random.Random(seed)
    mode = "SIMULATION" if a.simulate else "DRY-RUN" if a.dry_run else "LIVE"

    report.set_format((cfg.get("report") or {}).get("thousands_separator", False))
    sheet = TestSheet(xl["input_file"], xl.get("sheet"))
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = Path(xl["output_dir"]) / f"Run_{run_id}"                 # one folder per run: report + results + BAI2 files
    bai_dir = out_dir / "bai2_files"; bai_dir.mkdir(parents=True, exist_ok=True)
    fh = logging.FileHandler(out_dir / "run.log", encoding="utf-8")        # everything of this run stays in its folder
    fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s")); logging.getLogger().addHandler(fh)
    shutil.copy2(a.config, out_dir / "config_used.yaml")                  # exact settings used for this run
    local = a.dry_run or a.simulate
    drop_dir = bai_dir if local else Path(fd["s_drive_folder"])
    drop_dir.mkdir(parents=True, exist_ok=True)

    poll_s3, poll_db = cfg["s3"]["poll_seconds"], dcfg["poll_seconds"]
    if a.simulate:
        from simulate import FakeBackend
        fake = FakeBackend(cfg, drop_dir, a.simulate_bug, a.simulate_missing_txn)
        s3, ddb, txr, poll_s3, poll_db = fake.s3, fake.ddb, fake.txr, 0, 0
        cfg["s3"]["timeout_seconds"] = dcfg["timeout_seconds"] = 1      # simulation: don't wait for real timeouts
    elif not a.dry_run:
        from aws_clients import DynamoReader, S3Checker, TransactionReader
        s3, ddb = S3Checker(cfg["aws"], cfg["s3"]), DynamoReader(cfg["aws"], dcfg["balance_control"], amap)
        txr = TransactionReader(cfg["aws"], dcfg["transactions"])
    else:
        s3 = ddb = txr = None
    tol = Decimal(str(dcfg.get("tolerance", 0.005)))

    only = set(a.only.split(",")) if a.only else None
    tcs, txns = [], []
    for r, row in sheet.rows():
        if only and str(row["Test case No."]) not in only:
            continue
        tc = TC(r, row, str(row["Test case No."]), str(row["Account No"]).strip(), str(row.get("Processing_Window") or ""))
        tc.verify = flags(cfg, row)
        try:
            for i in range(1, xl["bai_columns"] + 1):
                cell = row.get(f"BAI_{i}")
                if cell in (None, ""):
                    break                                   # transactions must be contiguous BAI_1..BAI_n
                tc.specs.append(parse_bai_cell(cell))
            if not tc.specs:
                raise ValueError("No BAI_1 value supplied")
        except Exception as e:
            tc.blocked, tc.status = True, "ERROR"; tc.remarks.append(str(e)); log.error("TC %s: %s", tc.no, e)
        tcs.append(tc)

    run = {"Run ID": run_id, "Mode": mode, "Amount seed": seed, "Started": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    out_xlsx, out_html = out_dir / f"Results_{run_id}.xlsx", out_dir / f"Report_{run_id}.html"

    written = []                                                          # BAI2 files generated in this run
    meta = dict(pad=txr.padded if txr else None, s3_loc=f"s3://{cfg['s3']['bucket']}/", bai_dir="bai2_files", files=written, field_detail=(cfg.get("report") or {}).get("field_detail", "all"),
                show_rows=(cfg.get("report") or {}).get("show_rows", True))
    pool = ThreadPoolExecutor(max_workers=(cfg.get("scale") or {}).get("max_workers", 8))   # parallel S3/DynamoDB reads

    def summaries():
        res, grouped = [], {}
        for t in txns:
            grouped.setdefault(t.tc_no, []).append(t)
        for tc in tcs:
            mine = grouped.get(tc.no, [])
            st = ("ERROR" if tc.status == "ERROR" or any(t.status == "ERROR" for t in mine) else
                  "FAIL" if any(t.status in ("FAIL", "SKIPPED") for t in mine) else
                  "DRY-RUN" if mine and all(t.status == "DRY-RUN" for t in mine) else
                  "UNVERIFIED" if mine and all(t.status == "UNVERIFIED" for t in mine) else
                  "PASS" if mine and all(t.status == "PASS" for t in mine) else "PENDING")
            res.append(dict(no=tc.no, account=tc.account, window=tc.window, status=st, total=len(mine),
                            passed=sum(t.status == "PASS" for t in mine), failed=sum(t.status in ("FAIL", "ERROR") for t in mine),
                            remarks="; ".join(tc.remarks + [f"Txn {t.round}: " + "; ".join(t.remarks) for t in mine if t.remarks and t.status in ("FAIL", "ERROR")])))
        return res

    def publish():
        s = summaries()
        for tc, sm in zip(tcs, s):
            sheet.result(tc.r, xl["result_column"], sm["status"])
        td = [t.__dict__ for t in txns]
        report.excel(sheet, run, s, td, validated, meta); sheet.save(out_xlsx)
        report.html_report(out_html, run, s, td, validated, meta)
        return s

    for wave in waves(tcs):
        n_rounds = max((len(t.specs) for t in wave), default=0)
        for n in range(1, n_rounds + 1):
            log.info("===== Round %d: BAI_%d for %d account(s) =====", n, n, sum(len(t.specs) >= n for t in wave))
            rnd = []
            for tc in (t for t in wave if len(t.specs) >= n and t.status != "ERROR"):
                x = Txn(tc.no, tc.account, tc.window, n, verify=tc.verify)
                txns.append(x)
                if tc.blocked:
                    x.status = "SKIPPED"; x.remarks.append("Earlier transaction failed to complete; not executed"); continue
                try:
                    spec = tc.specs[n - 1]
                    x.code = spec["code"]
                    x.amount, x.source = resolve_amount(spec, rng, cfg["random_amount"], cfg["bai_codes"].get(x.code, {}))
                    sheet.put(tc.r, f"BAI_{n}", f"{x.code}:{x.amount:.2f}")      # amount actually used, written back to the sheet
                    sheet.put(tc.r, f"Amount_{n}", x.amount)
                    rnd.append((tc, x))
                except Exception as e:
                    x.status = "ERROR"; x.remarks.append(f"Setup: {e}"); tc.blocked = True; log.error("TC %s txn %d: %s", tc.no, n, e)
            if ddb:                                                     # baseline = latest actual DynamoDB state (parallel reads)
                def base(p):
                    tc, x = p
                    try:
                        if x.verify["bal"]:
                            x.pre, x.pre_row = tc.last or split(ddb.fetch(tc.row))
                        if x.verify["txn"]:
                            x.txn_before = txr.count_before(tc.row, x.code, x.amount)     # same transaction already there?
                    except Exception as e:
                        x.status = "ERROR"; x.remarks.append(f"Setup: {e}"); tc.blocked = True
                list(pool.map(base, rnd))
                rnd = [(tc, x) for tc, x in rnd if x.status != "ERROR"]
                if n == 1:
                    for tc, x in rnd:
                        for m in (m for m in amap if x.verify["bal"] and m["key"] in x.pre):
                            sheet.put(tc.r, m["sheet_column"], x.pre[m["key"]], "0" if m.get("kind") == "count" else report.NUM)

            # ---- drop: one file per processing window (file_mode per_round) or one per account
            groups = {}
            for tc, x in rnd:
                groups.setdefault(tc.window if fd.get("file_mode", "per_round") == "per_round" else tc.no, []).append((tc, x))
            size, chunks = fd.get("max_accounts_per_file") or 10 ** 9, []
            for g in groups.values():
                chunks += [g[i:i + size] for i in range(0, len(g), size)]
            for g in chunks:
                try:
                    now = datetime.now()
                    fname = make_filename(fd, now)
                    sub = "" if local else (cfg.get("processing_windows", {}).get(g[0][0].window, {}) or {}).get("drop_subfolder", "")
                    target = drop_dir / sub; target.mkdir(parents=True, exist_ok=True)
                    text = build_bai2([dict(account=tc.account, ref=f"{tc.no}-R{n}", txns=[(x.code, x.amount)], baseline=x.pre) for tc, x in g], fd, now)
                    tmp = target / (fname + ".tmp")                             # write then rename: no half-read file
                    tmp.write_text(text, encoding="ascii"); os.replace(tmp, target / fname)
                    if not local:
                        shutil.copy2(target / fname, bai_dir / fname)           # copy kept in the run folder for the report
                    written.append(fname)
                    for tc, x in g:
                        x.filename = fname
                    log.info("Round %d: dropped %s (%d account(s))", n, fname, len(g)); time.sleep(0.01)
                except Exception as e:
                    for tc, x in g:
                        x.status = "ERROR"; x.remarks.append(f"Drop: {e}"); tc.blocked = True
            if local and not a.simulate:
                for tc, x in rnd:
                    if x.status == "PENDING":
                        x.status = "DRY-RUN"
                continue

            # ---- S3: ONE listing per poll answers for every file of the round
            for tc, x in rnd:
                if x.status == "PENDING" and not x.verify["s3"]:
                    x.s3_status = "SKIPPED"                              # check switched off: go straight to DynamoDB
            pend = [(tc, x) for tc, x in rnd if x.status == "PENDING" and x.verify["s3"]]
            end = time.time() + cfg["s3"]["timeout_seconds"]
            while pend:
                keys = s3.find_many({x.filename for _, x in pend})
                for tc, x in pend:
                    if x.filename in keys:
                        x.s3_status, x.s3_key = "FOUND", keys[x.filename]
                pend = [(tc, x) for tc, x in pend if x.s3_status != "FOUND"]
                if not pend or time.time() >= end:
                    break
                time.sleep(poll_s3)
            for tc, x in pend:
                x.s3_status, x.status = "NOT FOUND", "FAIL"; x.remarks.append("File not found in S3 within timeout"); tc.blocked = True

            # ---- DynamoDB: Transactions table (row present?) + Balance Control table (balances changed?) - parallel
            ready = [(tc, x) for tc, x in rnd if x.status == "PENDING" and x.s3_status in ("FOUND", "SKIPPED")]
            for tc, x in ready:
                if not x.verify["txn"]:
                    x.txn_found, x.txn_check = True, "SKIPPED"
                if not x.verify["bal"]:
                    x.bal_changed = True
            changed_keys = [m["key"] for m in amap if m.get("validate") and m.get("kind") != "date"]
            end = time.time() + dcfg["timeout_seconds"]

            def poll_one(p):
                tc, x = p
                try:
                    if not x.txn_found:
                        rows = txr.appeared(tc.row, x.code, x.amount, x.filename, x.txn_before)
                        if rows:
                            x.txn_found, x.txn_rows = True, rows
                    if not x.bal_changed:
                        x.post, x.post_row = split(ddb.fetch(tc.row))
                        x.bal_changed = any(x.post.get(k) != x.pre.get(k) for k in changed_keys)
                except Exception as e:
                    if f"DynamoDB: {e}" not in x.remarks:
                        x.remarks.append(f"DynamoDB: {e}")
            pend = [(tc, x) for tc, x in ready if not (x.txn_found and x.bal_changed)]
            while pend:
                list(pool.map(poll_one, pend))
                pend = [(tc, x) for tc, x in pend if not (x.txn_found and x.bal_changed)]
                if not pend or time.time() >= end:
                    break
                time.sleep(poll_db)
            for tc, x in ready:
                if x.verify["txn"]:
                    x.txn_check = "FOUND" if x.txn_found else "NOT FOUND"
                    if not x.txn_found:
                        x.remarks.append(f"Transactions table: no row for account {tc.account}, TypeCode {x.code}, amount {report.money(x.amount)}")
                if x.verify["bal"] and not x.bal_changed:
                    x.remarks.append("Balance Control: values did not change within timeout")

            # ---- validate (only the validation points that are switched on)
            order = {m["key"]: i for i, m in enumerate(amap)}
            for tc, x in ready:
                try:
                    ok = x.txn_found and x.bal_changed
                    if x.verify["bal"]:
                        var = {}
                        for m in (m for m in amap if m.get("kind") != "date"):
                            var[f"pre_{m['key']}"] = x.pre.get(m["key"]) or Decimal(0)
                            var[f"act_{m['key']}"] = x.post.get(m["key"]) or Decimal(0)
                        var.update(aggregates(x.code, x.amount, cfg["bai_codes"]))
                        todo = [m for m in amap if m.get("validate")]
                        while todo:                                     # formulas may use exp_<key> of other columns
                            later, progressed = [], False
                            for m in todo:
                                key, kind, act = m["key"], m.get("kind", "amount"), x.post.get(m["key"])
                                if kind == "date":
                                    exp = datetime.now().strftime(m.get("date_format", "%Y-%m-%d"))
                                    good = act is not None and str(act).startswith(exp)
                                else:
                                    try:
                                        exp = evaluate(tc.row.get(f"Formula_{key}") or cfg["formulas"][key], var)
                                    except KeyError:
                                        later.append(m); continue
                                    var[f"exp_{key}"] = exp
                                    good = act is not None and abs(act - exp) <= tol
                                progressed = True
                                x.cols.append(dict(key=key, attr=m["attribute"], label=m["sheet_column"], kind=kind, pre=x.pre.get(key), exp=exp, act=act, ok=good))
                                if not good:
                                    ok = False; x.remarks.append(f"Balance condition - {m['sheet_column']}: expected {report.money(exp, kind)}, actual {report.money(act, kind)}")
                            if later and not progressed:
                                raise ValueError(f"Formula for '{later[0]['key']}' uses an unknown variable (check spelling / circular exp_ reference)")
                            todo = later
                        x.cols.sort(key=lambda c: order[c["key"]])
                        tc.last = (x.post, x.post_row) if x.post else tc.last
                    x.status = "PASS" if ok else "FAIL"
                    if not any(x.verify.values()):
                        x.status = "UNVERIFIED"
                except Exception as e:
                    x.status = "ERROR"; x.remarks.append(f"Validate: {e}"); tc.blocked = True
            if (cfg.get("report") or {}).get("checkpoint_every_round", True):
                publish()                                                        # checkpoint after every round
            log.info("Round %d done: %s", n, {s: sum(x.status == s for _, x in rnd) for s in {x.status for _, x in rnd}})

    run["Finished"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    s = publish()
    pool.shutdown()
    log.info("Report: %s | %s", out_html, out_xlsx)
    sys.exit(0 if all(t["status"] in ("PASS", "DRY-RUN", "UNVERIFIED") for t in s) else 1)


if __name__ == "__main__":
    main()
