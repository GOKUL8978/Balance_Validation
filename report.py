"""Excel + HTML result reports. Every transaction gets a validation-points table:
   S3 Bucket / DynamoDB Transactions table / DynamoDB Balance Control  ->  PASS | FAIL | NOT RUN"""
import html
from collections import defaultdict
from decimal import Decimal
from openpyxl.styles import Alignment, Font, PatternFill

FILL = {"PASS": "C6EFCE", "FAIL": "FFC7CE", "ERROR": "FFC7CE", "SKIPPED": "D9D9D9", "NOT RUN": "D9D9D9", "DRY-RUN": "FFEB9C", "UNVERIFIED": "FFEB9C"}
POINTS = (("s3", "S3 Bucket", "File is present"),
          ("txn", "DynamoDB - Transactions table", "Transaction is present"),
          ("bal", "DynamoDB - Balance Control", "Balance condition"))


NUM = "0.00"                       # Excel number format; "#,##0.00" when report.thousands_separator is true
SEP = ""                           # "," or ""


def set_format(thousands):
    global NUM, SEP
    NUM, SEP = ("#,##0.00", ",") if thousands else ("0.00", "")


def money(v, kind="amount"):
    if v is None:
        return "—"
    if kind == "date":
        return str(v)
    return f"{int(v)}" if kind == "count" else format(v, f"{SEP}.2f")


def cell_text(v):
    """DynamoDB value -> plain text for the report (Decimal without exponent, nested maps/lists as JSON)."""
    if isinstance(v, Decimal):
        return format(v, "f")
    if isinstance(v, (dict, list, set)):
        import json
        return json.dumps(v, default=str, sort_keys=True)
    return "" if v is None else str(v)


def counts(items):
    c = defaultdict(int)
    for i in items:
        c[i["status"]] += 1
    return c


def checks(x, s3_loc="", pad=None):
    """The three validation points of one transaction -> [dict(key, system, check, result, detail)].
    A point that is switched off in config.yaml (validations:) or by a Verify_* column shows SKIPPED."""
    v, out = x.get("verify") or {"s3": True, "txn": True, "bal": True}, []
    # 1) S3 file present
    if not v["s3"]:
        r, d = "SKIPPED", "Verification switched off"
    elif x["s3_status"] == "FOUND":
        r, d = "PASS", f"{s3_loc}{x['s3_key'] or x['filename']}"
    elif x["s3_status"] == "NOT FOUND":
        r, d = "FAIL", f"{x['filename']} not found under {s3_loc} within timeout"
    else:
        r, d = "NOT RUN", ""
    out.append(("s3", r, d))
    # 2) transaction present in the Transactions table
    what = f"account {x['account']}, TypeCode {x['code']}, amount {money(x['amount'])}"
    if pad and x["amount"] is not None:
        what += f" (stored as {pad(x['amount'])})"
    if not v["txn"]:
        r, d = "SKIPPED", "Verification switched off"
    else:
        r = {"FOUND": "PASS", "NOT FOUND": "FAIL"}.get(x["txn_check"], "NOT RUN")
        d = what if r != "NOT RUN" else ""
    out.append(("txn", r, d))
    # 3) balance condition in the Balance Control table
    if not v["bal"]:
        r, d = "SKIPPED", "Verification switched off"
    elif x["cols"]:
        bad = [c["label"] for c in x["cols"] if not c["ok"]]
        if not x["bal_changed"]:
            r, d = "FAIL", "Balance Control did not change within timeout"
        elif bad:
            r, d = "FAIL", f"{len(bad)} of {len(x['cols'])} columns failed: " + ", ".join(bad)
        else:
            r, d = "PASS", f"{len(x['cols'])} columns matched"
    elif x["status"] == "ERROR" and x["s3_status"] in ("FOUND", "SKIPPED"):
        r, d = "ERROR", "; ".join(x["remarks"])
    else:
        r, d = "NOT RUN", ""
    out.append(("bal", r, d))
    return [dict(key=k, system=s, check=c, result=res, detail=det)
            for (k, res, det), (_, s, c) in zip(out, POINTS)]


def file_link(name, meta, e=html.escape):
    """HTML download link to the BAI2 file stored beside the report (bai2_files/<name>)."""
    if name and name in meta.get("files", ()):
        return f"<a href='{e(meta['bai_dir'])}/{e(name)}' download>{e(name)} &#11015;</a>"
    return e(name or "")


def point_counts(txns, s3_loc):
    pc = {k: defaultdict(int) for k, _, _ in POINTS}
    for x in txns:
        for c in checks(x, s3_loc):
            pc[c["key"]][c["result"]] += 1
    return pc


# ---------------------------------------------------------------- Excel
def excel(sheet, run, tcs, txns, validated, meta):
    wb = sheet.wb
    s3_loc = meta["s3_loc"]
    for n in ("Summary", "Transactions", "Validation points", "DynamoDB rows", "Reconciliation"):
        if n in wb.sheetnames:
            del wb[n]
    hdr_font, hdr_fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
    fills = {k: PatternFill("solid", fgColor=v) for k, v in FILL.items()}      # created once, reused for every cell
    bad_fill = fills["FAIL"]
    ws = wb.create_sheet("Summary", 0)
    ws.append(["BAI2 Current-Day Balance Test - Result Summary"]); ws["A1"].font = Font(name="Arial", bold=True, size=14)
    for k, v in run.items():
        ws.append([k, str(v)])
    tc_c, tx_c, pc = counts(tcs), counts(txns), point_counts(txns, s3_loc)
    ws.append([]); ws.append(["Test cases", len(tcs), "Passed", tc_c["PASS"], "Failed", tc_c["FAIL"], "Errors", tc_c["ERROR"]])
    ws.append(["Transactions", len(txns), "Passed", tx_c["PASS"], "Failed", tx_c["FAIL"], "Errors", tx_c["ERROR"], "Skipped", tx_c["SKIPPED"]])
    for k, s, c in POINTS:
        ws.append([f"{s} - {c}", "", "Passed", pc[k]["PASS"], "Failed", pc[k]["FAIL"] + pc[k]["ERROR"], "Not run", pc[k]["NOT RUN"]])
    ws.append([])
    ws.append(["Test case No.", "Account No", "Processing Window", "Transactions", "Passed", "Failed", "Result", "Remarks"])
    hr = ws.max_row                                   # computed once: ws.max_row rescans the sheet on every call
    for c in ws[hr]:
        c.font, c.fill = hdr_font, hdr_fill
    for i, t in enumerate(tcs, hr + 1):
        ws.append([t["no"], t["account"], t["window"], t["total"], t["passed"], t["failed"], t["status"], t["remarks"]])
        ws.cell(i, 7).fill = fills.get(t["status"], fills["DRY-RUN"])
    for col, w in zip("ABCDEFGH", (34, 18, 18, 14, 10, 10, 12, 90)):
        ws.column_dimensions[col].width = w

    # one row per transaction, one column per validation point + balance field columns
    wt = wb.create_sheet("Transactions", 1)
    head = ["Test case No.", "Account No", "Window", "Txn #", "BAI Code", "Amount", "File Name",
            "S3 Bucket - File present", "Transactions table - Transaction present", "Balance Control - Balance condition", "Status", "Remarks"]
    for _, label, _k in validated:
        head += [f"{label} - Before", f"{label} - Expected", f"{label} - Actual"]
    wt.append(head)
    for c in wt[1]:
        c.font, c.fill, c.alignment = hdr_font, hdr_fill, Alignment(wrap_text=True, vertical="center")
    wp = wb.create_sheet("Validation points", 2)
    wp.append(["Test case No.", "Account No", "Txn #", "BAI Code", "Amount", "Validation point", "Check", "Result", "Detail"])
    for c in wp[1]:
        c.font, c.fill = hdr_font, hdr_fill
    r = wp_r = 1
    for t in txns:
        ck = checks(t, s3_loc, meta.get("pad"))
        row = [t["tc_no"], t["account"], t["window"], t["round"], t["code"], float(t["amount"]) if t["amount"] is not None else None,
               t["filename"], ck[0]["result"], ck[1]["result"], ck[2]["result"], t["status"], "; ".join(t["remarks"])]
        by = {c["key"]: c for c in t["cols"]}
        for key, _, _k in validated:
            c = by.get(key)
            row += [float(v) if isinstance(v, Decimal) else v for v in ((c["pre"], c["exp"], c["act"]) if c else (None,) * 3)]
        wt.append(row)
        r += 1
        for col, res in ((8, ck[0]["result"]), (9, ck[1]["result"]), (10, ck[2]["result"]), (11, t["status"])):
            wt.cell(r, col).fill = fills.get(res, fills["DRY-RUN"])
        for i, (key, _, kind) in enumerate(validated):
            for j in range(3):
                wt.cell(r, 13 + 3 * i + j).number_format = "0" if kind == "count" else NUM
            c = by.get(key)
            if c and not c["ok"]:
                wt.cell(r, 15 + 3 * i).fill = bad_fill
        wt.cell(r, 6).number_format = NUM
        if t["filename"] and t["filename"] in meta.get("files", ()):
            wt.cell(r, 7).hyperlink = f"{meta['bai_dir']}/{t['filename']}"        # relative link, opens the BAI2 file
        for c in ck:
            wp.append([t["tc_no"], t["account"], t["round"], t["code"], float(t["amount"]) if t["amount"] is not None else None,
                       c["system"], c["check"], c["result"], c["detail"]])
            wp_r += 1
            wp.cell(wp_r, 5).number_format = NUM
            wp.cell(wp_r, 8).fill = fills.get(c["result"], fills["DRY-RUN"])
    wd = wb.create_sheet("DynamoDB rows", 3)                  # the ENTIRE rows read from DynamoDB, one line per row
    wd.append(["Test case No.", "Account No", "Txn #", "Table", "Row", "Column", "Value"])
    for c in wd[1]:
        c.font, c.fill = hdr_font, hdr_fill
    for t in txns:
        for table, label, row_ in ([("Transactions", f"Row {i}", r) for i, r in enumerate(t["txn_rows"], 1)]
                                   + [("Balance Control", "Before", t["pre_row"]), ("Balance Control", "After", t["post_row"])]):
            for col, val in (row_ or {}).items():
                wd.append([t["tc_no"], t["account"], t["round"], table, label, col, cell_text(val)])
    for col, w in zip("ABCDEFG", (16, 16, 8, 18, 10, 28, 40)):
        wd.column_dimensions[col].width = w
    wd.freeze_panes = "A2"; wd.auto_filter.ref = wd.dimensions
    for i in range(1, len(head) + 1):
        wt.column_dimensions[wt.cell(1, i).column_letter].width = 16
    wt.column_dimensions["G"].width = 38; wt.column_dimensions["L"].width = 60
    wt.freeze_panes = "F2"; wt.auto_filter.ref = wt.dimensions
    for col, w in zip("ABCDEFGHI", (16, 16, 8, 10, 14, 30, 26, 10, 80)):
        wp.column_dimensions[col].width = w
    wp.freeze_panes = "A2"; wp.auto_filter.ref = wp.dimensions


# ---------------------------------------------------------------- HTML
ICON = {"PASS": "&#10004;", "FAIL": "&#10008;", "ERROR": "&#10008;", "SKIPPED": "&#8631;", "NOT RUN": "&ndash;",
        "UNVERIFIED": "?", "DRY-RUN": "&hellip;", "PENDING": "&hellip;"}
LIGHT = "--bg:#f3f5f9;--card:#fff;--tx:#18202c;--mut:#5d6b7f;--bd:#e2e7ef;--acc:#2457c5;--hov:#eef3fc;--ok:#0a7d4b;--okb:#dcf5e8;--bad:#b3261e;--badb:#fde5e2;--warn:#965a00;--warnb:#fdf0cf;--sh:0 1px 2px rgba(16,24,40,.06),0 1px 3px rgba(16,24,40,.08)"
DARK = "--bg:#0e131a;--card:#161d27;--tx:#e6ebf2;--mut:#93a1b5;--bd:#263243;--acc:#79a6ff;--hov:#1c2635;--ok:#5fe0a1;--okb:#0f3a2a;--bad:#ff9a92;--badb:#4a1612;--warn:#f2c36b;--warnb:#43300a;--sh:0 1px 2px rgba(0,0,0,.5)"
CSS = ":root{" + LIGHT + "}\n@media(prefers-color-scheme:dark){:root:not([data-theme=light]){" + DARK + "}}\n:root[data-theme=dark]{" + DARK + "}\n" + """
*{box-sizing:border-box}html{color-scheme:light dark}:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
body{font:14px/1.5 -apple-system,'Segoe UI',Roboto,Arial,sans-serif;background:var(--bg);color:var(--tx);margin:0;transition:background .2s,color .2s}
.wrap{max-width:1240px;margin:auto;padding:0 24px 40px}
.top{display:flex;align-items:flex-start;gap:16px;padding:22px 0 10px;flex-wrap:wrap}.top h1{font-size:22px;margin:0;flex:1}
.theme{border:1px solid var(--bd);background:var(--card);color:var(--tx);border-radius:99px;padding:6px 14px;cursor:pointer;font:inherit;box-shadow:var(--sh)}
.theme:hover{background:var(--hov)}
.meta{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px}.meta span{background:var(--card);border:1px solid var(--bd);border-radius:99px;padding:2px 11px;color:var(--mut);font-size:12px}.meta b{color:var(--tx);font-weight:600}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:14px}
.kpi{background:var(--card);border:1px solid var(--bd);border-left:4px solid var(--bd);border-radius:12px;padding:12px 14px;box-shadow:var(--sh)}
.kpi b{display:block;font-size:26px;line-height:1.2}.kpi span{color:var(--mut);font-size:12px}.kpi.ok{border-left-color:var(--ok)}.kpi.bad{border-left-color:var(--bad)}.kpi.acc{border-left-color:var(--acc)}
.bar{display:flex;height:8px;border-radius:99px;overflow:hidden;background:var(--bd);margin:0 0 18px}.seg.ok{background:var(--ok)}.seg.bad{background:var(--bad)}.seg.na{background:var(--warn)}
.tools{position:sticky;top:0;z-index:5;background:var(--bg);padding:8px 0;display:flex;gap:6px;flex-wrap:wrap}
.tools button,.tools input{border:1px solid var(--bd);background:var(--card);color:var(--tx);padding:7px 13px;border-radius:9px;font:inherit}.tools button{cursor:pointer}.tools button:hover{background:var(--hov)}.tools input{min-width:240px}
.badge{display:inline-block;padding:2px 10px;border-radius:99px;font-size:12px;font-weight:700;white-space:nowrap;text-align:center}
.PASS{background:var(--okb);color:var(--ok)}.FAIL,.ERROR{background:var(--badb);color:var(--bad)}.SKIPPED,.DRY-RUN,.NOTRUN,.PENDING,.UNVERIFIED{background:var(--warnb);color:var(--warn)}
.row{display:grid;grid-template-columns:1.1fr 1.3fr .6fr 1.5fr 1fr 110px;gap:10px;align-items:center;padding:10px 16px}
.hd{color:var(--mut);font-size:12px;font-weight:600;padding-bottom:4px;padding-top:0}
details.tcd{background:var(--card);border:1px solid var(--bd);border-radius:12px;margin-bottom:8px;overflow:hidden;box-shadow:var(--sh)}
details.tcd>summary{cursor:pointer;list-style:none}details.tcd>summary::-webkit-details-marker{display:none}
details.tcd>summary>b::before{content:'\\25B8  ';color:var(--mut)}details.tcd[open]>summary>b::before{content:'\\25BE  '}
details.tcd[open]>summary{border-bottom:1px solid var(--bd);background:var(--hov)}details.tcd>summary:hover{background:var(--hov)}
details.tcd.bad{border-left:4px solid var(--bad)}details.tcd.ok{border-left:4px solid var(--ok)}
.pts{display:flex;gap:5px}.chip{font-size:11px;font-weight:700;padding:1px 8px;border-radius:6px}
.chip.ok{background:var(--okb);color:var(--ok)}.chip.bad{background:var(--badb);color:var(--bad)}.chip.na{background:var(--warnb);color:var(--warn)}
.mut{color:var(--mut)}.hist{padding:8px 0 4px}.hist h4{margin:4px 16px 6px;font-size:13px;color:var(--mut);text-transform:uppercase;letter-spacing:.04em}
.tx{border-top:1px solid var(--bd);padding:10px 0}.tx:first-of-type{border-top:0}
.txh{display:flex;gap:14px;align-items:center;flex-wrap:wrap;padding:0 16px 6px}.txh .f{font-family:Consolas,monospace;font-size:12px;color:var(--mut)}
table{border-collapse:collapse;width:calc(100% - 32px);margin:4px 16px 10px}th,td{padding:6px 10px;border-bottom:1px solid var(--bd);text-align:right}
th:first-child,td:first-child{text-align:left}th{color:var(--mut);font-weight:600;font-size:12px;background:var(--hov)}tbody tr:hover td{background:var(--hov)}tr.bad td{background:var(--badb)}
table.vp td,table.vp th{text-align:left}table.vp td:nth-child(3){text-align:center;width:120px}
details.fd{margin:0 16px 6px}details.fd>summary{cursor:pointer;color:var(--acc);font-size:13px;font-weight:600;padding:4px 0}details.fd table{width:100%;margin:4px 0 10px}
table.kv th,table.kv td{text-align:left}table.kv td:first-child{font-family:Consolas,monospace;font-size:12px;width:240px}table.kv tr.chg td{background:var(--warnb)}
a{color:var(--acc)}.note{color:var(--bad);padding:0 16px 6px}.foot{color:var(--mut);font-size:12px;text-align:center;margin-top:24px}
@media(max-width:820px){.row{grid-template-columns:1fr 1fr}.hd{display:none}}
""".replace("\\\\25", "\\25")

JS = """function f(m){document.querySelectorAll('.tcd').forEach(s=>s.style.display=(m=='all'||s.classList.contains('bad'))?'':'none')}
function ex(o){document.querySelectorAll('.tcd').forEach(d=>{if(d.style.display!='none')d.open=o})}
function q(v){v=v.toLowerCase();document.querySelectorAll('.tcd').forEach(s=>s.style.display=s.dataset.s.includes(v)?'':'none')}
var T=['auto','light','dark'],L={auto:'Theme: Auto',light:'Theme: Light',dark:'Theme: Dark'};
function ap(t){var r=document.documentElement;t=='auto'?r.removeAttribute('data-theme'):r.dataset.theme=t;var b=document.getElementById('th');if(b)b.textContent=L[t]}
function cy(){var c='auto';try{c=localStorage.getItem('bai2-theme')||'auto'}catch(e){}var n=T[(T.indexOf(c)+1)%3];try{localStorage.setItem('bai2-theme',n)}catch(e){}ap(n)}
(function(){var c='auto';try{c=localStorage.getItem('bai2-theme')||'auto'}catch(e){}ap(c)})();"""
HEAD_JS = "try{var t=localStorage.getItem('bai2-theme');if(t&&t!='auto')document.documentElement.dataset.theme=t}catch(e){}"


def badge(s):
    return f"<span class='badge {s.replace(' ', '')}'>{ICON.get(s, '')} {s}</span>"


def agg_points(txs, s3_loc, pad):
    """Per test case: one chip per validation point (all passed / any failed / skipped or not run)."""
    res = {k: [] for k, _, _ in POINTS}
    for x in txs:
        for c in checks(x, s3_loc, pad):
            res[c["key"]].append(c["result"])
    chips = []
    for (k, _, _), short in zip(POINTS, ("S3 file", "Txn row", "Balance")):
        r = res[k]
        if any(v in ("FAIL", "ERROR") for v in r):
            chips.append(f"<span class='chip bad'>&#10008; {short}</span>")
        elif r and all(v == "PASS" for v in r):
            chips.append(f"<span class='chip ok'>&#10004; {short}</span>")
        else:
            chips.append(f"<span class='chip na'>&#8631; {short}</span>")
    return "<span class='pts'>" + "".join(chips) + "</span>"


def rows_html(x, e):
    """The ENTIRE rows read from DynamoDB: matched Transactions row(s) and the Balance Control row before / after."""
    o = []
    if x["txn_rows"]:
        n = len(x["txn_rows"])
        cols = list(dict.fromkeys(k for r in x["txn_rows"] for k in r))
        o.append(f"<details class='fd' open><summary>Transactions table - row read from DynamoDB ({n} match{'es' if n > 1 else ''})</summary>"
                 "<table class='kv'><tr><th>Column</th>" + "".join(f"<th>Row {i}</th>" for i in range(1, n + 1)) + "</tr>")
        for k in cols:
            o.append(f"<tr><td>{e(k)}</td>" + "".join(f"<td>{e(cell_text(r.get(k)))}</td>" for r in x["txn_rows"]) + "</tr>")
        o.append("</table></details>")
    if x["pre_row"] or x["post_row"]:
        cols = list(dict.fromkeys(list(x["pre_row"]) + list(x["post_row"])))
        o.append("<details class='fd' open><summary>Balance Control table - row read from DynamoDB (changed values highlighted)</summary>"
                 "<table class='kv'><tr><th>Column</th><th>Before</th><th>After</th></tr>")
        for k in cols:
            b, a = cell_text(x["pre_row"].get(k)), cell_text(x["post_row"].get(k))
            o.append(f"<tr class='{'chg' if b != a else ''}'><td>{e(k)}</td><td>{e(b)}</td><td>{e(a)}</td></tr>")
        o.append("</table></details>")
    return "".join(o)


def html_report(path, run, tcs, txns, validated, meta):
    e, s3_loc, fd_mode, pad = html.escape, meta["s3_loc"], meta.get("field_detail", "all"), meta.get("pad")
    tc_c, tx_c = counts(tcs), counts(txns)
    n_ok, n_bad = tc_c["PASS"], tc_c["FAIL"] + tc_c["ERROR"]
    n_other = len(tcs) - n_ok - n_bad
    rate = f"{100 * n_ok // len(tcs)}%" if tcs else "-"
    o = [f"<!doctype html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'>"
         f"<title>BAI2 Balance Test Report</title><script>{HEAD_JS}</script><style>{CSS}</style></head><body><div class='wrap'>",
         "<div class='top'><h1>BAI2 Current-Day Balance Test Report</h1><button class='theme' id='th' onclick='cy()'>Theme: Auto</button></div>",
         "<div class='meta'>" + "".join(f"<span>{e(k)}: <b>{e(str(v))}</b></span>" for k, v in run.items()) + "</div><div class='kpis'>"]
    for lab, val, cls in (("Test cases", len(tcs), "acc"), ("Passed", n_ok, "ok"), ("Failed", n_bad, "bad" if n_bad else ""),
                          ("Pass rate", rate, "ok" if n_ok and not n_bad else "bad" if n_bad else ""),
                          ("Transactions passed", f"{tx_c['PASS']}/{len(txns)}", "acc")):
        o.append(f"<div class='kpi {cls}'><b>{val}</b><span>{e(lab)}</span></div>")
    tot = max(len(tcs), 1)
    o.append("</div><div class='bar'>" + "".join(f"<div class='seg {c}' style='flex:{n / tot}'></div>"
                                                 for c, n in (("ok", n_ok), ("bad", n_bad), ("na", n_other)) if n) + "</div>")
    o.append("<div class='tools'><button onclick=\"f('all')\">All</button><button onclick=\"f('bad')\">Failures only</button>"
             "<button onclick='ex(true)'>Expand all</button><button onclick='ex(false)'>Collapse all</button>"
             "<input placeholder='Search test case or account' oninput='q(this.value)'></div>")
    o.append("<div class='row hd'><span>Test case</span><span>Account</span><span>Window</span><span>Validation points</span><span>Transactions passed</span><span>Result</span></div>")
    by = defaultdict(list)
    for x in txns:
        by[x["tc_no"]].append(x)
    for t in tcs:
        key = e(f"{t['no']} {t['account']}".lower())
        o.append(f"<details class='tcd {'ok' if t['status'] == 'PASS' else 'bad'}' data-s='{key}'><summary class='row'><b>{e(t['no'])}</b>"
                 f"<span>{e(str(t['account']))}</span><span class='mut'>{e(str(t['window'] or '-'))}</span>"
                 f"{agg_points(by[t['no']], s3_loc, pad)}<span>{t['passed']} / {t['total']}</span>{badge(t['status'])}</summary><div class='hist'>"
                 "<h4>Transaction history</h4>")
        for x in by[t["no"]]:
            o.append(f"<div class='tx'><div class='txh'>{badge(x['status'])}<b>Txn {x['round']}</b>"
                     f"<span>BAI {e(str(x['code']))} &middot; <b>{money(x['amount'])}</b></span><span class='f'>{file_link(x['filename'], meta)}</span></div>"
                     "<table class='vp'><tr><th>Validation point</th><th>Check</th><th>Result</th><th>Detail</th></tr>")
            for c in checks(x, s3_loc, pad):
                o.append(f"<tr><td>{e(c['system'])}</td><td>{e(c['check'])}</td><td>{badge(c['result'])}</td><td class='mut'>{e(c['detail'])}</td></tr>")
            o.append("</table>")
            failed = x["status"] not in ("PASS", "SKIPPED", "DRY-RUN", "UNVERIFIED")
            if x["cols"] and (fd_mode == "all" or failed):
                o.append(f"<details class='fd' {'open' if failed else ''}><summary>Balance Control field details</summary>"
                         "<table><tr><th>Balance column</th><th>Before</th><th>Expected</th><th>Actual (Balance Control)</th><th>Difference</th><th>Match</th></tr>")
                for c in x["cols"]:
                    diff = (c["act"] - c["exp"]) if isinstance(c["act"], Decimal) and isinstance(c["exp"], Decimal) else None
                    o.append(f"<tr class='{'' if c['ok'] else 'bad'}'><td>{e(c['label'])}<div class='mut'>{e(c.get('attr', ''))}</div></td><td>{money(c['pre'], c['kind'])}</td><td>{money(c['exp'], c['kind'])}</td>"
                             f"<td>{money(c['act'], c['kind'])}</td><td>{money(diff, c['kind'])}</td><td>{'&#10004;' if c['ok'] else '&#10008;'}</td></tr>")
                o.append("</table></details>")
            if meta.get("show_rows", True):
                o.append(rows_html(x, e))
            if x["remarks"]:
                o.append(f"<div class='note'>{e('; '.join(x['remarks']))}</div>")
            o.append("</div>")
        o.append("</div></details>")
    o.append(f"<div class='foot'>BAI2 current-day balance automation &middot; theme: use the button at the top right (Auto follows your system)</div></div><script>{JS}</script></body></html>")
    open(path, "w", encoding="utf-8").write("".join(o))
