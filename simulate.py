"""In-memory stand-in for the bank pipeline (S3 + Transactions table + Balance Control table), for offline demos.
Column names in the fake tables are taken from config.yaml (attribute_map / transactions.attributes)."""
import random, threading
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from aws_clients import TransactionReader, to_dec

Z = Decimal(0)


class FakeBackend:
    def __init__(self, cfg, drop_dir, bug=False, miss=False):
        self.cfg, self.drop, self.bug, self.miss = cfg, Path(drop_dir), bug, miss
        self.state, self.done, self.txns, self.seq = {}, set(), {}, 0
        self.lock = threading.Lock()
        self.map = {m["key"]: m["attribute"] for m in cfg["attribute_map"]}
        self.txr = _FakeTxn(self, cfg["dynamodb"]["transactions"])
        self.s3, self.ddb = self._S3(self), self._DDB(self)

    def _acct(self, a):
        with self.lock:
            if a not in self.state:
                bal = Decimal(random.Random(a).randint(500000, 5000000)) / 100
                m = self.map
                self.state[a] = {"accountNumber": a, m["businessDate"]: datetime.now().strftime("%Y-%m-%d"),
                                 m["openingLedgerBalance"]: bal, m["openingAvailableBalance"]: bal,
                                 m["currentLedgerBalance"]: bal, m["currentAvailableBalance"]: bal,
                                 m["totalCredits"]: Z, m["totalDebits"]: Z, m["totalACHCredits"]: Z, m["totalACHDebits"]: Z,
                                 m["achCreditItemCount"]: Z, m["achDebitItemCount"]: Z, m["debitItemCount"]: Z,
                                 "creditItemCount": Z, "lastUpdated": datetime.now().isoformat(timespec="seconds")}
            return self.state[a]

    def scan(self):
        st, m = self.cfg["file_drop"].get("amount_style", "decimal"), self.map
        with self.lock:
            files = [f for f in sorted(self.drop.rglob("*.txt")) if f not in self.done]
            self.done.update(files)
        for f in files:
            acct_no = acct = None
            for line in f.read_text().splitlines():
                p = line.rstrip("/").split(",")
                if p[0] == "03":
                    acct_no, acct = p[1], self._acct(p[1])
                elif p[0] == "16":
                    amt = Decimal(p[2]) if st == "decimal" else Decimal(p[2]) / 100
                    spec = self.cfg["bai_codes"][p[1]]
                    credit, ach = spec["type"] == "credit", spec.get("ach")
                    self._record(acct_no, p[1], amt, f.name)
                    sign = 1 if credit else -1
                    acct[m["currentLedgerBalance"]] += sign * amt
                    acct[m["currentAvailableBalance"]] += sign * amt
                    acct[m["totalCredits" if credit else "totalDebits"]] += amt
                    if credit:
                        acct["creditItemCount"] += 1
                    else:
                        acct[m["debitItemCount"]] += 1
                    if ach:
                        acct[m["totalACHCredits" if credit else "totalACHDebits"]] += amt
                        if not (self.bug and not credit):          # --simulate-bug: ACH debit item count not updated
                            acct[m["achCreditItemCount" if credit else "achDebitItemCount"]] += 1
                    acct["lastUpdated"] = datetime.now().isoformat(timespec="seconds")

    def _record(self, acct_no, code, amt, fname):
        if self.miss and code == "475":                  # --simulate-missing-txn: Transactions table loses BAI 475
            return
        t = self.cfg["dynamodb"]["transactions"]
        a, scale = t["attributes"], Decimal(str(t.get("amount_scale", 1)))
        stored = f"{int(amt * scale):0{int(t.get('amount_width', 0))}d}" if scale != 1 else str(amt)    # e.g. "78895"
        with self.lock:
            self.seq += 1
            seq = self.seq
        self.txns.setdefault(acct_no, []).append({a["account"]: acct_no, a["bai_code"]: code, a["amount"]: stored,
                                                  "transactionId": f"TXN{seq:07d}", "sourceFile": fname,
                                                  "postedAt": datetime.now().isoformat(timespec="seconds")})

    class _S3:
        def __init__(s, b): s.b = b
        def find_many(s, filenames):
            s.b.scan()
            have = {p.name for p in s.b.drop.rglob("*.txt")}
            return {f: "inbound/bai2/" + f for f in filenames if f in have}

        def find(s, filename):
            s.b.scan()
            return "inbound/bai2/" + filename if any(p.name == filename for p in s.b.drop.rglob("*.txt")) else None

    class _DDB:
        def __init__(s, b): s.b = b
        def fetch(s, row):
            s.b.scan()                                   # the "bank" processes dropped files in the background
            item = dict(s.b._acct(str(row["Account No"]).strip()))
            out = {}
            for m in s.b.cfg["attribute_map"]:
                v = item.get(m["attribute"])
                if m.get("kind", "amount") == "amount" and isinstance(v, Decimal):
                    item[m["attribute"]] = v = f"{v:.2f}"            # stored like the real table: "89999.32"
                out[m["key"]] = v if m.get("kind") == "date" or v is None else to_dec(v)
            out["_row"] = item
            return out


class _FakeTxn(TransactionReader):
    def __init__(self, backend, tcfg):
        super().__init__(None, tcfg)
        self.b = backend

    def _items(self, row, extra=None):
        self.b.scan()
        return [dict(i) for i in self.b.txns.get(str(row["Account No"]).strip(), [])]
