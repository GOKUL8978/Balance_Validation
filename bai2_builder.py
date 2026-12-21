"""BAI cell parsing, random amounts and BAI2 file building (one file may hold many accounts)."""
import re
from datetime import datetime
from decimal import Decimal

_NUM = r"-?\d+(?:\.\d{1,2})?"
CELL_RE = re.compile(rf"^\s*(\d{{3}})\s*(?:[:|]\s*(?:(RANDOM|RAND)(?:\(\s*({_NUM})\s*,\s*({_NUM})\s*\))?|({_NUM})))?\s*$", re.I)


def parse_bai_cell(cell):
    """Accepted cell formats:
         165              -> code only, random amount (config range)
         165:RANDOM       -> random amount (config range)
         165:RANDOM(10,500) -> random amount between 10.00 and 500.00
         165:832.98       -> fixed amount
       returns dict(code, amount|None, range|None)"""
    m = CELL_RE.match(str(cell))
    if not m:
        raise ValueError(f"Invalid BAI cell '{cell}' (use 165, 165:RANDOM, 165:RANDOM(10,500) or 165:832.98)")
    code, _, lo, hi, fixed = m.groups()
    return {"code": code, "amount": Decimal(fixed) if fixed else None,
            "range": (Decimal(lo), Decimal(hi)) if lo else None}


def resolve_amount(spec, rng, rand_cfg, code_cfg):
    """Fixed amount, or a random two-decimal amount (cell range > per-code min/max > global min/max)."""
    if spec["amount"] is not None:
        return spec["amount"], "FIXED"
    lo, hi = spec["range"] or (Decimal(str(code_cfg.get("min", rand_cfg["min"]))),
                               Decimal(str(code_cfg.get("max", rand_cfg["max"]))))
    cents = rng.randint(int(lo * 100), int(hi * 100))
    return Decimal(cents) / Decimal(100), "RANDOM"


def _fmt(a: Decimal, style: str) -> str:
    return f"{a:.2f}" if style == "decimal" else str(int((a * 100).to_integral_value()))


def make_filename(cfg, now: datetime) -> str:
    return cfg["filename_template"].format(date=now.strftime("%Y%m%d"),
                                           timestamp=now.strftime("%H%M%S") + f"{now.microsecond // 1000:03d}")


def build_bai2(entries, cfg, now):
    """entries: list of dict(account, ref, txns=[(code, Decimal)], baseline={})  ->  BAI2 text (one group)."""
    st, cur = cfg.get("amount_style", "decimal"), cfg["currency"]
    d, t = now.strftime("%y%m%d"), now.strftime("%H%M")
    body, grp_total = [], Decimal(0)
    for e in entries:
        base, ctl, summary = e.get("baseline") or {}, Decimal(0), ""
        if cfg.get("include_opening_summary"):
            led = base.get("openingLedgerBalance") or Decimal(0)
            avl = base.get("openingAvailableBalance") or Decimal(0)
            summary = f"010,{_fmt(led, st)},,,040,{_fmt(avl, st)},,"
            ctl += led + avl
        acct = [f"03,{e['account']},{cur},{summary}/" if summary else f"03,{e['account']},{cur}/"]
        for i, (code, amt) in enumerate(e["txns"], 1):
            acct.append(f"16,{code},{_fmt(amt, st)},,{e['ref']}-{i},,QA TEST/")
            ctl += amt
        acct.append(f"49,{_fmt(ctl, st)},{len(acct) + 1}/")
        body += acct
        grp_total += ctl
    grp_records = len(body) + 2                                   # + 02 and 98
    return "\n".join([f"01,{cfg['sender_id']},{cfg['receiver_id']},{d},{t},1,80,1,2/",
                      f"02,{cfg['receiver_id']},{cfg['originator_id']},1,{d},{t},{cur},2/", *body,
                      f"98,{_fmt(grp_total, st)},{len(entries)},{grp_records}/",
                      f"99,{_fmt(grp_total, st)},1,{grp_records + 2}/"]) + "\n"
