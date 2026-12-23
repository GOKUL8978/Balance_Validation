import re, time
from datetime import datetime
from decimal import Decimal, InvalidOperation
import boto3
from botocore.config import Config
from boto3.dynamodb.types import TypeDeserializer


def to_dec(v, column=""):
    """Balance Control amount -> Decimal. Accepts numbers or text such as '89999.32' / '8823232.23' (no commas needed)."""
    try:
        return Decimal(str(v).strip().replace(",", ""))
    except InvalidOperation:
        raise ValueError(f"Balance Control column '{column}' has a non-numeric value: {v!r}") from None


def fill(template, row):
    """Replace {Sheet Column} placeholders with the row's values."""
    def sub(m):
        if m.group(1) not in row or row[m.group(1)] is None:
            raise KeyError(f"Placeholder {{{m.group(1)}}} not found in test data row")
        return str(row[m.group(1)]).strip()
    return re.sub(r"\{([^}]+)\}", sub, template)


def client(aws_cfg, name):
    """boto3 client with adaptive retries (DynamoDB throttling) and a connection pool sized for parallel workers."""
    return session(aws_cfg).client(name, config=Config(
        retries={"max_attempts": aws_cfg.get("max_attempts", 10), "mode": "adaptive"},
        max_pool_connections=aws_cfg.get("max_pool_connections", 50)))


def session(aws_cfg):
    return boto3.Session(profile_name=(aws_cfg.get("profile") or "").strip() or None, region_name=aws_cfg["region"])


def check_credentials(aws_cfg):
    """Fail fast with a clear message when the AWS (SSO) login is missing or expired. Needs no IAM permissions."""
    prof = aws_cfg.get("profile")
    try:
        ident = session(aws_cfg).client("sts").get_caller_identity()
    except Exception as e:
        if type(e).__name__ == "ProfileNotFound":
            names = boto3.Session().available_profiles
            raise SystemExit(f"\nAWS profile '{prof}' (config.yaml -> aws.profile) was not found on this machine.\n"
                             f"  Profiles available here: {', '.join(names) if names else '(none - run: aws configure sso)'}\n"
                             "  -> copy one of these names EXACTLY (case matters) into aws.profile, or set it to null and use:  set AWS_PROFILE=<name>\n"
                             "  -> profiles live in %USERPROFILE%\\.aws\\config (Windows) or ~/.aws/config (Mac/Linux)\n")
        hint = f"aws sso login --profile {prof}" if prof else "aws sso login   (and set aws.profile in config.yaml)"
        raise SystemExit(f"\nAWS login problem ({type(e).__name__}): {e}\n  -> sign in again with:  {hint}\n")
    return ident["Account"], ident["Arn"]


class S3Checker:
    def __init__(self, aws_cfg, s3_cfg):
        self.c, self.bucket = client(aws_cfg, "s3"), s3_cfg["bucket"]
        self.prefix = s3_cfg["prefix"].replace("{date}", datetime.now().strftime("%Y%m%d"))
        self.contains = s3_cfg.get("match", "exact") == "contains"

    def find_many(self, filenames):
        """ONE listing of the prefix answers for ALL pending files: {filename: key}."""
        want, found = set(filenames), {}
        for page in self.c.get_paginator("list_objects_v2").paginate(Bucket=self.bucket, Prefix=self.prefix):
            for o in page.get("Contents", []):
                name = o["Key"].rsplit("/", 1)[-1]
                if name in want:
                    found[name] = o["Key"]
                elif self.contains:
                    for fn in want:
                        if fn in o["Key"]:
                            found[fn] = o["Key"]
        return found

    def find(self, filename):
        """Return the S3 key if the file (or a renamed/archived copy containing its name) exists."""
        pager = self.c.get_paginator("list_objects_v2")
        for page in pager.paginate(Bucket=self.bucket, Prefix=self.prefix):
            for o in page.get("Contents", []):
                if filename in o["Key"]:
                    return o["Key"]
        return None


class DynamoReader:
    def __init__(self, aws_cfg, ddb_cfg, attribute_map):
        self.cfg, self.map = ddb_cfg, attribute_map
        self.c = client(aws_cfg, "dynamodb")
        self.de = TypeDeserializer()

    def _typed(self, spec, row):
        return {spec_key: {s["type"]: fill(s["value"], row)} for spec_key, s in spec.items()}

    @staticmethod
    def _path(item, path):
        cur = item
        for p in path.split("."):
            if not isinstance(cur, dict) or p not in cur:
                return None
            cur = cur[p]
        return cur

    def fetch(self, row):
        """Returns {logical_key: Decimal|None} for the account in `row`."""
        c = self.cfg
        if c.get("mode", "query") == "get_item":
            key = {k: {v["type"]: fill(v["value"], row)} for k, v in c["key"].items()}
            raw = self.c.get_item(TableName=c["table"], Key=key).get("Item")
        else:
            kw = dict(TableName=c["table"], KeyConditionExpression=c["key_condition"],
                      ExpressionAttributeValues=self._typed(c["values"], row),
                      ScanIndexForward=c.get("scan_index_forward", False), Limit=c.get("limit", 1))
            if c.get("filter_expression"):
                kw["FilterExpression"] = c["filter_expression"]
                kw.pop("Limit", None)           # Limit applies before filter
            if c.get("expression_attribute_names"):
                kw["ExpressionAttributeNames"] = c["expression_attribute_names"]
            items = self.c.query(**kw).get("Items", [])
            raw = items[0] if items else None
        if raw is None:
            raise LookupError("No DynamoDB item found for this account")
        item = {k: self.de.deserialize(v) for k, v in raw.items()}
        out = {}
        for m in self.map:
            v = self._path(item, m["attribute"])
            if v is None:
                out[m["key"]] = None
            elif m.get("kind") == "date":
                out[m["key"]] = str(v)
            else:
                out[m["key"]] = to_dec(v, m["attribute"])
        out["_row"] = item                                   # the ENTIRE item, shown in the report
        return out

    def wait_for_change(self, row, baseline, poll, timeout):
        """Poll until any validated attribute differs from baseline. Returns (values, changed)."""
        end, last = time.time() + timeout, baseline
        while True:
            last = self.fetch(row)
            if any(last.get(m["key"]) != baseline.get(m["key"]) for m in self.map if m.get("validate")):
                return last, True
            if time.time() >= end:
                return last, False
            time.sleep(poll)


class TransactionReader:
    """Reads the Transactions table: is a given (account, BAI code, amount) transaction present today?"""

    def __init__(self, aws_cfg, tcfg):
        self.cfg, self.a = tcfg, tcfg["attributes"]
        self.c = client(aws_cfg, "dynamodb") if aws_cfg else None
        self.de = TypeDeserializer()
        self.scale = Decimal(str(tcfg.get("amount_scale", 1)))
        self.tol = Decimal(str(tcfg.get("amount_tolerance", 0.005)))
        self.width = int(tcfg.get("amount_width", 0))

    def padded(self, amount):
        """455.60 -> '000045560' (how the amount is stored in the Transactions table; used for display/queries)."""
        return f"{int((abs(amount) * self.scale).to_integral_value()):0{self.width}d}"

    def _items(self, row, extra=None):
        c, ctx = self.cfg, {**row, **(extra or {})}
        kw = dict(TableName=c["table"],
                  ExpressionAttributeValues={k: {v["type"]: fill(v["value"], ctx)} for k, v in c["values"].items()})
        scan = c.get("mode", "query") == "scan"                 # scan: no key condition, the filter does the matching
        if not scan:
            kw["KeyConditionExpression"] = c["key_condition"]
            if c.get("index_name"):
                kw["IndexName"] = c["index_name"]
        elif not c.get("filter_expression"):
            raise ValueError("dynamodb.transactions: mode scan needs a filter_expression (else every account's rows match)")
        if c.get("filter_expression"):
            kw["FilterExpression"] = c["filter_expression"]
        if c.get("expression_attribute_names"):
            kw["ExpressionAttributeNames"] = c["expression_attribute_names"]
        out = []
        while True:                                            # follow pagination
            r = (self.c.scan if scan else self.c.query)(**kw)
            out += [{k: self.de.deserialize(v) for k, v in it.items()} for it in r.get("Items", [])]
            if "LastEvaluatedKey" not in r:
                return out
            kw["ExclusiveStartKey"] = r["LastEvaluatedKey"]

    def code(self, it):
        v = DynamoReader._path(it, self.a["bai_code"])
        return None if v is None else str(v).strip()

    def amount(self, it):
        v = DynamoReader._path(it, self.a["amount"])
        if v is None:
            return None
        try:                                         # "000045560" with amount_scale 100  ->  455.60
            return abs(Decimal(str(v).strip()) / self.scale)
        except InvalidOperation:
            return None

    def day_items(self, row, extra=None):
        """The account's transactions (today's only when business_date is configured) that have a code and an amount."""
        items, attr = self._items(row, extra), self.a.get("business_date")
        if attr:
            today = datetime.now().strftime(self.cfg.get("business_date_format", "%Y-%m-%d"))
            items = [i for i in items if str(DynamoReader._path(i, attr) or "").startswith(today)]
        return [i for i in items if self.code(i) and self.amount(i) is not None]

    def matching(self, row, code, amount, filename=None):
        out = []
        extra = {"Type Code": code, "Amount Stored": self.padded(amount), "Amount": f"{abs(amount):.2f}"}
        for it in self.day_items(row, extra):
            if self.code(it) != code or abs(self.amount(it) - abs(amount)) > self.tol:
                continue
            fa = self.a.get("file_name")
            if filename and fa and filename not in str(DynamoReader._path(it, fa) or ""):
                continue
            out.append(it)
        return out

    def count_before(self, row, code, amount):
        return len(self.matching(row, code, amount))

    def appeared(self, row, code, amount, filename, before):
        """New transaction present? Returns the matching row(s) ([] if not yet there).
        By file name if configured, else the number of matching rows must have grown."""
        if self.a.get("file_name"):
            return self.matching(row, code, amount, filename)
        m = self.matching(row, code, amount)
        return m if len(m) > before else []
