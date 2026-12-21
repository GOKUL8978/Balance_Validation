"""Safe arithmetic evaluator for user-supplied balance formulas (no eval())."""
import ast, operator
from decimal import Decimal

_BIN = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def evaluate(expr: str, variables: dict) -> Decimal:
    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return Decimal(str(n.value))
        if isinstance(n, ast.Name):
            if n.id in variables:
                return Decimal(variables[n.id])
            if n.id.startswith("bai_"):
                return Decimal(0)
            raise KeyError(f"Unknown variable '{n.id}' in formula '{expr}'")
        if isinstance(n, ast.BinOp) and type(n.op) in _BIN:
            return _BIN[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            v = ev(n.operand)
            return -v if isinstance(n.op, ast.USub) else v
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name):
            args = [ev(a) for a in n.args]
            f = n.func.id
            if f == "max": return max(args)
            if f == "min": return min(args)
            if f == "abs": return abs(args[0])
            if f == "round":
                return args[0].quantize(Decimal(1).scaleb(-int(args[1]) if len(args) > 1 else 0))
        raise ValueError(f"Unsupported expression element in '{expr}'")
    return ev(ast.parse(expr.strip(), mode="eval"))
