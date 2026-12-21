from decimal import Decimal
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

GREEN, RED, AMBER = (PatternFill("solid", fgColor=c) for c in ("C6EFCE", "FFC7CE", "FFEB9C"))


class TestSheet:
    def __init__(self, path, sheet=None):
        self.wb = load_workbook(path)
        self.ws = self.wb[sheet] if sheet else self.wb.active
        self.h = {str(c.value).strip(): c.column for c in self.ws[1] if c.value is not None}

    def col(self, name):
        if name not in self.h:
            self.h[name] = max(self.h.values()) + 1
            self.ws.cell(1, self.h[name], name).font = Font(name="Arial", bold=True)
        return self.h[name]

    def rows(self):
        out = []
        for r in range(2, self.ws.max_row + 1):
            if self.ws.cell(r, self.h["Test case No."]).value in (None, ""):
                continue
            out.append((r, {k: self.ws.cell(r, c).value for k, c in self.h.items()}))
        return out

    def put(self, r, name, val, fmt="0.00"):
        cell = self.ws.cell(r, self.col(name))
        if isinstance(val, Decimal):
            cell.value, cell.number_format = float(val), fmt
        else:
            cell.value = val
        return cell

    def result(self, r, name, status):
        c = self.put(r, name, status)
        c.fill = GREEN if status == "PASS" else RED if status in ("FAIL", "ERROR") else AMBER

    def save(self, path):
        self.wb.save(path)
