"""Read visible XLSX cells and compute exact subtotals inside the isolated document process."""

import json
import re
from collections import defaultdict
from decimal import Decimal, localcontext


def letter(col):
    value = ""
    while col:
        col, k = divmod(col - 1, 26)
        value = chr(k + 65) + value
    return value


class VisibleRows:
    def __init__(self, spec):
        self.preview = []
        self.spec = spec
        self.index = {}
        self.lines = []
        self.size = 0
        self.matches = 0
        self.totals = defaultdict(dict)

    def capture(self, title, row, values):
        if not values:
            return
        by_col = {letter(c): v for c, v in values.items()}
        q = self.spec
        if not q:
            meta = self.index.setdefault(title, {"表": title, "首行": row, "末行": row, "示例": []})
            meta["末行"] = row
            if len(meta["示例"]) < 3:
                meta["示例"].append([row, str(by_col)[:420]])
        else:
            if title != q["sheet"] or not q["start"] <= row <= q["end"]:
                return
            if q["find"] and not any(q["find"].casefold() in s.casefold() for s in by_col.values()):
                return
            if q["sum"]:
                group = by_col.get(q["group"], "（空白）") if q["group"] else "全部"
                if group not in self.totals and len(self.totals) >= 256:
                    raise ValueError
                for col in q["sum"]:
                    total = self.totals[group].setdefault(col, [Decimal(0), 0, 0])
                    v = by_col.get(col, "").strip()
                    if re.fullmatch(r"[-+]?(?:\d{1,24}(?:\.\d{0,16})?|\.\d{1,16})(?:[Ee][+-]?\d{1,2})?", v):
                        with localcontext() as ctx:
                            ctx.prec = 256
                            total[0] += Decimal(v)
                        total[1] += 1
                    elif v:
                        total[2] += 1
            if q["columns"]:
                by_col = {c: by_col[c] for c in q["columns"] if c in by_col}
        self.matches += 1
        if self.size <= 72000:
            line = json.dumps([title, row, by_col], ensure_ascii=False, separators=(",", ":"))
            self.size += len(line) + 1
            if self.size <= 72000:
                self.lines.append(line)

    def result(self):
        return {
            "text": "\n".join(self.lines),
            "partial": self.matches > len(self.lines),
            "rows": self.matches,
            "index": list(self.index.values()),
            "totals": json.loads(json.dumps(self.totals, default=str)),
        }
