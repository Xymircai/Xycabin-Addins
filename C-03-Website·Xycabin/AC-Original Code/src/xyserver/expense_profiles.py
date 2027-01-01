"""Identify workbook structures in the isolated file worker, without relying on filenames."""

import re

from .expense_book import Packet, Problem, clean, key
from .expense_ledger import detect, getdate, year_value

LABEL = {
    "ledger": "序时账",
    "paper": "底稿",
    "process": "含 Notes 的过程表",
    "workbook": "Excel 工作簿",
}


def identify(path, sheets):
    names = {key(t) for t in sheets}
    years = set()
    role = "workbook"
    if {"02-披露表", "03-序时账"} <= names:
        role = "paper"
        book = Packet(path)
        tab = book.table(book.find("03-序时账"))
        years = {year_value(tab.read("D" + str(i))) for i in sorted(tab.rows)[2:1002]}
    elif "notes" in names:
        role = "process"
        book = Packet(path)
        name = next((s for s in sheets if key(s) == "pl"), None)
        if name:
            # Future-year headings are often preprinted; require actual non-zero recorded data.
            tab = book.table(name)
            dates = {}
            for i in sorted(tab.rows)[:250]:
                for col, value in tab.coords(i).items():
                    m = re.fullmatch(r"(20\d\d)(?:年|年度)?(?:未审数|审定数)", key(value))
                    if m:
                        dates[col] = int(m[1])
                    elif col in dates and value and not isinstance(value, str):
                        years.add(dates[col])
    else:
        book = Packet(path)
        for name in sheets:
            tab = book.table(name)
            header = None
            for i in sorted(tab.rows)[:96]:
                data = tab.coords(i)
                if not header:
                    try:
                        header = detect(data)
                    except Problem:
                        # An ambiguous header is not evidence of a journal.
                        continue
                    years.add(year_value(data.get("A")))
                if header:
                    role = "ledger"
                    years.add(year_value(data.get(header.get("year"))))
                    if header.get("date") in data:
                        try:
                            years.add(getdate(data[header["date"]], book.epoch1904).year)
                        except (Problem, ValueError, OverflowError):
                            pass
            if header:
                break
    years = sorted(y for y in years if y and 2000 <= y <= 2099)
    scope = (
        (" · 表内年度 " + "、".join(map(str, years[-4:])))
        if years and role in ("paper", "ledger", "process")
        else ""
    )
    labels = "、".join(clean(t) for t in sheets[:5])[:112]
    return {"role": role, "text": f"{LABEL[role]} · {len(sheets)} 张可见表{scope} · {labels}"}
