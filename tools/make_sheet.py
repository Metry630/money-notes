#!/usr/bin/env python3
"""Build the first Money Notes spreadsheet (.xlsx) from data exported out of the old claude.ai app.

    python3 tools/make_sheet.py <export dir with months/ recurring/ settings/> <out.xlsx>

Column order and types match apps-script/Code.gs, text columns are plain text ('@') so Google
Sheets keeps 2026-11 as text, and a string starting with = stays a string. Keep the export and
the .xlsx outside this repo: they are your money data.
"""
import json, re, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font

CODE = (Path(__file__).resolve().parent.parent / "apps-script" / "Code.gs").read_text()

def cols(name):
    body = re.search(r"const %s = \[(.*?)\];" % name, CODE, re.S).group(1)
    return re.findall(r"\['(\w+)', '([snbj])'\]", body)

ENTRY_COLS, MONTHLY_COLS = cols("ENTRY_COLS"), cols("MONTHLY_COLS")

def encode(v, t):
    if t == "n": return float(v) if isinstance(v, float) else int(v or 0)
    if t == "b": return bool(v)
    if t == "j":
        return "" if v in (None, [], {}) else json.dumps(v, ensure_ascii=False, separators=(",", ":"))
    return "" if v is None else str(v)

def sheet(wb, title, columns, rows):
    ws = wb.create_sheet(title)
    ws.append([c for c, _ in columns])
    for cell in ws[1]: cell.font = Font(bold=True)
    for r, obj in enumerate(rows, start=2):
        for i, (c, t) in enumerate(columns, start=1):
            cell = ws.cell(row=r, column=i)
            v = encode(obj.get(c), t)
            cell.value = v
            if t in "sj":
                cell.number_format = "@"
                cell.data_type = "s"  # never a formula, even if it starts with =
    ws.freeze_panes = "A2"
    return ws

def main(src, out):
    src = Path(src)
    entries = [e for f in sorted((src / "months").glob("*.json")) for e in json.loads(f.read_text())["entries"].values()]
    entries.sort(key=lambda e: (e.get("date", ""), e.get("created_at", "")))
    monthly = [json.loads(f.read_text()) for f in sorted((src / "recurring").glob("*.json"))]
    settings = json.loads((src / "settings" / "main.json").read_text())
    wb = Workbook()
    wb.remove(wb.active)
    sheet(wb, "Entries", ENTRY_COLS, entries)
    sheet(wb, "Every month", MONTHLY_COLS, monthly)
    st = [{"key": k, "value": v if isinstance(v, str) else json.dumps(v, ensure_ascii=False, separators=(",", ":"))} for k, v in settings.items()]
    sheet(wb, "Settings", [("key", "s"), ("value", "s")], st)
    wb.save(out)
    print(f"{out}: {len(entries)} entries, {len(monthly)} monthly items, {len(st)} settings")

if __name__ == "__main__":
    main(*sys.argv[1:3])
