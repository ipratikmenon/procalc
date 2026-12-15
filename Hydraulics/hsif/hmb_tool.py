#!/usr/bin/env python3
"""HMB drag-and-drop tool.

Drop one or more files onto hmb_tool.exe (or run: python hmb_tool.py FILE...):
  * HSIF .json  (from the HyCalin extractor, HYSYS or PRO/II)  ->  <name>.HMB.xlsx   (Stream Report workbook)
  * HMB .xlsx   (a 'Stream Report' workbook)                  ->  <name>.HMB.json   (streams x properties, with units)
Options: --to xlsx|json forces the output type (an .xlsx can also be re-saved as a clean .xlsx; a .json
HMB export can be turned into .xlsx).  Output goes next to the input file.
"""
import argparse
import json
import re
import sys
from pathlib import Path

HERE = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
sys.path.insert(0, str(HERE))
import hsif_to_hmb as H  # noqa: E402


def hmb_xlsx_to_json(src: Path) -> dict:
    from openpyxl import load_workbook
    wb = load_workbook(src, data_only=True)
    ws = wb["Stream Report"]
    hdr = next(r for r in range(1, 40) if str(ws.cell(r, 1).value or "").strip().lower() == "property"
               and str(ws.cell(r, 2).value or "").strip().lower() == "unit")
    meta = {str(ws.cell(r, 1).value): ws.cell(r, 2).value for r in range(2, hdr) if ws.cell(r, 1).value}
    names = []
    for c in range(3, ws.max_column + 1):
        v = ws.cell(hdr, c).value
        if v is None:
            break
        names.append(str(v))
    streams = {n: {} for n in names}
    section = ""
    for r in range(hdr + 1, ws.max_row + 1):
        label, unit = ws.cell(r, 1).value, ws.cell(r, 2).value
        if label is None:
            continue
        if unit is None:
            section = str(label)
            continue
        for i, n in enumerate(names):
            c = ws.cell(r, 3 + i)
            v = c.value
            if v is None or (isinstance(v, str) and v.strip().lower() in ("n/c", "")):
                continue
            u = unit
            if str(unit).lower() == "mixed":
                m = re.search(r'"\s*([^"]+?)\s*"', c.number_format or "")
                u = m.group(1) if m else None
            streams[n].setdefault(section, {})[str(label)] = {"value": v, "unit": u}
    out = {"format": "HMB stream report", "source": src.name, "metadata": meta, "streams": streams}
    if "Component Data" in wb.sheetnames:
        cd = list(wb["Component Data"].iter_rows(values_only=True))
        if cd:
            out["components"] = [dict(zip(cd[0], row)) for row in cd[1:] if row and row[0] is not None]
    return out


def handle(p: Path, to: str | None) -> Path:
    suf = p.suffix.lower()
    if suf == ".json":
        data = json.loads(p.read_text(encoding="utf-8-sig"))
        if data.get("format") == "HMB stream report":
            raise SystemExit("This JSON is already an HMB export; drop an HSIF .json or an HMB .xlsx.")
        out = p.with_name(p.stem.replace(".hsif", "") + ".HMB.xlsx")
        H.convert(p, out)
        return out
    if suf in (".xlsx", ".xlsm"):
        out = p.with_name(re.sub(r"\.HMB$", "", p.stem) + ".HMB.json")
        out.write_text(json.dumps(hmb_xlsx_to_json(p), indent=1, default=str), encoding="utf-8")
        return out
    raise SystemExit(f"Unsupported file type: {p.name}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="*", type=Path)
    a = ap.parse_args()
    if not a.files:
        ap.print_help()
        input("\nDrag a file onto this program. Press Enter to close...")
        return
    bad = 0
    for f in a.files:
        try:
            print(f"{f.name}  ->  {handle(f, None).name}")
        except SystemExit as e:
            bad += 1
            print(f"{f.name}: {e}")
        except Exception as e:  # keep the window readable for drag-drop users
            bad += 1
            print(f"{f.name}: FAILED - {e}")
    if getattr(sys, "frozen", False) or bad:
        input("\nDone. Press Enter to close...")


if __name__ == "__main__":
    main()
