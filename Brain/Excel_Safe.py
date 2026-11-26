#!/usr/bin/env python3
"""
Excel_Safe.py - two protections for every Excel file the system writes (used by Step1 and Step2, nothing to run by hand).

1) FORMULA CORRUPTION.  A text such as  "= 2.0 to A"  or  "= 25 C and A"  (very common in datasheets) is stored by openpyxl as a
   FORMULA. Excel cannot read it and shows "We found a problem with some content ... Removed Records: Formula". The function
   protect_text_cells() forces such cells to be stored as plain text.

2) GREEN TRIANGLES.  A code such as 00123 or a pin number "17" must stay TEXT, but Excel marks it "Number stored as text".
   The function hide_text_number_warnings() writes the standard Excel setting that switches this warning off for the sheet,
   so real numbers (numeric columns) are numbers and codes are text, without any triangle.

Live formulas written on purpose are registered in ws._live_formulas and survive protect_text_cells().

Usage:
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        ... df.to_excel(...)
        protect_text_cells(xw.book)
    hide_text_number_warnings(path)          # after the last save of the file
"""
import re
import shutil
import tempfile
import zipfile
from pathlib import Path


def protect_text_cells(book):
    """Cells whose text starts with '=' are stored as text, never as a formula. Returns how many were fixed.

    A formula that the report builder wrote ON PURPOSE (a live SUMIFS / INDEX-MATCH ...) is registered in
    ws._live_formulas (a set of cell coordinates) and is left alone: only accidental formulas (datasheet text like
    '= 2.0 to A') are turned into plain text."""
    n = 0
    for ws in book.worksheets:
        live = getattr(ws, "_live_formulas", None) or ()
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f" and c.coordinate not in live:
                    c.data_type = "s"
                    n += 1
    return n


_BEFORE = re.compile(r"<(smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b")
_IGNORED = '<ignoredErrors><ignoredError sqref="A1:XFD1048576" numberStoredAsText="1"/></ignoredErrors>'


def hide_text_number_warnings(path):
    """Add Excel's 'ignore Number-stored-as-text' setting to every sheet of an .xlsx file (the file is rewritten in place)."""
    path = Path(path)
    tmp = Path(tempfile.mkdtemp()) / path.name
    changed = 0
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if re.match(r"xl/worksheets/sheet\d+\.xml$", item.filename):
                xml = data.decode("utf-8")
                if "<ignoredErrors" not in xml and "</worksheet>" in xml:
                    m = _BEFORE.search(xml, xml.find("</sheetData>") if "</sheetData>" in xml else 0)
                    pos = m.start() if m else xml.rfind("</worksheet>")
                    xml = xml[:pos] + _IGNORED + xml[pos:]
                    data = xml.encode("utf-8")
                    changed += 1
            zout.writestr(item, data)
    shutil.move(str(tmp), str(path))
    return changed
