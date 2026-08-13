#!/usr/bin/env python3
"""Verify the generated XLSX: XML well-formedness, shapes+labels, dropdown,
color formula, conditional formatting, openpyxl load."""
import sys
import xml.etree.ElementTree as ET
import zipfile

from fontes import BASE

path = BASE / "mapa-comarcas-sc.xlsm"

with zipfile.ZipFile(path) as z:
    assert z.testzip() is None
    parts = z.namelist()
    print(f"zip ok, {len(parts)} parts")
    for p in parts:
        if p.endswith(".xml") or p.endswith(".rels"):
            ET.fromstring(z.read(p))
    print("all XML parts well-formed")
    assert "xl/vbaProject.bin" in parts

    NS = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    d = ET.fromstring(z.read("xl/drawings/drawing1.xml"))
    sps = d.findall(".//xdr:sp", NS)
    names = [sp.find(".//xdr:cNvPr", NS).get("name") for sp in sps]
    polys = [n for n in names if not n.startswith("Nome - ")]
    labels = [n for n in names if n.startswith("Nome - ")]
    ids = [sp.find(".//xdr:cNvPr", NS).get("id") for sp in sps]
    assert len(ids) == len(set(ids)), "duplicate cNvPr ids"
    texts = [t.text for t in d.findall(".//xdr:txBody//a:t", NS)]
    print(f"shapes={len(polys)} labels={len(labels)} label texts={len(texts)}")
    assert len(polys) == len(labels) == 113
    assert texts == polys, "label text should equal comarca names, in order"
    assert [l[len("Nome - "):] for l in labels] == polys

    NSM = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    wbx = ET.fromstring(z.read("xl/workbook.xml"))
    assert wbx.find(".//m:definedName[@name='Situacoes']", NSM) is not None
    s2 = ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
    dv = s2.find(".//m:dataValidation", NSM)
    assert dv is not None and dv.get("type") == "list"
    print("dataValidation:", dv.get("sqref"), "->", s2.find(".//m:formula1", NSM).text)
    cf = s2.findall(".//m:conditionalFormatting/m:cfRule", NSM)
    print(f"conditional formatting rules: {len(cf)}")
    assert len(cf) == 6
    fs = s2.findall(".//m:c/m:f", NSM)
    assert len(fs) == 113, f"expected 113 formulas, got {len(fs)}"
    print("formula sample:", fs[0].text)
    st = ET.fromstring(z.read("xl/styles.xml"))
    assert len(st.findall(".//m:dxfs/m:dxf", NSM)) == 6

# VBA project must be parseable by an independent MS-OVBA implementation
from oletools.olevba import VBA_Parser

vp = VBA_Parser(str(path))
assert vp.detect_vba_macros()
macros = list(vp.extract_macros())
mod_names = sorted(m[2] for m in macros)
print("olevba modules:", mod_names)
all_code = "\n".join(m[3] for m in macros)
assert "RepintarMapa" in all_code and "Workbook_SheetChange" in all_code
assert len(macros) == 5

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl missing")
wb = openpyxl.load_workbook(path, keep_vba=True)
print("openpyxl (keep_vba) sheets:", wb.sheetnames)
ws = wb["Comarcas"]
print(f"header: {[ws.cell(1, c).value for c in range(1, 6)]}")
print(f"row 2: {[ws.cell(2, c).value for c in range(1, 5)]}")
wl = wb["Listas"]
print("Listas:", [(wl.cell(r, 1).value, wl.cell(r, 2).value) for r in range(2, wl.max_row + 1)])
print("VERIFY OK")
