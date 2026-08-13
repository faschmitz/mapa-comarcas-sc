#!/usr/bin/env python3
"""Build mapa-comarcas-sc.xlsx:
- 'Mapa': one DrawingML freeform (custGeom) per comarca (gray fill, manual recolor)
  + one name label textbox per comarca whose first letter starts at the polygon's
  pole of inaccessibility (guaranteed inside the shape).
- 'Comarcas': Nº | Comarca | Situação (dropdown) | Cor (formula from Listas +
  conditional formatting swatch) | Municípios.
- 'Listas': editable Situação -> Cor (hex) table feeding dropdown, formula and CF.
"""
import json
import zipfile
from collections import defaultdict
from xml.sax.saxutils import escape, quoteattr

import ovba
from fontes import BASE, DADOS

OUT = BASE / "mapa-comarcas-sc.xlsm"

VBA_THISWORKBOOK = '''Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_Open()
    RepintarMapa
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = "Comarcas" Or Sh.Name = "Listas" Then RepintarMapa
End Sub
'''

VBA_SHEET_TMPL = '''Attribute VB_Name = "{name}"
Attribute VB_Base = "0{{00020820-0000-0000-C000-000000000046}}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'''

VBA_MODULO1 = '''Attribute VB_Name = "Modulo1"
Option Explicit

' Pinta cada comarca do mapa conforme a Situacao escolhida na aba Comarcas,
' usando a tabela Situacao -> Cor (hex) da aba Listas.
Public Sub RepintarMapa()
    Dim wsM As Worksheet, wsC As Worksheet, wsL As Worksheet
    Dim r As Long, i As Long
    Dim sit As String, corHex As String, cor As Long
    Set wsM = ThisWorkbook.Worksheets("Mapa")
    Set wsC = ThisWorkbook.Worksheets("Comarcas")
    Set wsL = ThisWorkbook.Worksheets("Listas")

    ' repinta as amostras de cor da aba Listas
    i = 2
    Do While Len(Trim$(CStr(wsL.Cells(i, 1).Value))) > 0
        corHex = CStr(wsL.Cells(i, 2).Value)
        If CorValida(corHex) Then wsL.Cells(i, 2).Interior.Color = CorDeHex(corHex)
        i = i + 1
    Loop

    r = 2
    Do While Len(Trim$(CStr(wsC.Cells(r, 2).Value))) > 0
        sit = Trim$(CStr(wsC.Cells(r, 3).Value))
        cor = RGB(217, 217, 217) ' sem situacao definida
        If Len(sit) > 0 Then
            i = 2
            Do While Len(Trim$(CStr(wsL.Cells(i, 1).Value))) > 0
                If StrComp(Trim$(CStr(wsL.Cells(i, 1).Value)), sit, vbTextCompare) = 0 Then
                    corHex = CStr(wsL.Cells(i, 2).Value)
                    If CorValida(corHex) Then cor = CorDeHex(corHex)
                    Exit Do
                End If
                i = i + 1
            Loop
        End If
        On Error Resume Next
        wsM.Shapes(CStr(wsC.Cells(r, 2).Value)).Fill.ForeColor.RGB = cor
        On Error GoTo 0
        r = r + 1
    Loop
End Sub

Private Function CorValida(s As String) As Boolean
    CorValida = (Len(Replace(Trim$(s), "#", "")) = 6)
End Function

Private Function CorDeHex(s As String) As Long
    Dim t As String
    t = Replace(Trim$(s), "#", "")
    CorDeHex = RGB(CLng("&H" & Mid$(t, 1, 2)), CLng("&H" & Mid$(t, 3, 2)), CLng("&H" & Mid$(t, 5, 2)))
End Function
'''

data = json.loads((DADOS / "comarca_shapes.json").read_text(encoding="utf-8"))
meta, shapes = data["meta"], data["shapes"]
EMU = meta["emu_per_grid"]  # 381
GPP = meta["grid_per_px"]  # 25
cross = json.loads((DADOS / "crosswalk.json").read_text(encoding="utf-8"))
municipios = defaultdict(list)
for r in cross:
    municipios[r["comarca"]].append(r["municipio"])
for v in municipios.values():
    v.sort()

names = [s["comarca"] for s in shapes]
assert sorted(names) == names and len(names) == len(set(names)) and len(names) == 113

# situação -> cor (hex sem #); paleta de status editável na aba Listas
SITUACOES = [
    ("Não iniciada", "D9D9D9"),
    ("Pendente", "FAB219"),
    ("Em andamento", "2A78D6"),
    ("Concluída", "0CA30C"),
    ("Suspensa", "D03B3B"),
    ("Não se aplica", "F0EFEC"),
]
FILL_NEUTRO = "D9D9D9"  # cor inicial de todas as comarcas (sem situação)

XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

MARGIN_X_PX, MARGIN_Y_PX = 20, 50
PX = 9525  # EMU per px

content_types = (
    XML_DECL
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
    "</Types>"
)

root_rels = (
    XML_DECL
    + f'<Relationships xmlns="{NS_PKG_REL}">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    "</Relationships>"
)

workbook = (
    XML_DECL
    + f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_R}">'
    '<workbookPr codeName="ThisWorkbook"/>'
    "<sheets>"
    '<sheet name="Mapa" sheetId="1" r:id="rId1"/>'
    '<sheet name="Comarcas" sheetId="2" r:id="rId2"/>'
    '<sheet name="Listas" sheetId="3" r:id="rId3"/>'
    "</sheets>"
    "<definedNames>"
    '<definedName name="Situacoes">Listas!$A$2:INDEX(Listas!$A:$A,COUNTA(Listas!$A:$A))</definedName>'
    "</definedNames>"
    "</workbook>"
)

workbook_rels = (
    XML_DECL
    + f'<Relationships xmlns="{NS_PKG_REL}">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
    '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
    "</Relationships>"
)

# styles: xf 0 normal, 1 título, 2 header, 3 wrap; 4..9 amostras de cor da aba Listas
fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
for _, c in SITUACOES:
    fills.append(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{c}"/><bgColor indexed="64"/></patternFill></fill>')
xfs = [
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>',
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>',
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>',
]
for i in range(len(SITUACOES)):
    xfs.append(f'<xf numFmtId="0" fontId="0" fillId="{2 + i}" borderId="0" xfId="0" applyFill="1"/>')
# dxfs para formatação condicional da coluna Cor (uma por situação)
dxfs = "".join(
    f'<dxf><fill><patternFill><bgColor rgb="FF{c}"/></patternFill></fill></dxf>' for _, c in SITUACOES
)
styles = (
    XML_DECL
    + f'<styleSheet xmlns="{NS_MAIN}">'
    '<fonts count="3">'
    '<font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="14"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><name val="Calibri"/></font>'
    "</fonts>"
    f'<fills count="{len(fills)}">{"".join(fills)}</fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    f'<cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    f'<dxfs count="{len(SITUACOES)}">{dxfs}</dxfs>'
    "</styleSheet>"
)


def cell(ref, text, style=0):
    return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


sheet1 = (
    XML_DECL
    + f'<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_R}">'
    '<sheetPr codeName="Sheet1"/>'
    '<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>'
    "<sheetData>"
    f'<row r="1">{cell("A1", "Comarcas de Santa Catarina — divisão oficial TJSC (113 comarcas instaladas)", 1)}</row>'
    f'<row r="2">{cell("A2", "Habilite as macros (botão Habilitar Conteúdo). Ao trocar a Situação na aba Comarcas, o mapa repinta automaticamente com a cor da aba Listas. Os rótulos de nome são caixas de texto — dá para arrastar se algum atrapalhar.", 0)}</row>'
    "</sheetData>"
    '<drawing r:id="rId1"/>'
    "</worksheet>"
)

sheet1_rels = (
    XML_DECL
    + f'<Relationships xmlns="{NS_PKG_REL}">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
    "</Relationships>"
)

# ---- aba Comarcas: dropdown em C, fórmula de cor em D, CF pinta D --------------
LAST_ROW = len(names) + 1
rows = [
    f'<row r="1">{cell("A1", "Nº", 2)}{cell("B1", "Comarca", 2)}{cell("C1", "Situação", 2)}'
    f'{cell("D1", "Cor", 2)}{cell("E1", "Municípios abrangidos", 2)}</row>'
]
for i, name in enumerate(names):
    r = i + 2
    formula = f'IF(C{r}="","",IFERROR(VLOOKUP(C{r},Listas!$A$2:$B$100,2,FALSE),""))'
    rows.append(
        f'<row r="{r}">'
        + cell(f"A{r}", str(i + 1))
        + cell(f"B{r}", name)
        + f'<c r="D{r}"><f>{escape(formula)}</f></c>'
        + cell(f"E{r}", ", ".join(municipios[name]))
        + "</row>"
    )
cf_rules = "".join(
    f'<cfRule type="expression" dxfId="{i}" priority="{i + 1}">'
    f"<formula>$C2=Listas!$A${i + 2}</formula></cfRule>"
    for i in range(len(SITUACOES))
)
sheet2 = (
    XML_DECL
    + f'<worksheet xmlns="{NS_MAIN}">'
    '<sheetPr codeName="Sheet2"/>'
    '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
    '<cols><col min="1" max="1" width="5" customWidth="1"/><col min="2" max="2" width="28" customWidth="1"/>'
    '<col min="3" max="3" width="18" customWidth="1"/><col min="4" max="4" width="12" customWidth="1"/>'
    '<col min="5" max="5" width="110" customWidth="1"/></cols>'
    f'<sheetData>{"".join(rows)}</sheetData>'
    f'<conditionalFormatting sqref="D2:D{LAST_ROW}">{cf_rules}</conditionalFormatting>'
    '<dataValidations count="1">'
    f'<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
    f'promptTitle="Situação" prompt="Escolha uma situação da lista. Os valores e as cores são editáveis na aba Listas." '
    f'sqref="C2:C{LAST_ROW}"><formula1>Situacoes</formula1></dataValidation>'
    "</dataValidations>"
    "</worksheet>"
)

# ---- aba Listas ----------------------------------------------------------------
lista_rows = [
    f'<row r="1">{cell("A1", "Situação", 2)}{cell("B1", "Cor (hex)", 2)}'
    f'{cell("D1", "Edite/acrescente situações e cores; a lista suspensa e a coluna Cor acompanham.", 0)}</row>'
]
for i, (s, c) in enumerate(SITUACOES):
    lista_rows.append(
        f'<row r="{i + 2}">{cell(f"A{i + 2}", s)}'
        f'<c r="B{i + 2}" t="inlineStr" s="{4 + i}"><is><t>#{c}</t></is></c></row>'
    )
sheet3 = (
    XML_DECL
    + f'<worksheet xmlns="{NS_MAIN}">'
    '<sheetPr codeName="Sheet3"/>'
    '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="12" customWidth="1"/>'
    '<col min="4" max="4" width="90" customWidth="1"/></cols>'
    f'<sheetData>{"".join(lista_rows)}</sheetData>'
    "</worksheet>"
)

# ---- drawing: polígonos cinza + rótulos de nome --------------------------------
anchors = []
for i, s in enumerate(shapes):
    x0, y0, x1, y1 = s["bbox"]
    w, h = max(x1 - x0, 1), max(y1 - y0, 1)
    pos_x = MARGIN_X_PX * PX + x0 * EMU
    pos_y = MARGIN_Y_PX * PX + y0 * EMU
    ext_x, ext_y = w * EMU, h * EMU
    paths = []
    for ring in s["rings"]:
        pts = [(x - x0, y - y0) for x, y in ring]
        seg = [f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>']
        seg += [f'<a:lnTo><a:pt x="{x}" y="{y}"/></a:lnTo>' for x, y in pts[1:]]
        seg.append("<a:close/>")
        paths.append("".join(seg))
    name = s["comarca"]
    descr = "Municípios: " + ", ".join(municipios[name])
    anchors.append(
        "<xdr:absoluteAnchor>"
        f'<xdr:pos x="{pos_x}" y="{pos_y}"/><xdr:ext cx="{ext_x}" cy="{ext_y}"/>'
        '<xdr:sp macro="" textlink="">'
        "<xdr:nvSpPr>"
        f'<xdr:cNvPr id="{i + 2}" name={quoteattr(name)} descr={quoteattr(descr)}/>'
        "<xdr:cNvSpPr/>"
        "</xdr:nvSpPr>"
        "<xdr:spPr>"
        f'<a:xfrm><a:off x="{pos_x}" y="{pos_y}"/><a:ext cx="{ext_x}" cy="{ext_y}"/></a:xfrm>'
        "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>"
        f'<a:pathLst><a:path w="{w}" h="{h}">{"".join(paths)}</a:path></a:pathLst>'
        "</a:custGeom>"
        f'<a:solidFill><a:srgbClr val="{FILL_NEUTRO}"/></a:solidFill>'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:round/></a:ln>'
        "</xdr:spPr>"
        "<xdr:txBody>"
        '<a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/>'
        '<a:p><a:endParaRPr lang="pt-BR"/></a:p>'
        "</xdr:txBody>"
        "</xdr:sp>"
        "<xdr:clientData/>"
        "</xdr:absoluteAnchor>"
    )

# rótulos por cima de todos os polígonos: primeira letra no polo de inacessibilidade
LABEL_H_PX = 13
for i, s in enumerate(shapes):
    name = s["comarca"]
    lx, ly = s["label"]
    ext_x = round((len(name) * 5.6 + 8) * PX)
    ext_y = LABEL_H_PX * PX
    pos_x = MARGIN_X_PX * PX + lx * EMU - ext_x // 2  # centrado no polo
    pos_y = MARGIN_Y_PX * PX + ly * EMU - ext_y // 2
    anchors.append(
        "<xdr:absoluteAnchor>"
        f'<xdr:pos x="{pos_x}" y="{pos_y}"/><xdr:ext cx="{ext_x}" cy="{ext_y}"/>'
        '<xdr:sp macro="" textlink="">'
        "<xdr:nvSpPr>"
        f'<xdr:cNvPr id="{300 + i}" name={quoteattr("Nome - " + name)}/>'
        '<xdr:cNvSpPr txBox="1"/>'
        "</xdr:nvSpPr>"
        "<xdr:spPr>"
        f'<a:xfrm><a:off x="{pos_x}" y="{pos_y}"/><a:ext cx="{ext_x}" cy="{ext_y}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "<a:noFill/><a:ln><a:noFill/></a:ln>"
        "</xdr:spPr>"
        "<xdr:txBody>"
        '<a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr" anchorCtr="1"/>'
        "<a:lstStyle/>"
        '<a:p><a:pPr algn="ctr"/>'
        '<a:r><a:rPr lang="pt-BR" sz="800" b="1">'
        '<a:solidFill><a:srgbClr val="262626"/></a:solidFill></a:rPr>'
        f"<a:t>{escape(name)}</a:t></a:r></a:p>"
        "</xdr:txBody>"
        "</xdr:sp>"
        "<xdr:clientData/>"
        "</xdr:absoluteAnchor>"
    )

drawing = (
    XML_DECL
    + f'<xdr:wsDr xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}">'
    + "".join(anchors)
    + "</xdr:wsDr>"
)

vba_bin = ovba.build_vba_project(
    doc_modules=[
        ("ThisWorkbook", VBA_THISWORKBOOK, True),
        ("Sheet1", VBA_SHEET_TMPL.format(name="Sheet1"), True),
        ("Sheet2", VBA_SHEET_TMPL.format(name="Sheet2"), True),
        ("Sheet3", VBA_SHEET_TMPL.format(name="Sheet3"), True),
    ],
    std_modules=[("Modulo1", VBA_MODULO1, False)],
)

parts = {
    "[Content_Types].xml": content_types,
    "_rels/.rels": root_rels,
    "xl/workbook.xml": workbook,
    "xl/_rels/workbook.xml.rels": workbook_rels,
    "xl/styles.xml": styles,
    "xl/worksheets/sheet1.xml": sheet1,
    "xl/worksheets/_rels/sheet1.xml.rels": sheet1_rels,
    "xl/worksheets/sheet2.xml": sheet2,
    "xl/worksheets/sheet3.xml": sheet3,
    "xl/drawings/drawing1.xml": drawing,
    "xl/vbaProject.bin": vba_bin,
}
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for path, content in parts.items():
        z.writestr(path, content.encode("utf-8") if isinstance(content, str) else content)

print(f"wrote {OUT.name}: {OUT.stat().st_size:,} bytes, {len(shapes)} shapes + {len(shapes)} labels, "
      f"vbaProject.bin: {len(vba_bin):,} bytes")
