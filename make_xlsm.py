#!/usr/bin/env python3
"""
make_xlsm.py — generate a macro-enabled Excel file (.xlsm) with a working VBA
project, a pre-filled data table, and Form Control buttons wired to the macros.

Pure standard library only (struct, zipfile, io, argparse). No Excel, no
LibreOffice, no third-party packages required. Works on macOS / Windows / Linux
and in cloud sandboxes (e.g. Claude Code in the browser).

    python3 make_xlsm.py                 # -> ./Sales_Report.xlsm
    python3 make_xlsm.py -o report.xlsm  # custom output path

Edit the CONFIG section (HEADERS / ROWS / BUTTONS / MODULE1_SRC) to change the
table data, the buttons, or the macro code.

How it works (the non-obvious part): an .xlsm is a ZIP that contains an OLE2
"Compound File" (xl/vbaProject.bin) holding the VBA. This script builds that
compound file by hand — including MS-OVBA compression of the module source —
so no Office install is needed to produce a file Excel opens natively.
"""
import struct, zipfile, io, argparse

# =====================================================================
# CONFIG — edit this part
# =====================================================================
SHEET_NAME = "Data"

HEADERS = ["ID", "Region", "Product", "Units", "Unit Price", "Total"]
ROWS = [
    (1, "East",  "Laptop",   12, 1200),
    (2, "West",  "Monitor",  30, 250),
    (3, "North", "Keyboard", 55, 45),
    (4, "South", "Mouse",    80, 25),
    (5, "East",  "Monitor",  18, 250),
    (6, "West",  "Laptop",    7, 1200),
    (7, "North", "Mouse",    60, 25),
    (8, "South", "Keyboard", 40, 45),
    (9, "East",  "Webcam",   22, 75),
    (10,"West",  "Webcam",   15, 75),
    (11,"North", "Laptop",    9, 1200),
    (12,"South", "Monitor",  26, 250),
]
# (label shown on the button, macro name to run)
BUTTONS = [
    ("Sort by Total",   "SortByTotalDesc"),
    ("Highlight Top",   "HighlightAboveAverage"),
    ("Clear Colors",    "ClearHighlights"),
    ("Add Record",      "AddRecord"),
    ("Region Summary",  "BuildRegionSummary"),
    ("Show Stats",      "ShowStats"),
]

# VBA — standard module with the macros (LF here, converted to CRLF on write).
MODULE1_SRC = '''Attribute VB_Name = "Module1"
Option Explicit

' --- Layout constants for the sales table on sheet "Data" ---
Private Const HDR_ROW As Long = 1
Private Const FIRST_COL As Long = 1   ' column A
Private Const LAST_COL As Long = 6    ' column F (Total)
Private Const TOTAL_COL As Long = 6
Private Const REGION_COL As Long = 2

' Worksheet that holds the data
Private Function DataSheet() As Worksheet
    Set DataSheet = ThisWorkbook.Worksheets("Data")
End Function

' Last filled row of the table
Private Function LastDataRow() As Long
    Dim ws As Worksheet
    Set ws = DataSheet()
    LastDataRow = ws.Cells(ws.Rows.Count, FIRST_COL).End(xlUp).Row
End Function

Sub SortByTotalDesc()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim lastRow As Long: lastRow = LastDataRow()
    ws.Range(ws.Cells(HDR_ROW, FIRST_COL), ws.Cells(lastRow, LAST_COL)).Sort _
        Key1:=ws.Cells(HDR_ROW + 1, TOTAL_COL), Order1:=xlDescending, Header:=xlYes
    MsgBox "Sorted by Total (high to low).", vbInformation, "Sort"
End Sub

Sub HighlightAboveAverage()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim lastRow As Long: lastRow = LastDataRow()
    Dim avg As Double, r As Long
    avg = Application.WorksheetFunction.Average(ws.Range(ws.Cells(2, TOTAL_COL), ws.Cells(lastRow, TOTAL_COL)))
    For r = HDR_ROW + 1 To lastRow
        With ws.Range(ws.Cells(r, FIRST_COL), ws.Cells(r, LAST_COL)).Interior
            If ws.Cells(r, TOTAL_COL).Value > avg Then
                .Color = RGB(198, 239, 206)
            Else
                .ColorIndex = xlNone
            End If
        End With
    Next r
    MsgBox "Rows above the average total (" & Format(avg, "#,##0.00") & ") are highlighted.", vbInformation, "Highlight"
End Sub

Sub ClearHighlights()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim lastRow As Long: lastRow = LastDataRow()
    ws.Range(ws.Cells(HDR_ROW + 1, FIRST_COL), ws.Cells(lastRow, LAST_COL)).Interior.ColorIndex = xlNone
    MsgBox "Highlighting cleared.", vbInformation, "Clear"
End Sub

Sub AddRecord()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim newRow As Long: newRow = LastDataRow() + 1
    Dim prod As String, reg As String, units As String, price As String
    prod = InputBox("Product name:", "Add record")
    If Len(prod) = 0 Then Exit Sub
    reg = InputBox("Region (East/West/North/South):", "Add record")
    units = InputBox("Units (number):", "Add record")
    price = InputBox("Unit price (number):", "Add record")
    If Not IsNumeric(units) Or Not IsNumeric(price) Then
        MsgBox "Units and price must be numbers.", vbExclamation, "Add record"
        Exit Sub
    End If
    ws.Cells(newRow, 1).Value = ws.Cells(newRow - 1, 1).Value + 1
    ws.Cells(newRow, 2).Value = reg
    ws.Cells(newRow, 3).Value = prod
    ws.Cells(newRow, 4).Value = CDbl(units)
    ws.Cells(newRow, 5).Value = CDbl(price)
    ws.Cells(newRow, 6).Formula = "=D" & newRow & "*E" & newRow
    ws.Columns("A:F").AutoFit
    MsgBox "Record added on row " & newRow & ".", vbInformation, "Add record"
End Sub

Sub BuildRegionSummary()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim lastRow As Long: lastRow = LastDataRow()
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("Summary")
    On Error GoTo 0
    If sh Is Nothing Then
        Set sh = ThisWorkbook.Worksheets.Add(After:=ws)
        sh.Name = "Summary"
    End If
    sh.Cells.Clear
    sh.Range("A1").Value = "Region"
    sh.Range("B1").Value = "Total Sales"
    sh.Range("C1").Value = "Records"
    sh.Range("A1:C1").Font.Bold = True
    Dim regions As Variant
    regions = Array("East", "West", "North", "South")
    Dim i As Long, outRow As Long: outRow = 2
    Dim rngRegion As Range, rngTotal As Range
    Set rngRegion = ws.Range(ws.Cells(2, REGION_COL), ws.Cells(lastRow, REGION_COL))
    Set rngTotal = ws.Range(ws.Cells(2, TOTAL_COL), ws.Cells(lastRow, TOTAL_COL))
    For i = LBound(regions) To UBound(regions)
        Dim s As Double, c As Long
        s = Application.WorksheetFunction.SumIf(rngRegion, regions(i), rngTotal)
        c = Application.WorksheetFunction.CountIf(rngRegion, regions(i))
        If c > 0 Then
            sh.Cells(outRow, 1).Value = regions(i)
            sh.Cells(outRow, 2).Value = s
            sh.Cells(outRow, 3).Value = c
            outRow = outRow + 1
        End If
    Next i
    sh.Range("B2:B" & outRow - 1).NumberFormat = "#,##0.00"
    sh.Columns("A:C").AutoFit
    sh.Activate
    MsgBox "Region summary rebuilt on sheet ""Summary"".", vbInformation, "Summary"
End Sub

Sub ShowStats()
    Dim ws As Worksheet: Set ws = DataSheet()
    Dim lastRow As Long: lastRow = LastDataRow()
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(2, TOTAL_COL), ws.Cells(lastRow, TOTAL_COL))
    Dim wf As Object: Set wf = Application.WorksheetFunction
    MsgBox "Records: " & (lastRow - HDR_ROW) & vbCrLf & _
           "Total sales: " & Format(wf.Sum(rng), "#,##0.00") & vbCrLf & _
           "Average: " & Format(wf.Average(rng), "#,##0.00") & vbCrLf & _
           "Max: " & Format(wf.Max(rng), "#,##0.00") & vbCrLf & _
           "Min: " & Format(wf.Min(rng), "#,##0.00"), vbInformation, "Statistics"
End Sub
'''

THISWB_SRC = '''Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'''

SHEET1_SRC = '''Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'''

# code page used for the (ANSI) VBA streams; cp1251 keeps Cyrillic in strings working
CP = "cp1251"
# module list: (name, type_id 0x0021=standard / 0x0022=document, source)
MODULES = [
    ("Module1",      0x0021, MODULE1_SRC),
    ("ThisWorkbook", 0x0022, THISWB_SRC),
    ("Sheet1",       0x0022, SHEET1_SRC),
]

def _src(name):
    return next(s for n, _t, s in MODULES if n == name).replace("\n", "\r\n")

# =====================================================================
# MS-OVBA compression (all-literal, multi-chunk)
# =====================================================================
def ovba_compress(data: bytes) -> bytes:
    out = bytearray([0x01])  # CompressedContainer signature
    CHUNK = 2048
    i = 0
    while i < len(data):
        chunk = data[i:i+CHUNK]; i += CHUNK
        body = bytearray(); j = 0
        while j < len(chunk):
            body.append(0x00); body.extend(chunk[j:j+8]); j += 8
        header = 0xB000 | ((len(body) - 1) & 0x0FFF)
        out += struct.pack("<H", header) + body
    return bytes(out)

def rec(rid, data: bytes) -> bytes:
    return struct.pack("<HI", rid, len(data)) + data

# =====================================================================
# vbaProject.bin streams
# =====================================================================
def build_dir():
    d = bytearray()
    d += rec(0x0001, struct.pack("<I", 1))
    d += rec(0x0002, struct.pack("<I", 0x409))
    d += rec(0x0014, struct.pack("<I", 0x409))
    d += rec(0x0003, struct.pack("<H", 1251))
    d += rec(0x0004, b"VBAProject")
    d += rec(0x0005, b""); d += rec(0x0040, b"")
    d += rec(0x0006, b""); d += rec(0x003D, b"")
    d += rec(0x0007, struct.pack("<I", 0))
    d += rec(0x0008, struct.pack("<I", 0))
    d += struct.pack("<HI", 0x0009, 4) + struct.pack("<I", 1708) + struct.pack("<H", 0)
    d += rec(0x000C, b""); d += rec(0x003C, b"")
    d += rec(0x000F, struct.pack("<H", len(MODULES)))
    d += rec(0x0013, struct.pack("<H", 0xFFFF))
    for name, type_id, _src_ in MODULES:
        nm = name.encode(CP); nu = name.encode("utf-16-le")
        d += rec(0x0019, nm); d += rec(0x0047, nu)
        d += rec(0x001A, nm); d += rec(0x0032, nu)
        d += rec(0x001C, b""); d += rec(0x0048, b"")
        d += rec(0x0031, struct.pack("<I", 0))
        d += rec(0x001E, struct.pack("<I", 0))
        d += rec(0x002C, struct.pack("<H", 0xFFFF))
        d += struct.pack("<HI", type_id, 0)
        d += struct.pack("<HI", 0x002B, 0)
    d += struct.pack("<HI", 0x0010, 0)
    return bytes(d)

def build_project():
    lines = [
        'ID="{5DD7E1A3-1111-2222-3333-444455556666}"',
        "Document=ThisWorkbook/&H00000000",
        "Document=Sheet1/&H00000000",
        "Module=Module1",
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        'CMG="0000000000000000000000000000"',
        'DPB="0000000000000000000000000000"',
        'GC="000000000000000000000000"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
        "[Workspace]",
        "ThisWorkbook=0, 0, 0, 0, C",
        "Sheet1=0, 0, 0, 0, C",
        "Module1=0, 0, 0, 0, C",
        "",
    ]
    return ("\r\n".join(lines)).encode(CP)

def build_projectwm():
    out = bytearray()
    for name, _t, _s in MODULES:
        out += name.encode(CP) + b"\x00" + name.encode("utf-16-le") + b"\x00\x00"
    out += b"\x00\x00"
    return bytes(out)

def build_vba_project_stream():
    return struct.pack("<HHBH", 0x61CC, 0xFFFF, 0x00, 0x0000)

# =====================================================================
# Compound File (OLE2) writer
# =====================================================================
FREESECT = 0xFFFFFFFF; ENDOFCHAIN = 0xFFFFFFFE; FATSECT = 0xFFFFFFFD

def _name_bytes(name):
    b = name.encode("utf-16-le") + b"\x00\x00"
    assert len(b) <= 64
    return b.ljust(64, b"\x00"), len(b)

def dir_entry(name, etype, color, left, right, child, start, size):
    nb, nl = _name_bytes(name)
    e = bytearray()
    e += nb + struct.pack("<H", nl) + struct.pack("<B", etype) + struct.pack("<B", color)
    e += struct.pack("<III", left & 0xFFFFFFFF, right & 0xFFFFFFFF, child & 0xFFFFFFFF)
    e += b"\x00" * 16 + struct.pack("<I", 0) + struct.pack("<QQ", 0, 0)
    e += struct.pack("<I", start & 0xFFFFFFFF) + struct.pack("<Q", size)
    assert len(e) == 128
    return bytes(e)

def empty_entry():
    e = bytearray(128)
    struct.pack_into("<I", e, 68, FREESECT)
    struct.pack_into("<I", e, 72, FREESECT)
    struct.pack_into("<I", e, 76, FREESECT)
    return bytes(e)

def build_cfb(streams):
    SEC = 512; MINI = 64; CUTOFF = 4096
    mini_data = bytearray(); mini_fat = []; mini_starts = {}; big_ids = []
    for sid, name, etype, data, *_ in streams:
        if etype != 2 or not data:
            continue
        if len(data) >= CUTOFF:
            big_ids.append(sid); continue
        start = len(mini_data) // MINI; mini_starts[sid] = start
        nsec = (len(data) + MINI - 1) // MINI
        for k in range(nsec):
            mini_fat.append(start + k + 1)
        mini_fat[-1] = ENDOFCHAIN
        mini_data += data + b"\x00" * (nsec*MINI - len(data))
    mini_stream = bytes(mini_data)

    minifat_bytes = b"".join(struct.pack("<I", x) for x in mini_fat)
    MF = (len(minifat_bytes) + SEC - 1) // SEC if minifat_bytes else 0
    minifat_bytes = minifat_bytes.ljust(MF*SEC, b"\xFF")
    MS = (len(mini_stream) + SEC - 1) // SEC if mini_stream else 0
    mini_stream_padded = mini_stream.ljust(MS*SEC, b"\x00")

    D = (len(streams) + 3) // 4
    data_by_id = {s[0]: s[3] for s in streams}
    big_sec = {sid: (len(data_by_id[sid]) + SEC - 1) // SEC for sid in big_ids}
    big_total = sum(big_sec.values())

    base_dir = 0; base_mf = D; base_ms = D + MF; base_big = D + MF + MS
    nonfat = D + MF + MS + big_total
    F = 1
    while (nonfat + F + 127) // 128 > F:
        F += 1
    base_fat = nonfat; total = nonfat + F

    fat = [FREESECT] * (F * 128)
    def chain(start, count):
        for k in range(count):
            fat[start + k] = start + k + 1
        fat[start + count - 1] = ENDOFCHAIN
    if D: chain(base_dir, D)
    if MF: chain(base_mf, MF)
    if MS: chain(base_ms, MS)
    big_starts = {}; cur = base_big; big_payload = bytearray()
    for sid in big_ids:
        big_starts[sid] = cur; n = big_sec[sid]; chain(cur, n); cur += n
        dd = data_by_id[sid]; big_payload += dd + b"\x00" * (n*SEC - len(dd))
    for k in range(F):
        fat[base_fat + k] = FATSECT

    ministream_start = base_ms if MS else ENDOFCHAIN
    dirbytes = bytearray()
    for sid, name, etype, data, left, right, child in streams:
        if etype == 5:
            dirbytes += dir_entry(name, etype, 1, left, right, child, ministream_start, len(mini_stream))
        elif etype == 1:
            dirbytes += dir_entry(name, etype, 1, left, right, child, 0, 0)
        else:
            size = len(data) if data else 0
            st = big_starts[sid] if sid in big_starts else mini_starts.get(sid, ENDOFCHAIN)
            dirbytes += dir_entry(name, etype, 1, left, right, child, st, size)
    while len(dirbytes) < D * SEC:
        dirbytes += empty_entry()

    sectors = bytes(dirbytes) + minifat_bytes + mini_stream_padded + bytes(big_payload)
    sectors += b"".join(struct.pack("<I", x) for x in fat)
    assert len(sectors) == total * SEC

    h = bytearray()
    h += b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\x00"*16
    h += struct.pack("<HHHHH", 0x003E, 0x0003, 0xFFFE, 0x0009, 0x0006)
    h += b"\x00"*6 + struct.pack("<III", 0, F, base_dir)
    h += struct.pack("<II", 0, 0x00001000)
    h += struct.pack("<II", base_mf if MF else ENDOFCHAIN, MF)
    h += struct.pack("<II", ENDOFCHAIN, 0)
    difat = [base_fat + k for k in range(F)] + [FREESECT] * (109 - F)
    for x in difat:
        h += struct.pack("<I", x)
    assert len(h) == 512
    return bytes(h) + sectors

def build_vba_bin():
    dir_stream = ovba_compress(build_dir())
    s = []
    s.append((0, "Root Entry", 5, None, FREESECT, FREESECT, 1))
    s.append((1, "PROJECT", 2, build_project(), 3, 2, FREESECT))
    s.append((2, "PROJECTwm", 2, build_projectwm(), FREESECT, FREESECT, FREESECT))
    s.append((3, "VBA", 1, None, FREESECT, FREESECT, 6))
    s.append((4, "_VBA_PROJECT", 2, build_vba_project_stream(), FREESECT, FREESECT, FREESECT))
    s.append((5, "dir", 2, dir_stream, FREESECT, 8, FREESECT))
    s.append((6, "Module1", 2, ovba_compress(_src("Module1").encode(CP)), 5, 7, FREESECT))
    s.append((7, "ThisWorkbook", 2, ovba_compress(_src("ThisWorkbook").encode(CP)), FREESECT, 4, FREESECT))
    s.append((8, "Sheet1", 2, ovba_compress(_src("Sheet1").encode(CP)), FREESECT, FREESECT, FREESECT))
    return build_cfb(s)

# =====================================================================
# .xlsm package parts
# =====================================================================
def _col(i):  # 1 -> A
    return chr(ord("A") + i - 1)

def _esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def build_sheet(with_buttons):
    o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    rns = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    o.append(rns)
    o.append('<sheetPr codeName="Sheet1"/>')
    o.append('<cols><col min="1" max="6" width="13" customWidth="1"/></cols>')
    o.append("<sheetData>")
    hdr = "".join(f'<c r="{_col(i)}1" s="1" t="inlineStr"><is><t>{_esc(h)}</t></is></c>'
                  for i, h in enumerate(HEADERS, 1))
    o.append(f'<row r="1">{hdr}</row>')
    for idx, (rid, region, product, units, price) in enumerate(ROWS, 2):
        total = units * price
        c = (f'<c r="A{idx}"><v>{rid}</v></c>'
             f'<c r="B{idx}" t="inlineStr"><is><t>{_esc(region)}</t></is></c>'
             f'<c r="C{idx}" t="inlineStr"><is><t>{_esc(product)}</t></is></c>'
             f'<c r="D{idx}"><v>{units}</v></c>'
             f'<c r="E{idx}"><v>{price}</v></c>'
             f'<c r="F{idx}"><f>D{idx}*E{idx}</f><v>{total}</v></c>')
        o.append(f'<row r="{idx}">{c}</row>')
    o.append("</sheetData>")
    if with_buttons:
        o.append('<legacyDrawing r:id="rId1"/>')
    o.append("</worksheet>")
    return "\n".join(o)

def build_vml():
    shapes = []
    for k, (label, macro) in enumerate(BUTTONS):
        sid = 1025 + k; top = 4 + k*38; fr = k*3; to = k*3 + 2
        shapes.append(
f'''  <v:shape id="_x0000_s{sid}" type="#_x0000_t201"
    style='position:absolute;margin-left:480pt;margin-top:{top}pt;width:130pt;height:34pt;z-index:{k+1};mso-wrap-style:tight'
    o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto">
   <v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>
   <o:lock v:ext="edit" rotation="t"/>
   <v:textbox style='mso-direction-alt:auto' o:singleclick="f">
    <div style='text-align:center'><font face="Calibri" size="220" color="auto">{_esc(label)}</font></div>
   </v:textbox>
   <x:ClientData ObjectType="Button">
    <x:Anchor>7, 10, {fr}, 2, 9, 20, {to}, 6</x:Anchor>
    <x:PrintObject>False</x:PrintObject>
    <x:AutoFill>False</x:AutoFill>
    <x:FmlaMacro>{_esc(macro)}</x:FmlaMacro>
    <x:TextHAlign>Center</x:TextHAlign>
    <x:TextVAlign>Center</x:TextVAlign>
   </x:ClientData>
  </v:shape>''')
    return ('''<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
 <v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path shadowok="f" o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>
  <o:lock v:ext="edit" shapetype="t"/>
 </v:shapetype>
''' + "\n".join(shapes) + "\n</xml>")

def content_types(with_buttons):
    vml = '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' if with_buttons else ""
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
{vml}
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>'''

RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

WORKBOOK = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<workbookPr codeName="ThisWorkbook"/>
<sheets><sheet name="{SHEET_NAME}" sheetId="1" r:id="rId1"/></sheets>
</workbook>'''

WB_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>'''

SHEET_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
</Relationships>'''

STYLES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="2"><xf/><xf fontId="1" applyFont="1"/></cellXfs>
</styleSheet>'''

def build_xlsm(path, with_buttons=True):
    vba = build_vba_bin()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types(with_buttons))
        z.writestr("_rels/.rels", RELS)
        z.writestr("xl/workbook.xml", WORKBOOK)
        z.writestr("xl/_rels/workbook.xml.rels", WB_RELS)
        z.writestr("xl/worksheets/sheet1.xml", build_sheet(with_buttons))
        z.writestr("xl/styles.xml", STYLES)
        z.writestr("xl/vbaProject.bin", vba)
        if with_buttons:
            z.writestr("xl/worksheets/_rels/sheet1.xml.rels", SHEET_RELS)
            z.writestr("xl/drawings/vmlDrawing1.vml", build_vml())
    with open(path, "wb") as f:
        f.write(buf.getvalue())
    return path

def main():
    ap = argparse.ArgumentParser(description="Generate a macro-enabled .xlsm with data table and buttons.")
    ap.add_argument("-o", "--output", default="Sales_Report.xlsm", help="output .xlsm path")
    ap.add_argument("--no-buttons", action="store_true", help="skip Form Control buttons")
    args = ap.parse_args()
    out = build_xlsm(args.output, with_buttons=not args.no_buttons)
    print("Created:", out)
    print("Open in Excel, enable macros, then use the buttons or Tools > Macro > Macros.")

if __name__ == "__main__":
    main()
