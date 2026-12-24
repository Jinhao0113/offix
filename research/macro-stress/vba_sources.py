#!/usr/bin/env python3
"""Generate properly encoded VBA (.bas/.cls) and VBScript (.vbs) sources for Office 2024 macro stress tests.

Encoding rules:
- VBA .bas/.cls files: cp936 (GBK) with CRLF line endings (matches VBE7 ANSI codepage under zh_CN.UTF-8).
- VBScript .vbs files: UTF-16 LE with BOM ('utf-16') with CRLF line endings (safe for Unicode paths/strings in cscript.exe).
"""
from pathlib import Path


def _write_gbk(path: Path, text: str) -> Path:
    crlf = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    path.write_bytes(crlf.encode("gbk"))
    return path


def _write_utf16(path: Path, text: str) -> Path:
    crlf = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    path.write_bytes(crlf.encode("utf-16"))
    return path


def _write_utf8(path: Path, text: str) -> Path:
    crlf = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    path.write_bytes(crlf.encode("utf-8"))
    return path


def generate_all(gen_dir: Path) -> dict[str, Path]:
    gen_dir.mkdir(parents=True, exist_ok=True)
    paths: dict[str, Path] = {}

    # ------------------------------------------------------------------
    # Suite 0: preflight.vbs
    # ------------------------------------------------------------------
    paths["preflight_vbs"] = _write_utf16(
        gen_dir / "preflight.vbs",
        r'''Option Explicit

Dim logPath, fso
logPath = "Z:\work\results\preflight.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

Sub TestCOM(progId)
    Dim obj, t0
    On Error Resume Next
    Err.Clear
    t0 = Timer
    Set obj = CreateObject(progId)
    If Err.Number <> 0 Then
        LogStep "com_" & progId, "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Err.Clear
    Else
        LogStep "com_" & progId, "PASS", CStr(Int((Timer - t0) * 1000)) & "ms|created"
        Set obj = Nothing
    End If
End Sub

Sub TestOfficeApp(label, progId, kind)
    Dim app, doc, t0, vbpName, ver
    On Error Resume Next
    Err.Clear
    t0 = Timer
    Set app = CreateObject(progId)
    If Err.Number <> 0 Then
        LogStep "app_" & label & "_create", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Err.Clear
        Exit Sub
    End If
    ver = CStr(app.Version)
    LogStep "app_" & label & "_create", "PASS", CStr(Int((Timer - t0) * 1000)) & "ms|Version=" & ver

    Err.Clear
    app.Visible = True
    If Err.Number <> 0 Then
        LogStep "app_" & label & "_visible", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
        Err.Clear
    Else
        LogStep "app_" & label & "_visible", "PASS", "Visible=True"
    End If

    Err.Clear
    If kind = "excel" Then
        app.DisplayAlerts = False
        Set doc = app.Workbooks.Add
        vbpName = doc.VBProject.Name
    ElseIf kind = "word" Then
        app.DisplayAlerts = 0
        Set doc = app.Documents.Add
        vbpName = doc.VBProject.Name
    ElseIf kind = "ppt" Then
        app.DisplayAlerts = 1
        Set doc = app.Presentations.Add
        vbpName = doc.VBProject.Name
    End If

    If Err.Number <> 0 Then
        LogStep "app_" & label & "_vbproject", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Err.Clear
    Else
        LogStep "app_" & label & "_vbproject", "PASS", "VBProject.Name=" & vbpName
    End If

    Err.Clear
    If Not doc Is Nothing Then
        If kind = "excel" Then
            doc.Close False
        ElseIf kind = "word" Then
            doc.Close 0
        ElseIf kind = "ppt" Then
            doc.Close
        End If
    End If
    Set doc = Nothing
    app.Quit
    If Err.Number <> 0 Then
        LogStep "app_" & label & "_quit", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
        Err.Clear
    Else
        LogStep "app_" & label & "_quit", "PASS", "clean_quit"
    End If
    Set app = Nothing
End Sub

TestCOM "Scripting.Dictionary"
TestCOM "Scripting.FileSystemObject"
TestCOM "VBScript.RegExp"
TestCOM "MSXML2.DOMDocument.6.0"
TestCOM "ADODB.Stream"
TestCOM "WScript.Shell"
TestCOM "Forms.DataObject.1"

TestOfficeApp "excel", "Excel.Application", "excel"
TestOfficeApp "word", "Word.Application", "word"
TestOfficeApp "powerpoint", "PowerPoint.Application", "ppt"

LogStep "preflight_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 1: Excel Heavy modules + VBS driver
    # ------------------------------------------------------------------
    paths["clsLedgerEntry"] = _write_gbk(
        gen_dir / "clsLedgerEntry.cls",
        r'''VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsLedgerEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event ThresholdExceeded(ByVal Sku As String, ByVal Amount As Double, ByVal Index As Long)

Private mSku As String
Private mAmount As Double

Public Property Get Sku() As String
    Sku = mSku
End Property

Public Property Let Sku(ByVal v As String)
    mSku = v
End Property

Public Property Get Amount() As Double
    Amount = mAmount
End Property

Public Sub RecordAmount(ByVal Sku As String, ByVal Amount As Double, ByVal Threshold As Double, ByVal Idx As Long)
    mSku = Sku
    mAmount = Amount
    If Amount >= Threshold Then
        RaiseEvent ThresholdExceeded(Sku, Amount, Idx)
    End If
End Sub
''',
    )

    paths["clsAuditListener"] = _write_gbk(
        gen_dir / "clsAuditListener.cls",
        r'''VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAuditListener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mEntry As clsLedgerEntry
Public EventCount As Long
Public TotalAmount As Double
Public LastSku As String

Public Sub Attach(ByVal entry As clsLedgerEntry)
    Set mEntry = entry
End Sub

Public Sub Detach()
    Set mEntry = Nothing
End Sub

Private Sub mEntry_ThresholdExceeded(ByVal Sku As String, ByVal Amount As Double, ByVal Index As Long)
    EventCount = EventCount + 1
    TotalAmount = TotalAmount + Amount
    LastSku = Sku & "#" & CStr(Index)
End Sub
''',
    )

    paths["modWin64Api"] = _write_gbk(
        gen_dir / "modWin64Api.bas",
        r'''Attribute VB_Name = "modWin64Api"
Option Explicit

Public Type MEMORYSTATUSEX
    dwLength As Long
    dwMemoryLoad As Long
    ullTotalPhys As LongLong
    ullAvailPhys As LongLong
    ullTotalPageFile As LongLong
    ullAvailPageFile As LongLong
    ullTotalVirtual As LongLong
    ullAvailVirtual As LongLong
    ullAvailExtendedVirtual As LongLong
End Type

Public Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
Public Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Public Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
Public Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Public Declare PtrSafe Function GlobalMemoryStatusEx Lib "kernel32" (ByRef lpBuffer As MEMORYSTATUSEX) As Long

Public Function RunWin64ApiProbe() As String
    Dim t0 As LongLong, t1 As LongLong
    Dim qpc1 As Currency, qpc2 As Currency, qpf As Currency
    Dim okQpf As Long, okQpc1 As Long, okQpc2 As Long
    Dim cx As Long, cy As Long
    Dim mem As MEMORYSTATUSEX, okMem As Long
    Dim totalMB As Double, availMB As Double

    t0 = GetTickCount64()
    cx = GetSystemMetrics(0)
    cy = GetSystemMetrics(1)
    okQpf = QueryPerformanceFrequency(qpf)
    okQpc1 = QueryPerformanceCounter(qpc1)
    Dim i As Long, acc As Double
    For i = 1 To 50000
        acc = acc + Sqr(i)
    Next i
    okQpc2 = QueryPerformanceCounter(qpc2)
    t1 = GetTickCount64()

    mem.dwLength = LenB(mem)
    okMem = GlobalMemoryStatusEx(mem)
    If okMem <> 0 Then
        totalMB = CDbl(mem.ullTotalPhys) / (1024# * 1024#)
        availMB = CDbl(mem.ullAvailPhys) / (1024# * 1024#)
    End If

    If okQpf = 0 Or okQpc1 = 0 Or okQpc2 = 0 Or okMem = 0 Or cx <= 0 Or cy <= 0 Then
        Err.Raise vbObjectError + 101, "RunWin64ApiProbe", _
            "API check failed: qpf=" & okQpf & " qpc=" & okQpc1 & "/" & okQpc2 & " mem=" & okMem & " scr=" & cx & "x" & cy
    End If

    RunWin64ApiProbe = "tickDelta=" & CStr(t1 - t0) & _
        ",qpcDelta=" & Format((qpc2 - qpc1) / qpf * 1000#, "0.00") & "ms" & _
        ",scr=" & cx & "x" & cy & _
        ",memLenB=" & LenB(mem) & _
        ",memLoad=" & mem.dwMemoryLoad & "%" & _
        ",totalMB=" & Format(totalMB, "0") & _
        ",availMB=" & Format(availMB, "0")
End Function
''',
    )

    paths["modHeavyExcel"] = _write_gbk(
        gen_dir / "modHeavyExcel.bas",
        r'''Attribute VB_Name = "modHeavyExcel"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\excel_heavy.steps.log"
Private Const ROW_COUNT As Long = 25000

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer
    Dim clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Function RunHeavyExcelSuite() As String
    Dim wsRaw As Worksheet, wsSum As Worksheet, wsFilt As Worksheet, wsPivot As Worksheet, wsChart As Worksheet, wsMeta As Worksheet
    Dim t0 As Double, detail As String
    Dim regions As Variant, depts As Variant, quarters As Variant
    Dim dataArr() As Variant
    Dim dictAgg As Object, dictCnt As Object
    Dim regSum As Double, grandTotalVBA As Double
    Dim i As Long, rIdx As Long, dIdx As Long, qIdx As Long
    Dim regName As String, deptName As String, qName As String, sku As String
    Dim qty As Long, price As Double, disc As Double, taxRate As Double
    Dim gross As Double, net As Double, taxAmt As Double, grand As Double
    Dim key As String
    Dim failCount As Long

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    ' Step 1: Win64 API FFI
    On Error GoTo ErrWin64
    t0 = Timer
    detail = RunWin64ApiProbe()
    LogStep "win64_api_ffi", "PASS", Format((Timer - t0) * 1000, "0") & "ms|" & detail
    GoTo AfterWin64
ErrWin64:
    failCount = failCount + 1
    LogStep "win64_api_ffi", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterWin64
AfterWin64:

    ' Step 2: VBA OOP & WithEvents (moved to Step 11 so Steps 3-10 complete even if WithEvents crashes)
    GoTo AfterOOP
AfterOOP:

    ' Prepare sheets
    On Error GoTo ErrSheets
    Set wsRaw = ThisWorkbook.Worksheets(1)
    wsRaw.Name = "RawData"
    Set wsSum = ThisWorkbook.Worksheets.Add(After:=wsRaw): wsSum.Name = "Summary"
    Set wsFilt = ThisWorkbook.Worksheets.Add(After:=wsSum): wsFilt.Name = "FilteredTop"
    Set wsPivot = ThisWorkbook.Worksheets.Add(After:=wsFilt): wsPivot.Name = "PivotSheet"
    Set wsChart = ThisWorkbook.Worksheets.Add(After:=wsPivot): wsChart.Name = "Charts"
    Set wsMeta = ThisWorkbook.Worksheets.Add(After:=wsChart): wsMeta.Name = "Meta"
    wsMeta.Range("A1").Value = "Metric"
    wsMeta.Range("B1").Value = "Value"
    wsMeta.Range("A2").Value = "ReopenCount"
    wsMeta.Range("B2").Value = 0
    wsMeta.Range("A3").Value = "ChangeEvents"
    wsMeta.Range("B3").Value = 0
    LogStep "sheets_setup", "PASS", "created 6 sheets"
    GoTo AfterSheets
ErrSheets:
    failCount = failCount + 1
    LogStep "sheets_setup", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Resume AfterSheets
AfterSheets:

    ' Step 3: Bulk 25,000 x 14 Variant array
    On Error GoTo ErrBulk
    t0 = Timer
    regions = Array("华东", "华南", "华北", "西南", "西北")
    depts = Array("企业部", "零售部", "渠道部", "政企部")
    quarters = Array("Q1", "Q2", "Q3", "Q4")

    wsRaw.Range("A1:N1").Value = Array("序号", "日期", "区域", "部门", "季度", "SKU编码", "数量", "单价", "折扣", "税率", "毛额", "净额", "税额", "含税总额")
    ReDim dataArr(1 To ROW_COUNT, 1 To 14)
    Set dictAgg = CreateObject("Scripting.Dictionary")
    Set dictCnt = CreateObject("Scripting.Dictionary")
    grandTotalVBA = 0

    Dim baseDate As Date
    baseDate = DateSerial(2026, 1, 1)
    For i = 1 To ROW_COUNT
        rIdx = (i - 1) Mod 5
        dIdx = ((i - 1) \ 5) Mod 4
        qIdx = ((i - 1) \ 20) Mod 4
        regName = regions(rIdx)
        deptName = depts(dIdx)
        qName = quarters(qIdx)
        sku = "SKU-" & regName & "-" & Format(((i - 1) Mod 500) + 1, "00000")
        qty = ((i * 7) Mod 40) + 1
        price = Round(15 + ((i * 13) Mod 300) + ((i Mod 100) / 100#), 2)
        disc = ((i Mod 4) * 5) / 100#
        taxRate = 0.13
        gross = Round(qty * price, 2)
        net = Round(gross * (1 - disc), 2)
        taxAmt = Round(net * taxRate, 2)
        grand = Round(net + taxAmt, 2)

        dataArr(i, 1) = i
        dataArr(i, 2) = baseDate + ((i - 1) Mod 360)
        dataArr(i, 3) = regName
        dataArr(i, 4) = deptName
        dataArr(i, 5) = qName
        dataArr(i, 6) = sku
        dataArr(i, 7) = qty
        dataArr(i, 8) = price
        dataArr(i, 9) = disc
        dataArr(i, 10) = taxRate
        dataArr(i, 11) = gross
        dataArr(i, 12) = net
        dataArr(i, 13) = taxAmt
        dataArr(i, 14) = grand

        key = regName & "|" & deptName & "|" & qName
        If dictAgg.Exists(key) Then
            dictAgg(key) = dictAgg(key) + net
            dictCnt(key) = dictCnt(key) + 1
        Else
            dictAgg.Add key, net
            dictCnt.Add key, 1
        End If
        grandTotalVBA = grandTotalVBA + net
    Next i

    wsRaw.Range("A2").Resize(ROW_COUNT, 14).Value = dataArr
    wsRaw.Range("B2:B" & (ROW_COUNT + 1)).NumberFormat = "yyyy-mm-dd"
    wsRaw.Range("I2:J" & (ROW_COUNT + 1)).NumberFormat = "0%"
    wsRaw.Range("K2:N" & (ROW_COUNT + 1)).NumberFormat = "#,##0.00"
    wsMeta.Range("A4").Value = "VBAGrandTotalNet"
    wsMeta.Range("B4").Value = Round(grandTotalVBA, 2)
    LogStep "bulk_25k_variant_array", "PASS", Format((Timer - t0) * 1000, "0") & "ms|rows=" & ROW_COUNT & ",cols=14,vbaNet=" & Format(grandTotalVBA, "0.00")
    GoTo AfterBulk
ErrBulk:
    failCount = failCount + 1
    LogStep "bulk_25k_variant_array", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterBulk
AfterBulk:

    ' Step 4a: Scripting.Dictionary parity check
    On Error GoTo ErrDict
    t0 = Timer
    Dim dKeys As Variant, dItems As Variant, dictSum As Double
    dKeys = dictAgg.Keys
    dItems = dictAgg.Items
    dictSum = 0
    For i = LBound(dKeys) To UBound(dKeys)
        dictSum = dictSum + CDbl(dItems(i))
    Next i
    If dictAgg.Count <> 80 Or Abs(dictSum - grandTotalVBA) > 0.01 Then
        Err.Raise vbObjectError + 202, "Dictionary", "keys=" & dictAgg.Count & " sum=" & dictSum & " exp=" & grandTotalVBA
    End If
    LogStep "com_dictionary_agg", "PASS", Format((Timer - t0) * 1000, "0") & "ms|buckets=" & dictAgg.Count & ",sum=" & Format(dictSum, "0.00")
    GoTo AfterDict
ErrDict:
    failCount = failCount + 1
    LogStep "com_dictionary_agg", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Resume AfterDict
AfterDict:

    ' Step 4b: VBScript.RegExp SubMatches (5,000 SKUs)
    On Error GoTo ErrRegex
    t0 = Timer
    Dim re As Object, mc As Object, matchedCnt As Long, subOk As Long
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "^(SKU)-([\u4e00-\u9fa5]+)-(\d{5})$"
    matchedCnt = 0: subOk = 0
    For i = 1 To 5000
        Set mc = re.Execute(CStr(dataArr(i, 6)))
        If mc.Count = 1 Then
            matchedCnt = matchedCnt + 1
            If mc(0).SubMatches.Count = 3 And mc(0).SubMatches(1) = CStr(dataArr(i, 3)) Then
                subOk = subOk + 1
            End If
        End If
    Next i
    If matchedCnt <> 5000 Or subOk <> 5000 Then
        Err.Raise vbObjectError + 203, "RegExp", "matched=" & matchedCnt & " subOk=" & subOk
    End If
    LogStep "com_vbscript_regexp", "PASS", Format((Timer - t0) * 1000, "0") & "ms|matched=" & matchedCnt & ",subOk=" & subOk
    GoTo AfterRegex
ErrRegex:
    failCount = failCount + 1
    LogStep "com_vbscript_regexp", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterRegex
AfterRegex:

    ' Step 4c: MSXML2.DOMDocument.6.0 XPath save/reload
    On Error GoTo ErrXml
    t0 = Timer
    Dim xmlDoc As Object, rootNode As Object, itemNode As Object, reloadDoc As Object, nodes As Object
    Dim xmlPath As String
    xmlPath = "Z:\work\out\财务汇总_report.xml"
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    xmlDoc.appendChild xmlDoc.createProcessingInstruction("xml", "version='1.0' encoding='UTF-8'")
    Set rootNode = xmlDoc.createElement("财务汇总")
    rootNode.setAttribute "记录数", CStr(ROW_COUNT)
    rootNode.setAttribute "净额合计", Format(grandTotalVBA, "0.00")
    xmlDoc.appendChild rootNode
    For i = LBound(dKeys) To UBound(dKeys)
        Dim parts() As String
        parts = Split(CStr(dKeys(i)), "|")
        Set itemNode = xmlDoc.createElement("明细项")
        itemNode.setAttribute "区域", parts(0)
        itemNode.setAttribute "部门", parts(1)
        itemNode.setAttribute "季度", parts(2)
        itemNode.setAttribute "笔数", CStr(dictCnt(dKeys(i)))
        itemNode.Text = Format(dictAgg(dKeys(i)), "0.00")
        rootNode.appendChild itemNode
    Next i
    xmlDoc.Save xmlPath

    Set reloadDoc = CreateObject("MSXML2.DOMDocument.6.0")
    reloadDoc.async = False
    If Not reloadDoc.Load(xmlPath) Then
        Err.Raise vbObjectError + 204, "MSXML", "Reload failed: " & reloadDoc.parseError.reason
    End If
    Set nodes = reloadDoc.selectNodes("//明细项[@区域='华东']")
    If nodes.Length <> 16 Then
        Err.Raise vbObjectError + 205, "MSXML", "XPath count=" & nodes.Length & " expected=16"
    End If
    LogStep "com_msxml6_xpath", "PASS", Format((Timer - t0) * 1000, "0") & "ms|totalNodes=" & reloadDoc.selectNodes("//明细项").Length & ",huadong=" & nodes.Length
    GoTo AfterXml
ErrXml:
    failCount = failCount + 1
    LogStep "com_msxml6_xpath", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterXml
AfterXml:

    ' Step 4d: ADODB.Stream + FSO UTF-8 CSV roundtrip
    On Error GoTo ErrAdo
    t0 = Timer
    Dim csvPath As String, stmW As Object, stmR As Object, sampleCsv As String, readCsv As String
    Dim fso As Object
    csvPath = "Z:\work\out\明细导出_utf8.csv"
    sampleCsv = "序号,区域,部门,季度,SKU编码,净额" & vbCrLf
    For i = 1 To 500
        sampleCsv = sampleCsv & dataArr(i, 1) & "," & dataArr(i, 3) & "," & dataArr(i, 4) & "," & dataArr(i, 5) & "," & dataArr(i, 6) & "," & Format(dataArr(i, 12), "0.00") & vbCrLf
    Next i
    Set stmW = CreateObject("ADODB.Stream")
    stmW.Type = 2
    stmW.Charset = "utf-8"
    stmW.Open
    stmW.WriteText sampleCsv
    stmW.SaveToFile csvPath, 2
    stmW.Close

    Set stmR = CreateObject("ADODB.Stream")
    stmR.Type = 2
    stmR.Charset = "utf-8"
    stmR.Open
    stmR.LoadFromFile csvPath
    readCsv = stmR.ReadText
    stmR.Close

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(csvPath) Or readCsv <> sampleCsv Then
        Err.Raise vbObjectError + 206, "ADODB", "CSV mismatch lenW=" & Len(sampleCsv) & " lenR=" & Len(readCsv)
    End If
    LogStep "com_adodb_fso_utf8", "PASS", Format((Timer - t0) * 1000, "0") & "ms|chars=" & Len(readCsv) & ",bytes=" & fso.GetFile(csvPath).Size
    GoTo AfterAdo
ErrAdo:
    failCount = failCount + 1
    LogStep "com_adodb_fso_utf8", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterAdo
AfterAdo:

    ' Step 5: Heavy 25k formulas + Summary formulas + CalculateFullRebuild
    On Error GoTo ErrFormulas
    t0 = Timer
    wsRaw.Range("K2:K" & (ROW_COUNT + 1)).Formula = "=IFERROR(ROUND(G2*H2,2),0)"
    wsRaw.Range("L2:L" & (ROW_COUNT + 1)).Formula = "=IFERROR(ROUND(K2*(1-I2),2),0)"
    wsRaw.Range("M2:M" & (ROW_COUNT + 1)).Formula = "=IFERROR(ROUND(L2*J2,2),0)"
    wsRaw.Range("N2:N" & (ROW_COUNT + 1)).Formula = "=IFERROR(ROUND(L2+M2,2),0)"

    wsSum.Range("A1:E1").Value = Array("区域", "净额合计(SUMIFS)", "订单数(COUNTIFS)", "平均单额(AVERAGEIFS)", "净额占比")
    For i = 0 To 4
        Dim rRow As Long
        rRow = i + 2
        wsSum.Cells(rRow, 1).Value = regions(i)
        wsSum.Cells(rRow, 2).Formula = "=SUMIFS(RawData!$L$2:$L$" & (ROW_COUNT + 1) & ",RawData!$C$2:$C$" & (ROW_COUNT + 1) & ",A" & rRow & ")"
        wsSum.Cells(rRow, 3).Formula = "=COUNTIFS(RawData!$C$2:$C$" & (ROW_COUNT + 1) & ",A" & rRow & ")"
        wsSum.Cells(rRow, 4).Formula = "=AVERAGEIFS(RawData!$L$2:$L$" & (ROW_COUNT + 1) & ",RawData!$C$2:$C$" & (ROW_COUNT + 1) & ",A" & rRow & ")"
        wsSum.Cells(rRow, 5).Formula = "=B" & rRow & "/SUM($B$2:$B$6)"
    Next i
    wsSum.Range("A7").Value = "总计"
    wsSum.Range("B7").Formula = "=SUM(B2:B6)"
    wsSum.Range("C7").Formula = "=SUM(C2:C6)"
    wsSum.Range("E7").Formula = "=SUM(E2:E6)"

    wsSum.Range("A9").Value = "SUMPRODUCT校验"
    wsSum.Range("B9").Formula = "=SUMPRODUCT(RawData!G2:G1001,RawData!H2:H1001,(1-RawData!I2:I1001))"
    wsSum.Range("A10").Value = "INDEX/MATCH最大值区域"
    wsSum.Range("B10").Formula = "=INDEX(A2:A6,MATCH(MAX(B2:B6),B2:B6,0))"
    wsSum.Range("A11").Value = "NPV(8%)"
    wsSum.Range("B11").Formula = "=NPV(0.08,B2:B6)"
    wsSum.Range("A12:F12").Value = Array(-1000, 300, 350, 400, 450, 500)
    wsSum.Range("A13").Value = "IRR"
    wsSum.Range("B13").Formula = "=IRR(A12:F12)"
    wsSum.Range("A14").Value = "季度"
    wsSum.Range("B14:E14").Value = Array("Q1", "Q2", "Q3", "Q4")
    wsSum.Range("A15").Value = "季度净额"
    For i = 0 To 3
        wsSum.Cells(15, i + 2).Formula = "=SUMIFS(RawData!$L$2:$L$" & (ROW_COUNT + 1) & ",RawData!$E$2:$E$" & (ROW_COUNT + 1) & "," & wsSum.Cells(14, i + 2).Address & ")"
    Next i
    wsSum.Columns("A:F").AutoFit

    Application.CalculateFullRebuild
    Dim calcTotal As Double, diff As Double, irrVal As Double
    calcTotal = CDbl(wsSum.Range("B7").Value)
    diff = Abs(calcTotal - grandTotalVBA)
    irrVal = CDbl(wsSum.Range("B13").Value)
    If diff > 5# Then
        Err.Raise vbObjectError + 207, "Formulas", "SUMIFS=" & calcTotal & " VBA=" & grandTotalVBA & " diff=" & diff
    End If
    LogStep "formulas_recalc_25k", "PASS", Format((Timer - t0) * 1000, "0") & "ms|total=" & Format(calcTotal, "0.00") & ",diff=" & Format(diff, "0.0000") & ",topRegion=" & CStr(wsSum.Range("B10").Value) & ",IRR=" & Format(irrVal, "0.0000")
    GoTo AfterFormulas
ErrFormulas:
    failCount = failCount + 1
    LogStep "formulas_recalc_25k", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterFormulas
AfterFormulas:

    ' Step 6: ListObject Table, Multi-Sort, AutoFilter + SpecialCells copy
    On Error GoTo ErrTable
    t0 = Timer
    Dim lo As ListObject
    Set lo = wsRaw.ListObjects.Add(xlSrcRange, wsRaw.Range("A1:N" & (ROW_COUNT + 1)), , xlYes)
    lo.Name = "SalesLedger"
    lo.TableStyle = "TableStyleMedium2"
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add key:=lo.ListColumns("区域").Range, Order:=xlAscending
        .SortFields.Add key:=lo.ListColumns("净额").Range, Order:=xlDescending
        .Header = xlYes
        .Apply
    End With
    lo.Range.AutoFilter Field:=3, Criteria1:="华东"
    lo.Range.AutoFilter Field:=5, Criteria1:="Q1"
    lo.Range.SpecialCells(xlCellTypeVisible).Copy wsFilt.Range("A1")
    lo.Range.AutoFilter Field:=3
    lo.Range.AutoFilter Field:=5
    Dim copiedRows As Long
    copiedRows = wsFilt.UsedRange.Rows.Count - 1
    If copiedRows <> 1252 Then
        Err.Raise vbObjectError + 208, "AutoFilter", "copiedRows=" & copiedRows & " expected=1252"
    End If
    LogStep "table_sort_autofilter", "PASS", Format((Timer - t0) * 1000, "0") & "ms|copiedRows=" & copiedRows
    GoTo AfterTable
ErrTable:
    failCount = failCount + 1
    LogStep "table_sort_autofilter", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterTable
AfterTable:

    ' Step 7: PivotCache & PivotTable
    On Error GoTo ErrPivot
    t0 = Timer
    Dim pc As PivotCache, pt As PivotTable
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="SalesLedger")
    Set pt = pc.CreatePivotTable(TableDestination:=wsPivot.Range("A3"), TableName:="FinancePivot")
    With pt
        .PivotFields("区域").Orientation = xlRowField
        .PivotFields("区域").Position = 1
        .PivotFields("部门").Orientation = xlRowField
        .PivotFields("部门").Position = 2
        .PivotFields("季度").Orientation = xlColumnField
        .PivotFields("季度").Position = 1
        .AddDataField .PivotFields("净额"), "净额汇总", xlSum
        .AddDataField .PivotFields("SKU编码"), "订单计数", xlCount
        .RefreshTable
    End With
    Dim pvtRows As Long, pvtCols As Long
    pvtRows = pt.TableRange2.Rows.Count
    pvtCols = pt.TableRange2.Columns.Count
    LogStep "pivottable_create_refresh", "PASS", Format((Timer - t0) * 1000, "0") & "ms|range=" & pt.TableRange2.Address & ",rows=" & pvtRows & ",cols=" & pvtCols
    GoTo AfterPivot
ErrPivot:
    failCount = failCount + 1
    LogStep "pivottable_create_refresh", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterPivot
AfterPivot:

    ' Step 8: Charts & PNG Export
    On Error GoTo ErrChart
    t0 = Timer
    Dim co1 As ChartObject, co2 As ChartObject
    Set co1 = wsChart.ChartObjects.Add(20, 20, 560, 320)
    With co1.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsSum.Range("A1:B6")
        .HasTitle = True
        .ChartTitle.Text = "各区域净额汇总 (2026)"
        .HasLegend = False
        .SeriesCollection(1).HasDataLabels = True
    End With
    Set co2 = wsChart.ChartObjects.Add(20, 360, 560, 280)
    With co2.Chart
        .ChartType = xlLineMarkers
        .SetSourceData Source:=wsSum.Range("B14:E15")
        .HasTitle = True
        .ChartTitle.Text = "季度净额趋势"
        .HasLegend = False
    End With
    co1.Chart.Export "Z:\work\out\excel_chart.png", "PNG"
    LogStep "charts_and_png_export", "PASS", Format((Timer - t0) * 1000, "0") & "ms|exported=excel_chart.png"
    GoTo AfterChart
ErrChart:
    failCount = failCount + 1
    LogStep "charts_and_png_export", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterChart
AfterChart:

    ' Step 9: Conditional Formatting & Data Validation
    On Error GoTo ErrCF
    t0 = Timer
    Dim cs As ColorScale, db As Databar
    Set cs = wsSum.Range("B2:B6").FormatConditions.AddColorScale(ColorScaleType:=3)
    Set db = wsSum.Range("D2:D6").FormatConditions.AddDatabar
    wsSum.Range("G1").Value = "区域筛选"
    wsSum.Range("G2").Validation.Delete
    wsSum.Range("G2").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="华东,华南,华北,西南,西北"
    wsSum.Range("G2").Value = "华东"
    wsSum.Range("A2:A6").FormatConditions.Add Type:=xlExpression, Formula1:="=A2=$G$2"
    wsSum.Range("A2:A6").FormatConditions(wsSum.Range("A2:A6").FormatConditions.Count).Interior.Color = RGB(255, 242, 204)
    LogStep "condfmt_and_validation", "PASS", Format((Timer - t0) * 1000, "0") & "ms|rules_ok"
    GoTo AfterCF
ErrCF:
    failCount = failCount + 1
    LogStep "condfmt_and_validation", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterCF
AfterCF:

    ' Step 10: Recalc & Export PDF (avoid Excel 2024 "Format Stale Values" strikethrough)
    On Error GoTo ErrPdf
    t0 = Timer
    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFullRebuild
    wsSum.Activate
    wsSum.ExportAsFixedFormat Type:=xlTypePDF, Filename:="Z:\work\out\heavy_finance.pdf", Quality:=xlQualityStandard, IncludeDocProperties:=True, OpenAfterPublish:=False
    LogStep "export_pdf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|heavy_finance.pdf"
    GoTo AfterPdf
ErrPdf:
    failCount = failCount + 1
    LogStep "export_pdf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterPdf
AfterPdf:

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    RunHeavyExcelSuite = "done|fails=" & failCount
End Function

Public Function RunOopWithEventsTest() As String
    Dim t0 As Double, i As Long, amt As Double, expectedSum As Double
    Dim entry As clsLedgerEntry
    Dim listener As clsAuditListener
    On Error GoTo ErrOOP
    t0 = Timer
    Set entry = New clsLedgerEntry
    Set listener = New clsAuditListener
    listener.Attach entry
    expectedSum = 0
    For i = 1 To 1000
        amt = (i Mod 10) * 100 + 50
        entry.RecordAmount "SKU-EV-" & Format(i, "0000"), amt, 100, i
        If amt >= 100 Then expectedSum = expectedSum + amt
    Next i
    listener.Detach
    If listener.EventCount <> 900 Or Abs(listener.TotalAmount - expectedSum) > 0.001 Then
        Err.Raise vbObjectError + 201, "OOP", "count=" & listener.EventCount & " sum=" & listener.TotalAmount & " exp=" & expectedSum
    End If
    LogStep "vba_oop_withevents", "PASS", Format((Timer - t0) * 1000, "0") & "ms|events=" & listener.EventCount & ",total=" & Format(listener.TotalAmount, "0.00") & ",last=" & listener.LastSku
    RunOopWithEventsTest = "OK"
    Exit Function
ErrOOP:
    LogStep "vba_oop_withevents", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    RunOopWithEventsTest = "FAIL"
    Err.Clear
End Function
''',
    )

    paths["excel_thisworkbook_code"] = _write_gbk(
        gen_dir / "excel_thisworkbook.txt",
        r'''Option Explicit

Private Sub Workbook_Open()
    Dim fn As Integer
    On Error Resume Next
    With ThisWorkbook.Worksheets("Meta")
        .Range("B2").Value = CLng(.Range("B2").Value) + 1
    End With
    fn = FreeFile
    Open "Z:\work\results\excel_reopen_event.txt" For Append As #fn
    Print #fn, "WORKBOOK_OPEN|" & Now() & "|reopen_count=" & ThisWorkbook.Worksheets("Meta").Range("B2").Value
    Close #fn
    Err.Clear
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Sh.Name <> "Meta" Then
        Application.EnableEvents = False
        ThisWorkbook.Worksheets("Meta").Range("B3").Value = CLng(ThisWorkbook.Worksheets("Meta").Range("B3").Value) + 1
        Application.EnableEvents = True
    End If
    Err.Clear
End Sub
''',
    )

    paths["excel_heavy_vbs"] = _write_utf16(
        gen_dir / "excel_heavy.vbs",
        r'''Option Explicit

Dim xl, wb, fso, res, logPath, vbc
logPath = "Z:\work\results\excel_heavy.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

Function ReadGbkFile(p)
    Dim stm
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "gb2312"
    stm.Open
    stm.LoadFromFile p
    ReadGbkFile = stm.ReadText
    stm.Close
End Function

On Error Resume Next
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_excel", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
xl.Visible = False
xl.DisplayAlerts = False
xl.EnableEvents = False
Set wb = xl.Workbooks.Add

wb.VBProject.VBComponents.Import "Z:\work\generated\clsLedgerEntry.cls"
wb.VBProject.VBComponents.Import "Z:\work\generated\clsAuditListener.cls"
wb.VBProject.VBComponents.Import "Z:\work\generated\modWin64Api.bas"
wb.VBProject.VBComponents.Import "Z:\work\generated\modHeavyExcel.bas"
If Err.Number <> 0 Then
    LogStep "driver_import_vba", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_import_vba", "PASS", "components=" & wb.VBProject.VBComponents.Count
End If

Err.Clear
res = xl.Run("RunHeavyExcelSuite")
If Err.Number <> 0 Then
    LogStep "driver_run_suite", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
Else
    LogStep "driver_run_suite", "PASS", CStr(res)
End If

Err.Clear
Set vbc = wb.VBProject.VBComponents("ThisWorkbook")
If vbc.CodeModule.CountOfLines > 0 Then
    vbc.CodeModule.DeleteLines 1, vbc.CodeModule.CountOfLines
End If
vbc.CodeModule.AddFromFile "Z:\work\generated\excel_thisworkbook.txt"
If Err.Number <> 0 Then
    LogStep "driver_inject_events", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_inject_events", "PASS", "ThisWorkbook_injected"
End If

Err.Clear
wb.SaveAs "Z:\work\out\heavy_finance.xlsm", 52
If Err.Number <> 0 Then
    LogStep "driver_save_xlsm", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_save_xlsm", "PASS", "heavy_finance.xlsm"
End If

Err.Clear
res = xl.Run("RunOopWithEventsTest")
If Err.Number <> 0 Then
    LogStep "driver_run_oop", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
Else
    LogStep "driver_run_oop", "PASS", CStr(res)
End If

wb.Close False
xl.Quit
Set wb = Nothing
Set xl = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 2: Word Heavy module + VBS driver
    # ------------------------------------------------------------------
    paths["modHeavyWord"] = _write_gbk(
        gen_dir / "modHeavyWord.bas",
        r'''Attribute VB_Name = "modHeavyWord"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\word_heavy.steps.log"

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer, clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Function RunHeavyWordSuite() As String
    Dim doc As Document, rng As Range, tbl As Table, sec As Section
    Dim t0 As Double, failCount As Long, i As Long, r As Long, c As Long
    Dim expectedSum As Double, cellVal As String
    Set doc = ActiveDocument

    ' Step 1: Cover page + Multi-level headings + TOC
    On Error GoTo ErrToc
    t0 = Timer
    Set rng = doc.Content
    rng.Collapse 0
    rng.Text = "Office 2024 重度宏兼容性压力测试报告" & vbCr & "Heavy Macro Compatibility Report" & vbCr
    rng.Paragraphs(1).Style = wdStyleTitle
    rng.Paragraphs(2).Style = wdStyleSubtitle
    rng.Collapse 0
    rng.InsertBreak 7 ' wdPageBreak

    rng.Collapse 0
    rng.Text = "目录" & vbCr
    rng.Paragraphs(1).Style = wdStyleHeading1
    rng.Collapse 0
    Dim tocRange As Range
    Set tocRange = doc.Range(rng.Start, rng.Start)
    doc.TablesOfContents.Add Range:=tocRange, UseHeadingStyles:=True, UpperHeadingLevel:=1, LowerHeadingLevel:=3
    Set rng = doc.Content
    rng.Collapse 0
    rng.InsertBreak 7

    Dim ch As Long
    For ch = 1 To 5
        Set rng = doc.Content: rng.Collapse 0
        rng.Text = "第" & ch & "章 自动化模块验证 " & String(4, "★") & vbCr
        rng.Paragraphs(1).Style = wdStyleHeading1
        Set rng = doc.Content: rng.Collapse 0
        rng.Text = ch & ".1 功能与性能基准说明" & vbCr
        rng.Paragraphs(1).Style = wdStyleHeading2
        Set rng = doc.Content: rng.Collapse 0
        rng.Text = "本章节用于验证 Word 2024 在 Wine 环境下处理多章节、中文排版、域更新、REV-2026-00" & ch & " 标记批量替换及 PDF 导出的稳定性。" & vbCr & vbCr
        rng.Paragraphs(1).Style = wdStyleNormal
    Next ch
    doc.TablesOfContents(1).Update
    LogStep "headings_and_toc", "PASS", Format((Timer - t0) * 1000, "0") & "ms|tocs=" & doc.TablesOfContents.Count
    GoTo AfterToc
ErrToc:
    failCount = failCount + 1
    LogStep "headings_and_toc", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterToc
AfterToc:

    ' Step 2: Landscape section + Headers/Footers with PAGE, NUMPAGES, DATE fields
    On Error GoTo ErrSec
    t0 = Timer
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertBreak 2 ' wdSectionBreakNextPage
    Set sec = doc.Sections(doc.Sections.Count)
    sec.PageSetup.Orientation = 1 ' wdOrientLandscape
    sec.Headers(1).LinkToPrevious = False
    sec.Footers(1).LinkToPrevious = False
    sec.Headers(1).Range.Text = "重度宏报告 - 横向数据附录 | "
    Set rng = sec.Headers(1).Range: rng.Collapse 0
    doc.Fields.Add Range:=rng, Type:=31 ' wdFieldDate
    sec.Footers(1).Range.Text = "第 "
    Set rng = sec.Footers(1).Range: rng.Collapse 0
    doc.Fields.Add Range:=rng, Type:=33 ' wdFieldPage
    Set rng = sec.Footers(1).Range: rng.Collapse 0
    rng.Text = " 页 / 共 "
    rng.Collapse 0
    doc.Fields.Add Range:=rng, Type:=26 ' wdFieldNumPages
    Set rng = sec.Footers(1).Range: rng.Collapse 0
    rng.Text = " 页"
    LogStep "sections_headers_fields", "PASS", Format((Timer - t0) * 1000, "0") & "ms|sections=" & doc.Sections.Count
    GoTo AfterSec
ErrSec:
    failCount = failCount + 1
    LogStep "sections_headers_fields", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterSec
AfterSec:

    ' Step 3: 120x7 styled table with repeating header, merged summary row, =SUM(ABOVE)
    On Error GoTo ErrTbl
    t0 = Timer
    Set rng = doc.Content: rng.Collapse 0
    rng.Text = "120行财务与测试明细表" & vbCr
    rng.Paragraphs(1).Style = wdStyleHeading2
    Set rng = doc.Content: rng.Collapse 0
    Set tbl = doc.Tables.Add(Range:=rng, NumRows:=122, NumColumns:=7)
    tbl.Borders.Enable = True
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(1).Shading.BackgroundPatternColor = RGB(31, 78, 121)
    Dim headers As Variant
    headers = Array("编号", "区域", "模块", "状态", "耗时(ms)", "重试", "金额")
    For c = 1 To 7
        tbl.Cell(1, c).Range.Text = headers(c - 1)
        tbl.Cell(1, c).Range.Font.Color = RGB(255, 255, 255)
        tbl.Cell(1, c).Range.Font.Bold = True
    Next c
    expectedSum = 0
    For r = 2 To 121
        Dim amt As Double
        amt = Round((r - 1) * 12.5, 2)
        expectedSum = expectedSum + amt
        tbl.Cell(r, 1).Range.Text = CStr(r - 1)
        tbl.Cell(r, 2).Range.Text = Choose(((r - 2) Mod 4) + 1, "华东", "华南", "华北", "西南")
        tbl.Cell(r, 3).Range.Text = "MOD-" & Format(r - 1, "000")
        tbl.Cell(r, 4).Range.Text = "OK"
        tbl.Cell(r, 5).Range.Text = CStr(((r * 17) Mod 900) + 10)
        tbl.Cell(r, 6).Range.Text = "0"
        tbl.Cell(r, 7).Range.Text = Format(amt, "0.00")
        If (r Mod 2) = 0 Then
            tbl.Rows(r).Shading.BackgroundPatternColor = RGB(242, 245, 250)
        End If
    Next r
    tbl.Cell(122, 1).Merge MergeTo:=tbl.Cell(122, 6)
    tbl.Cell(122, 1).Range.Text = "合计 (SUM ABOVE)"
    tbl.Cell(122, 1).Range.Font.Bold = True
    tbl.Cell(122, 2).Formula Formula:="=SUM(G2:G121)", NumFormat:="0.00"
    doc.Fields.Update
    cellVal = Replace(Replace(tbl.Cell(122, 2).Range.Text, Chr(13), ""), Chr(7), "")
    LogStep "table_120x7_sum_formula", "PASS", Format((Timer - t0) * 1000, "0") & "ms|rows=" & tbl.Rows.Count & ",sum=" & cellVal & ",exp=" & Format(expectedSum, "0.00")
    GoTo AfterTbl
ErrTbl:
    failCount = failCount + 1
    LogStep "table_120x7_sum_formula", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterTbl
AfterTbl:

    ' Step 4: Back to Portrait + Inline Picture + Floating Shapes
    On Error GoTo ErrShapes
    t0 = Timer
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertBreak 2
    doc.Sections(doc.Sections.Count).PageSetup.Orientation = 0
    Set rng = doc.Content: rng.Collapse 0
    rng.Text = "图表与浮动图形验证" & vbCr
    rng.Paragraphs(1).Style = wdStyleHeading1
    Set rng = doc.Content: rng.Collapse 0
    Dim imgPath As String
    imgPath = "Z:\work\out\excel_chart.png"
    If Dir(imgPath) = "" Then imgPath = "Z:\work\generated\fallback_chart.png"
    doc.InlineShapes.AddPicture FileName:=imgPath, LinkToFile:=False, SaveWithDocument:=True, Range:=rng

    Dim tb As Shape, sh As Shape
    Set tb = doc.Shapes.AddTextbox(1, 360, 120, 180, 60)
    tb.TextFrame.TextRange.Text = "浮动文本框: 中文与English混排"
    tb.Fill.ForeColor.RGB = RGB(255, 242, 204)
    Set sh = doc.Shapes.AddShape(5, 360, 200, 160, 50)
    sh.TextFrame.TextRange.Text = "圆角矩形图形"
    LogStep "image_and_shapes", "PASS", Format((Timer - t0) * 1000, "0") & "ms|inline=" & doc.InlineShapes.Count & ",shapes=" & doc.Shapes.Count
    GoTo AfterShapes
ErrShapes:
    failCount = failCount + 1
    LogStep "image_and_shapes", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterShapes
AfterShapes:

    ' Step 5a: ContentControls
    On Error GoTo ErrCC1
    t0 = Timer
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertParagraphAfter
    rng.Collapse 0
    Dim cc1 As ContentControl, cc2 As ContentControl, cc3 As ContentControl
    Set cc1 = doc.ContentControls.Add(0, rng) ' RichText
    cc1.Title = "负责人"
    cc1.Range.Text = "测试工程师"
    LogStep "cc_richtext", "PASS", "ok"
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertParagraphAfter: rng.Collapse 0
    Set cc2 = doc.ContentControls.Add(6, rng) ' Date
    cc2.Title = "评审日期"
    cc2.Range.Text = "2026-12-24"
    LogStep "cc_date", "PASS", "ok"
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertParagraphAfter: rng.Collapse 0
    Set cc3 = doc.ContentControls.Add(4, rng) ' DropDownList
    cc3.Title = "优先级"
    cc3.DropdownListEntries.Add "P0-严重", "P0"
    cc3.DropdownListEntries.Add "P1-高", "P1"
    cc3.DropdownListEntries.Add "P2-普通", "P2"
    cc3.DropdownListEntries(1).Select
    LogStep "cc_dropdown", "PASS", "cc=" & doc.ContentControls.Count
    GoTo AfterCC1
ErrCC1:
    failCount = failCount + 1
    LogStep "content_controls", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterCC1
AfterCC1:

    ' Step 5b: Bookmarks, Footnotes, Comments
    On Error GoTo ErrCC2
    Set rng = doc.Content: rng.Collapse 0
    rng.InsertParagraphAfter: rng.Collapse 0
    rng.InsertAfter "结论与脚注验证段落。"
    Set rng = doc.Content: rng.Collapse 0
    doc.Bookmarks.Add Name:="BM_Conclusion", Range:=rng
    LogStep "bookmarks", "PASS", "bm=" & doc.Bookmarks.Count
    doc.Footnotes.Add Range:=rng, Text:="这是自动生成的中文脚注内容，用于验证 footnotes.xml 持久化。"
    LogStep "footnotes", "PASS", "fn=" & doc.Footnotes.Count
    doc.Comments.Add Range:=rng, Text:="批注测试：请核对跨平台渲染的页眉页脚与表格跨页标题。"
    LogStep "comments", "PASS", "cm=" & doc.Comments.Count
    GoTo AfterCC2
ErrCC2:
    failCount = failCount + 1
    LogStep "bookmarks_fn_cm", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterCC2
AfterCC2:

    ' Step 6: Track Changes + Wildcard Find/Replace
    On Error GoTo ErrRev
    t0 = Timer
    doc.TrackRevisions = True
    With doc.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "REV-2026-([0-9]{3})"
        .Replacement.Text = "VERIFIED-2026-\1"
        .MatchWildcards = True
        .Wrap = 1 ' wdFindContinue
        .Execute Replace:=2 ' wdReplaceAll
    End With
    Dim revCount As Long
    revCount = doc.Revisions.Count
    If revCount = 0 Then
        Err.Raise vbObjectError + 301, "TrackChanges", "Expected revisions > 0 after wildcard replace"
    End If
    Dim acceptCnt As Long
    acceptCnt = revCount \ 2
    For i = 1 To acceptCnt
        doc.Revisions(1).Accept
    Next i
    doc.TrackRevisions = False
    LogStep "track_changes_wildcard", "PASS", Format((Timer - t0) * 1000, "0") & "ms|before=" & revCount & ",accepted=" & acceptCnt & ",remaining=" & doc.Revisions.Count
    GoTo AfterRev
ErrRev:
    failCount = failCount + 1
    LogStep "track_changes_wildcard", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterRev
AfterRev:

    ' Step 7: Update all fields + Export PDF
    On Error GoTo ErrPdf
    t0 = Timer
    doc.Fields.Update
    doc.TablesOfContents(1).Update
    doc.ExportAsFixedFormat OutputFileName:="Z:\work\out\heavy_report.pdf", ExportFormat:=17, OpenAfterExport:=False
    LogStep "update_and_export_pdf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|pages=" & doc.ComputeStatistics(2)
    GoTo AfterPdf
ErrPdf:
    failCount = failCount + 1
    LogStep "update_and_export_pdf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterPdf
AfterPdf:

    RunHeavyWordSuite = "done|fails=" & failCount
End Function
''',
    )

    paths["word_thisdoc_code"] = _write_gbk(
        gen_dir / "word_thisdoc.txt",
        r'''Option Explicit

Private Sub Document_Open()
    Dim fn As Integer
    On Error Resume Next
    fn = FreeFile
    Open "Z:\work\results\word_reopen_event.txt" For Append As #fn
    Print #fn, "DOCUMENT_OPEN|" & Now() & "|pages=" & ActiveDocument.ComputeStatistics(2)
    Close #fn
    Err.Clear
End Sub
''',
    )

    paths["word_heavy_vbs"] = _write_utf16(
        gen_dir / "word_heavy.vbs",
        r'''Option Explicit

Dim wd, doc, fso, res, logPath, vbc
logPath = "Z:\work\results\word_heavy.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

Function ReadGbkFile(p)
    Dim stm
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "gb2312"
    stm.Open
    stm.LoadFromFile p
    ReadGbkFile = stm.ReadText
    stm.Close
End Function

On Error Resume Next
Set wd = CreateObject("Word.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_word", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
wd.Visible = False
wd.DisplayAlerts = 0
Set doc = wd.Documents.Add

doc.VBProject.VBComponents.Import "Z:\work\generated\modHeavyWord.bas"
If Err.Number <> 0 Then
    LogStep "driver_import_vba", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_import_vba", "PASS", "components=" & doc.VBProject.VBComponents.Count
End If

Err.Clear
res = wd.Run("RunHeavyWordSuite")
If Err.Number <> 0 Then
    LogStep "driver_run_suite", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
Else
    LogStep "driver_run_suite", "PASS", CStr(res)
End If

Err.Clear
Set vbc = doc.VBProject.VBComponents("ThisDocument")
If vbc.CodeModule.CountOfLines > 0 Then
    vbc.CodeModule.DeleteLines 1, vbc.CodeModule.CountOfLines
End If
vbc.CodeModule.AddFromFile "Z:\work\generated\word_thisdoc.txt"
If Err.Number <> 0 Then
    LogStep "driver_inject_events", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_inject_events", "PASS", "ThisDocument_injected"
End If

Err.Clear
doc.SaveAs2 "Z:\work\out\heavy_report.docm", 13
If Err.Number <> 0 Then
    LogStep "driver_save_docm", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_save_docm", "PASS", "heavy_report.docm"
End If

doc.Close 0
wd.Quit
Set doc = Nothing
Set wd = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 3: PowerPoint Heavy module + VBS driver
    # ------------------------------------------------------------------
    paths["modHeavyPpt"] = _write_gbk(
        gen_dir / "modHeavyPpt.bas",
        r'''Attribute VB_Name = "modHeavyPpt"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\ppt_heavy.steps.log"

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer, clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Function RunHeavyPptSuite() As String
    Dim pres As Presentation, sld As Slide, sh As Shape, tbl As Table
    Dim t0 As Double, failCount As Long, i As Long
    Set pres = ActivePresentation

    ' Step 1: 12 bilingual slides with bullets + speaker notes
    On Error GoTo ErrSlides
    t0 = Timer
    For i = 1 To 12
        Set sld = pres.Slides.Add(Index:=i, Layout:=12) ' ppLayoutBlank
        Set sh = sld.Shapes.AddTextbox(1, 40, 28, 860, 48)
        sh.TextFrame.TextRange.Text = "幻灯片 " & i & " / Office 2024 宏压测主题"
        sh.TextFrame.TextRange.Font.Size = 24
        sh.TextFrame.TextRange.Font.Bold = -1
        sh.TextFrame.TextRange.Font.Color.RGB = RGB(31, 78, 121)

        If i >= 4 Then
            Set sh = sld.Shapes.AddTextbox(1, 48, 100, 820, 260)
            sh.TextFrame.TextRange.Text = "要点一：中文排版与多级项目符号验证" & vbCr & _
                "要点二：跨应用 COM / OLE 图表嵌入一致性" & vbCr & _
                "要点三：切换动画与 PDF/PNG 导出完整性 (Slide " & i & ")"
            sh.TextFrame.TextRange.ParagraphFormat.Bullet.Type = 1
            sh.TextFrame.TextRange.Font.Size = 18
        End If
        sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "演讲者备注：第 " & i & " 页测试数据与 Wine 渲染对比说明。"
    Next i
    LogStep "build_12_slides_notes", "PASS", Format((Timer - t0) * 1000, "0") & "ms|slides=" & pres.Slides.Count
    GoTo AfterSlides
ErrSlides:
    failCount = failCount + 1
    LogStep "build_12_slides_notes", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterSlides
AfterSlides:

    ' Step 2: Native formatted Table on Slide 2
    On Error GoTo ErrTbl
    t0 = Timer
    Set sld = pres.Slides(2)
    Set sh = sld.Shapes.AddTable(6, 4, 50, 100, 820, 320)
    Set tbl = sh.Table
    Dim r As Long, c As Long, hdrs As Variant
    hdrs = Array("区域", "目标(万)", "实际(万)", "达成率")
    For c = 1 To 4
        tbl.Cell(1, c).Shape.TextFrame.TextRange.Text = hdrs(c - 1)
        tbl.Cell(1, c).Shape.Fill.ForeColor.RGB = RGB(31, 78, 121)
        tbl.Cell(1, c).Shape.TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
    Next c
    For r = 2 To 6
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Text = Choose(r - 1, "华东", "华南", "华北", "西南", "西北")
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Text = CStr(r * 100)
        tbl.Cell(r, 3).Shape.TextFrame.TextRange.Text = CStr(r * 96 + 15)
        tbl.Cell(r, 4).Shape.TextFrame.TextRange.Text = Format((r * 96 + 15) / (r * 100), "0.0%")
    Next r
    LogStep "native_table_slide2", "PASS", Format((Timer - t0) * 1000, "0") & "ms|rows=" & tbl.Rows.Count & ",cols=" & tbl.Columns.Count
    GoTo AfterTbl
ErrTbl:
    failCount = failCount + 1
    LogStep "native_table_slide2", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
AfterTbl:

    ' Step 3: Native Embedded Chart + ChartData.Workbook (cross-app OLE Excel inside PPT)
    On Error GoTo ErrChart
    t0 = Timer
    Set sld = pres.Slides(3)
    Set sh = sld.Shapes.AddChart2(201, 51, 60, 95, 760, 380)
    sh.Chart.HasTitle = True
    sh.Chart.ChartTitle.Text = "PPT 内嵌 OLE Excel 图表测试"
    Dim wb As Object, ws As Object
    sh.Chart.ChartData.Activate
    Set wb = sh.Chart.ChartData.Workbook
    Set ws = wb.Worksheets(1)
    ws.Range("A1:B5").Value = Array("区域", "净额")
    ws.Cells(2, 1).Value = "华东": ws.Cells(2, 2).Value = 520
    ws.Cells(3, 1).Value = "华南": ws.Cells(3, 2).Value = 410
    ws.Cells(4, 1).Value = "华北": ws.Cells(4, 2).Value = 385
    ws.Cells(5, 1).Value = "西南": ws.Cells(5, 2).Value = 290
    wb.Close SaveChanges:=True
    LogStep "embedded_ole_chart_slide3", "PASS", Format((Timer - t0) * 1000, "0") & "ms|hasChart=" & sh.HasChart
    GoTo AfterChart
ErrChart:
    failCount = failCount + 1
    LogStep "embedded_ole_chart_slide3", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterChart
AfterChart:

    ' Step 4: Diagram shapes, connector, group, gradient, rotation, transparency
    On Error GoTo ErrGrp
    t0 = Timer
    Set sld = pres.Slides(4)
    Dim box1 As Shape, box2 As Shape, conn As Shape, grp As Shape
    Set box1 = sld.Shapes.AddShape(5, 80, 360, 180, 80)
    box1.Name = "NodeA"
    box1.TextFrame.TextRange.Text = "输入阶段"
    box1.Fill.TwoColorGradient 1, 1
    box1.Fill.ForeColor.RGB = RGB(68, 114, 196)
    box1.Fill.BackColor.RGB = RGB(143, 170, 220)
    box1.Fill.Transparency = 0.15

    Set box2 = sld.Shapes.AddShape(5, 360, 360, 180, 80)
    box2.Name = "NodeB"
    box2.TextFrame.TextRange.Text = "输出阶段"
    box2.Rotation = 8
    box2.Fill.ForeColor.RGB = RGB(112, 173, 71)

    Set conn = sld.Shapes.AddConnector(1, 260, 400, 360, 400)
    conn.Name = "LinkAB"
    conn.Line.Weight = 2.5
    conn.Line.EndArrowheadStyle = 2
    Set grp = sld.Shapes.Range(Array("NodeA", "NodeB", "LinkAB")).Group
    grp.Name = "FlowDiagramGroup"
    LogStep "shapes_connector_group", "PASS", Format((Timer - t0) * 1000, "0") & "ms|groupItems=" & grp.GroupItems.Count
    GoTo AfterGrp
ErrGrp:
    failCount = failCount + 1
    LogStep "shapes_connector_group", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterGrp
AfterGrp:

    ' Step 5: External image + transitions + animations
    On Error GoTo ErrAnim
    t0 = Timer
    Dim imgPath As String
    imgPath = "Z:\work\out\excel_chart.png"
    If Dir(imgPath) = "" Then imgPath = "Z:\work\generated\fallback_chart.png"
    Set sld = pres.Slides(1)
    Set sh = sld.Shapes.AddPicture(imgPath, 0, -1, 120, 110, 620, 350)
    For i = 1 To pres.Slides.Count
        pres.Slides(i).SlideShowTransition.EntryEffect = 257
        pres.Slides(i).SlideShowTransition.Duration = 0.6
    Next i
    Dim eff As Effect
    Set eff = sld.TimeLine.MainSequence.AddEffect(Shape:=sh, effectId:=10, trigger:=1)
    eff.Timing.Duration = 0.8
    LogStep "image_transitions_anim", "PASS", Format((Timer - t0) * 1000, "0") & "ms|effects=" & sld.TimeLine.MainSequence.Count
    GoTo AfterAnim
ErrAnim:
    failCount = failCount + 1
    LogStep "image_transitions_anim", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterAnim
AfterAnim:

    ' Step 6: Export slides PNG + full PDF
    On Error GoTo ErrExp
    t0 = Timer
    pres.Slides(1).Export "Z:\work\out\ppt_slide1.png", "PNG", 1280, 720
    pres.Slides(2).Export "Z:\work\out\ppt_slide2_table.png", "PNG", 1280, 720
    pres.Slides(3).Export "Z:\work\out\ppt_slide3_chart.png", "PNG", 1280, 720
    pres.ExportAsFixedFormat Path:="Z:\work\out\heavy_deck.pdf", FixedFormatType:=2, PrintRange:=Nothing, RangeType:=1
    LogStep "export_slides_and_pdf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|png=3,pdf=heavy_deck.pdf"
    GoTo AfterExp
ErrExp:
    failCount = failCount + 1
    LogStep "export_slides_and_pdf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterExp
AfterExp:

    RunHeavyPptSuite = "done|fails=" & failCount
End Function
''',
    )

    paths["ppt_heavy_vbs"] = _write_utf16(
        gen_dir / "ppt_heavy.vbs",
        r'''Option Explicit

Dim pp, pres, fso, res, logPath
logPath = "Z:\work\results\ppt_heavy.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

On Error Resume Next
Set pp = CreateObject("PowerPoint.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_ppt", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
pp.Visible = -1
pp.DisplayAlerts = 1
Set pres = pp.Presentations.Add(-1)

pres.VBProject.VBComponents.Import "Z:\work\generated\modHeavyPpt.bas"
If Err.Number <> 0 Then
    LogStep "driver_import_vba", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_import_vba", "PASS", "components=" & pres.VBProject.VBComponents.Count
End If

Err.Clear
res = pp.Run("RunHeavyPptSuite")
If Err.Number <> 0 Then
    LogStep "driver_run_suite", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
Else
    LogStep "driver_run_suite", "PASS", CStr(res)
End If

Err.Clear
pres.SaveAs "Z:\work\out\heavy_deck.pptm", 25
If Err.Number <> 0 Then
    LogStep "driver_save_pptm", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_save_pptm", "PASS", "heavy_deck.pptm"
End If

pres.Close
pp.Quit
Set pres = Nothing
Set pp = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 4: Cross-App COM Automation (from inside Excel VBE7)
    # ------------------------------------------------------------------
    paths["modCrossApp"] = _write_gbk(
        gen_dir / "modCrossApp.bas",
        r'''Attribute VB_Name = "modCrossApp"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\cross_app_com.steps.log"

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer, clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Function RunCrossAppSuite() As String
    Dim ws As Worksheet, co As ChartObject
    Dim wd As Object, doc As Object, wdRot As Object
    Dim pp As Object, pres As Object, sld As Object
    Dim t0 As Double, failCount As Long

    Application.DisplayAlerts = False
    Set ws = ThisWorkbook.Worksheets(1)
    ws.Name = "KPI"
    ws.Range("A1:D5").Value = ws.Evaluate("{""部门"",""Q1"",""Q2"",""Q3"";""华东"",120,145,168;""华南"",98,112,130;""华北"",85,95,108;""西南"",64,72,89}")
    ws.Range("A1:D1").Font.Bold = True
    ws.Range("A1:D1").Interior.Color = RGB(31, 78, 121)
    ws.Range("A1:D1").Font.Color = RGB(255, 255, 255)
    ws.Range("A1:D5").Borders.LineStyle = xlContinuous
    Set co = ws.ChartObjects.Add(260, 10, 420, 240)
    co.Chart.ChartType = xlColumnClustered
    co.Chart.SetSourceData Source:=ws.Range("A1:D5")
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "跨应用 KPI 图表"

    ' Step 1: CreateObject Word + ROT GetObject
    On Error GoTo ErrWordCreate
    t0 = Timer
    Set wd = CreateObject("Word.Application")
    wd.Visible = True
    wd.DisplayAlerts = 0
    Set doc = wd.Documents.Add
    LogStep "inproc_create_word", "PASS", Format((Timer - t0) * 1000, "0") & "ms|ver=" & wd.Version
    GoTo AfterWordCreate
ErrWordCreate:
    failCount = failCount + 1
    LogStep "inproc_create_word", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterWordCreate
AfterWordCreate:

    On Error GoTo ErrRot
    t0 = Timer
    Set wdRot = GetObject(, "Word.Application")
    LogStep "rot_getobject_word", "PASS", Format((Timer - t0) * 1000, "0") & "ms|ver=" & wdRot.Version
    Set wdRot = Nothing
    GoTo AfterRot
ErrRot:
    failCount = failCount + 1
    LogStep "rot_getobject_word", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterRot
AfterRot:

    ' Step 2: PasteExcelTable + PasteSpecial EMF + RTF + Chart into Word
    If Not doc Is Nothing Then
        On Error GoTo ErrWdPasteTbl
        t0 = Timer
        ws.Range("A1:D5").Copy
        DoEvents
        doc.Content.InsertAfter "1. PasteExcelTable:" & vbCr
        Dim r As Object
        Set r = doc.Content: r.Collapse 0
        wd.Activate
        r.Select
        wd.Selection.PasteExcelTable False, False, False
        LogStep "word_paste_excel_table", "PASS", Format((Timer - t0) * 1000, "0") & "ms|tables=" & doc.Tables.Count
        GoTo AfterWdPasteTbl
ErrWdPasteTbl:
        failCount = failCount + 1
        LogStep "word_paste_excel_table", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterWdPasteTbl
AfterWdPasteTbl:

        On Error GoTo ErrWdPasteEmf
        t0 = Timer
        ws.Range("A1:D5").Copy
        DoEvents
        Set r = doc.Content: r.Collapse 0
        r.InsertAfter vbCr & "2. PasteSpecial EMF:" & vbCr
        r.Collapse 0
        r.PasteSpecial DataType:=9, Placement:=0 ' wdPasteEnhancedMetafile, wdInLine
        LogStep "word_paste_emf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|inlines=" & doc.InlineShapes.Count
        GoTo AfterWdPasteEmf
ErrWdPasteEmf:
        failCount = failCount + 1
        LogStep "word_paste_emf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterWdPasteEmf
AfterWdPasteEmf:

        On Error GoTo ErrWdPasteRtf
        t0 = Timer
        ws.Range("A1:D5").Copy
        DoEvents
        Set r = doc.Content: r.Collapse 0
        r.InsertAfter vbCr & "3. PasteSpecial RTF:" & vbCr
        r.Collapse 0
        r.PasteSpecial DataType:=1 ' wdPasteRTF
        LogStep "word_paste_rtf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|tables=" & doc.Tables.Count
        GoTo AfterWdPasteRtf
ErrWdPasteRtf:
        failCount = failCount + 1
        LogStep "word_paste_rtf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterWdPasteRtf
AfterWdPasteRtf:

        On Error GoTo ErrWdPasteChart
        t0 = Timer
        co.Copy
        DoEvents
        Set r = doc.Content: r.Collapse 0
        r.InsertAfter vbCr & "4. Chart Copy/Paste:" & vbCr
        r.Collapse 0
        r.Paste
        LogStep "word_paste_chart", "PASS", Format((Timer - t0) * 1000, "0") & "ms|inlines=" & doc.InlineShapes.Count
        GoTo AfterWdPasteChart
ErrWdPasteChart:
        failCount = failCount + 1
        LogStep "word_paste_chart", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterWdPasteChart
AfterWdPasteChart:

        On Error GoTo ErrWdSave
        t0 = Timer
        doc.SaveAs2 "Z:\work\out\cross_report.docx", 12
        doc.ExportAsFixedFormat "Z:\work\out\cross_report.pdf", 17
        LogStep "word_save_pdf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|cross_report.docx/pdf"
        GoTo AfterWdSave
ErrWdSave:
        failCount = failCount + 1
        LogStep "word_save_pdf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
        Resume AfterWdSave
AfterWdSave:
        On Error Resume Next
        Set r = Nothing
        doc.Close 0
        Set doc = Nothing
        wd.Quit
        Set wd = Nothing
        DoEvents
        Err.Clear
    End If

    ' Step 3: CreateObject PowerPoint + PasteSpecial EMF + OLE + Chart
    On Error GoTo ErrPptCreate
    t0 = Timer
    Set pp = CreateObject("PowerPoint.Application")
    pp.Visible = -1
    pp.DisplayAlerts = 1
    Set pres = pp.Presentations.Add(-1)
    LogStep "inproc_create_ppt", "PASS", Format((Timer - t0) * 1000, "0") & "ms|ver=" & pp.Version
    GoTo AfterPptCreate
ErrPptCreate:
    failCount = failCount + 1
    LogStep "inproc_create_ppt", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Resume AfterPptCreate
AfterPptCreate:

    If Not pres Is Nothing Then
        Set sld = pres.Slides.Add(1, 12)
        On Error GoTo ErrPptEmf
        t0 = Timer
        ws.Range("A1:D5").Copy
        DoEvents
        sld.Shapes.PasteSpecial DataType:=2 ' ppPasteEnhancedMetafile
        LogStep "ppt_paste_emf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|shapes=" & sld.Shapes.Count
        GoTo AfterPptEmf
ErrPptEmf:
        failCount = failCount + 1
        LogStep "ppt_paste_emf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterPptEmf
AfterPptEmf:

        On Error GoTo ErrPptOle
        t0 = Timer
        ws.Range("A1:D5").Copy
        DoEvents
        sld.Shapes.PasteSpecial DataType:=10, Link:=0 ' ppPasteOLEObject
        LogStep "ppt_paste_ole", "PASS", Format((Timer - t0) * 1000, "0") & "ms|shapes=" & sld.Shapes.Count
        GoTo AfterPptOle
ErrPptOle:
        failCount = failCount + 1
        LogStep "ppt_paste_ole", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterPptOle
AfterPptOle:

        On Error GoTo ErrPptChart
        t0 = Timer
        Set sld = pres.Slides.Add(2, 12)
        co.Copy
        DoEvents
        sld.Shapes.Paste
        LogStep "ppt_paste_chart", "PASS", Format((Timer - t0) * 1000, "0") & "ms|shapes=" & sld.Shapes.Count
        GoTo AfterPptChart
ErrPptChart:
        failCount = failCount + 1
        LogStep "ppt_paste_chart", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Resume AfterPptChart
AfterPptChart:

        On Error GoTo ErrPptSave
        t0 = Timer
        pres.SaveAs "Z:\work\out\cross_deck.pptx", 24
        pres.ExportAsFixedFormat Path:="Z:\work\out\cross_deck.pdf", FixedFormatType:=2, RangeType:=1
        LogStep "ppt_save_pdf", "PASS", Format((Timer - t0) * 1000, "0") & "ms|cross_deck.pptx/pdf"
        GoTo AfterPptSave
ErrPptSave:
        failCount = failCount + 1
        LogStep "ppt_save_pdf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
        Resume AfterPptSave
AfterPptSave:
        On Error Resume Next
        Set sld = Nothing
        pres.Close
        Set pres = Nothing
        pp.Quit
        Set pp = Nothing
        DoEvents
        Err.Clear
    End If

    Application.CutCopyMode = False
    RunCrossAppSuite = "done|fails=" & failCount
End Function
''',
    )

    paths["cross_app_vbs"] = _write_utf16(
        gen_dir / "cross_app_com.vbs",
        r'''Option Explicit

Dim xl, wb, fso, res, logPath
logPath = "Z:\work\results\cross_app_com.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

On Error Resume Next
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_excel", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
xl.Visible = True
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Add
wb.VBProject.VBComponents.Import "Z:\work\generated\modCrossApp.bas"
If Err.Number <> 0 Then
    LogStep "driver_import_vba", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_import_vba", "PASS", "modCrossApp_imported"
End If

Err.Clear
res = xl.Run("RunCrossAppSuite")
If Err.Number <> 0 Then
    LogStep "driver_run_suite", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
Else
    LogStep "driver_run_suite", "PASS", CStr(res)
End If

wb.Close False
' Let Excel finish any post-idle CLicenseProcessIdleTask (renewlicense -> Storage)
' before xl.Quit tears down Mso20Win32Client's worker pool on cloned prefixes.
WScript.Sleep 4000
xl.Quit
Set wb = Nothing
Set xl = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 5: VBE IDE & MSForms 2.0 UserForm + DataObject
    # ------------------------------------------------------------------
    paths["modUserFormTest"] = _write_gbk(
        gen_dir / "modUserFormTest.bas",
        r'''Attribute VB_Name = "modUserFormTest"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\vbe_userform_gui.steps.log"

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer, clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Sub WriteFlagFile(ByVal name As String, ByVal content As String)
    Dim fn As Integer
    On Error Resume Next
    fn = FreeFile
    Open "Z:\work\results\" & name For Output As #fn
    Print #fn, content
    Close #fn
    Err.Clear
End Sub

Public Function TestDataObjectClipboard() As String
    Dim dobj As Object, srcTxt As String, gotTxt As String
    On Error GoTo ErrDO
    srcTxt = "MSForms DataObject 中文剪切板测试-2026"
    Set dobj = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    dobj.SetText srcTxt
    dobj.PutInClipboard
    DoEvents
    dobj.GetFromClipboard
    gotTxt = dobj.GetText
    If gotTxt <> srcTxt Then
        Err.Raise vbObjectError + 501, "DataObject", "mismatch got=[" & gotTxt & "]"
    End If
    LogStep "msforms_dataobject_clipboard", "PASS", "roundtrip_ok|len=" & Len(gotTxt)
    TestDataObjectClipboard = "OK"
    Exit Function
ErrDO:
    LogStep "msforms_dataobject_clipboard", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    TestDataObjectClipboard = "FAIL"
    Err.Clear
End Function

Public Function BuildAndShowUserForm() As String
    Dim ufComp As Object, des As Object, ctrl As Object
    Dim code As String
    On Error GoTo ErrUF

    On Error Resume Next
    ThisWorkbook.VBProject.References.AddFromGuid "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", 2, 0
    Err.Clear
    On Error GoTo ErrUF

    Set ufComp = ThisWorkbook.VBProject.VBComponents.Add(3) ' vbext_ct_MSForm
    ufComp.Name = "frmStressTest"
    ufComp.Properties("Caption") = "Office 2024 MSForms 2.0 测试窗口"
    ufComp.Properties("Width") = 440
    ufComp.Properties("Height") = 320

    Set des = ufComp.Designer

    Set ctrl = des.Controls.Add("Forms.Label.1", "lblStatus")
    ctrl.Left = 16: ctrl.Top = 12: ctrl.Width = 400: ctrl.Height = 20
    ctrl.Caption = "进度: 0 / 200"

    Set ctrl = des.Controls.Add("Forms.TextBox.1", "txtInput")
    ctrl.Left = 16: ctrl.Top = 40: ctrl.Width = 220: ctrl.Height = 22
    ctrl.Text = "中文输入测试值"

    Set ctrl = des.Controls.Add("Forms.ComboBox.1", "cmbRegion")
    ctrl.Left = 250: ctrl.Top = 40: ctrl.Width = 160: ctrl.Height = 22

    Set ctrl = des.Controls.Add("Forms.ListBox.1", "lstItems")
    ctrl.Left = 16: ctrl.Top = 74: ctrl.Width = 220: ctrl.Height = 90
    ctrl.ColumnCount = 2
    ctrl.ColumnWidths = "80;120"

    Set ctrl = des.Controls.Add("Forms.CheckBox.1", "chkFlag")
    ctrl.Left = 250: ctrl.Top = 78: ctrl.Width = 150: ctrl.Height = 20
    ctrl.Caption = "启用高级选项"
    ctrl.Value = True

    Set ctrl = des.Controls.Add("Forms.OptionButton.1", "optA")
    ctrl.Left = 250: ctrl.Top = 104: ctrl.Width = 140: ctrl.Height = 20
    ctrl.Caption = "模式 A (默认)"
    ctrl.Value = True

    Set ctrl = des.Controls.Add("Forms.OptionButton.1", "optB")
    ctrl.Left = 250: ctrl.Top = 128: ctrl.Width = 140: ctrl.Height = 20
    ctrl.Caption = "模式 B"

    Set ctrl = des.Controls.Add("Forms.MultiPage.1", "mpgTabs")
    ctrl.Left = 16: ctrl.Top = 176: ctrl.Width = 396: ctrl.Height = 64
    ctrl.Pages(0).Caption = "常规配置"
    ctrl.Pages(1).Caption = "高级参数"

    Set ctrl = des.Controls.Add("Forms.CommandButton.1", "btnSubmit")
    ctrl.Left = 270: ctrl.Top = 250: ctrl.Width = 140: ctrl.Height = 28
    ctrl.Caption = "提交并关闭"
    ctrl.Default = True

    code = "Option Explicit" & vbCrLf & _
           "Private WithEvents mBtnSubmit As MSForms.CommandButton" & vbCrLf & _
           "Private Sub UserForm_Initialize()" & vbCrLf & _
           "    Me.Controls(""cmbRegion"").AddItem ""华东""" & vbCrLf & _
           "    Me.Controls(""cmbRegion"").AddItem ""华南""" & vbCrLf & _
           "    Me.Controls(""cmbRegion"").AddItem ""华北""" & vbCrLf & _
           "    Me.Controls(""cmbRegion"").ListIndex = 0" & vbCrLf & _
           "    Me.Controls(""lstItems"").AddItem ""ITEM-01"": Me.Controls(""lstItems"").List(0, 1) = ""财务凭证""" & vbCrLf & _
           "    Me.Controls(""lstItems"").AddItem ""ITEM-02"": Me.Controls(""lstItems"").List(1, 1) = ""库存台账""" & vbCrLf & _
           "    Me.Controls(""lstItems"").ListIndex = 0" & vbCrLf & _
           "    Set mBtnSubmit = Me.Controls(""btnSubmit"")" & vbCrLf & _
           "End Sub" & vbCrLf & _
           "Private Sub mBtnSubmit_Click()" & vbCrLf & _
           "    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(1)" & vbCrLf & _
           "    ws.Range(""A1"").Value = Me.Controls(""txtInput"").Text" & vbCrLf & _
           "    ws.Range(""B1"").Value = Me.Controls(""cmbRegion"").Text" & vbCrLf & _
           "    ws.Range(""C1"").Value = Me.Controls(""lstItems"").Value" & vbCrLf & _
           "    ws.Range(""D1"").Value = CStr(Me.Controls(""chkFlag"").Value)" & vbCrLf & _
           "    WriteFlagFile ""userform_clicked.txt"", Me.Controls(""txtInput"").Text & ""|"" & Me.Controls(""cmbRegion"").Text & ""|"" & Me.Controls(""lstItems"").Value & ""|"" & CStr(Me.Controls(""chkFlag"").Value)" & vbCrLf & _
           "    Unload Me" & vbCrLf & _
           "End Sub" & vbCrLf & _
           "Private Sub btnSubmit_Click()" & vbCrLf & _
           "    mBtnSubmit_Click" & vbCrLf & _
           "End Sub" & vbCrLf
    ufComp.CodeModule.AddFromString code
    LogStep "userform_create_controls", "PASS", "controls=" & des.Controls.Count
    BuildAndShowUserForm = "OK"
    Exit Function
ErrUF:
    LogStep "userform_create_controls", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    BuildAndShowUserForm = "FAIL"
    Err.Clear
End Function

Public Sub ShowUserFormModelessAndLoop()
    Dim i As Long
    On Error GoTo ErrShow
    VBA.UserForms.Add("frmStressTest").Show 0 ' vbModeless
    LogStep "userform_show_modeless", "PASS", "shown"
    WriteFlagFile "userform_visible.txt", "READY"
    For i = 1 To 200
        If VBA.UserForms.Count = 0 Then Exit For
        VBA.UserForms(0).Controls("lblStatus").Caption = "进度: " & i & " / 200"
        DoEvents
    Next i
    LogStep "userform_doevents_loop", "PASS", "iter=" & i & ",openForms=" & VBA.UserForms.Count
    Exit Sub
ErrShow:
    LogStep "userform_show_modeless", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
End Sub

Public Sub OpenVbeIde()
    On Error GoTo ErrVbe
    Application.VBE.MainWindow.Visible = True
    DoEvents
    WriteFlagFile "vbe_visible.txt", "READY"
    LogStep "vbe_ide_open", "PASS", "caption=" & Application.VBE.MainWindow.Caption
    Exit Sub
ErrVbe:
    LogStep "vbe_ide_open", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
End Sub
''',
    )

    paths["vbe_userform_vbs"] = _write_utf16(
        gen_dir / "vbe_userform_gui.vbs",
        r'''Option Explicit

Dim xl, wb, fso, logPath, r
logPath = "Z:\work\results\vbe_userform_gui.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

On Error Resume Next
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_excel", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
xl.Visible = True
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Add
wb.VBProject.VBComponents.Import "Z:\work\generated\modUserFormTest.bas"
If Err.Number <> 0 Then
    LogStep "driver_import_vba", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
End If

' Open VBE IDE BEFORE UserForm test so VBE screenshot is captured even if MSForms crashes
Err.Clear
xl.Run "OpenVbeIde"
If Err.Number <> 0 Then
    LogStep "driver_run_vbe_ide", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
End If
Dim w2
For w2 = 1 To 20
    If fso.FileExists("Z:\work\results\vbe_capture_done.txt") Then Exit For
    WScript.Sleep 500
Next

Err.Clear
r = xl.Run("TestDataObjectClipboard")
If Err.Number <> 0 Then
    LogStep "driver_run_dataobject", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
End If

Err.Clear
r = xl.Run("BuildAndShowUserForm")
If Err.Number <> 0 Then
    LogStep "driver_run_build_uf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
    Err.Clear
ElseIf r = "OK" Then
    Err.Clear
    xl.Run "ShowUserFormModelessAndLoop"
    If Err.Number <> 0 Then
        LogStep "driver_run_show_uf", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
        Err.Clear
    End If
    Dim w
    For w = 1 To 30
        If fso.FileExists("Z:\work\results\userform_clicked.txt") Then Exit For
        WScript.Sleep 500
    Next
    If fso.FileExists("Z:\work\results\userform_clicked.txt") Then
        LogStep "userform_click_verified", "PASS", "sheetA1=" & CStr(wb.Worksheets(1).Range("A1").Value) & "|B1=" & CStr(wb.Worksheets(1).Range("B1").Value)
    Else
        LogStep "userform_click_verified", "FAIL", "userform_clicked.txt not created within 15s"
    End If
End If

Err.Clear
wb.SaveAs "Z:\work\out\userform_test.xlsm", 52

wb.Close False
xl.Quit
Set wb = Nothing
Set xl = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    # ------------------------------------------------------------------
    # Suite 6B: Endurance & Leak Stress (300 iterations inside Excel)
    # ------------------------------------------------------------------
    paths["modEndurance"] = _write_gbk(
        gen_dir / "modEndurance.bas",
        r'''Attribute VB_Name = "modEndurance"
Option Explicit

Private Const LOG_PATH As String = "Z:\work\results\endurance.steps.log"

Public Sub LogStep(ByVal stepName As String, ByVal status As String, ByVal detail As String)
    Dim fn As Integer, clean As String
    clean = Replace(Replace(detail, vbCr, " "), vbLf, " ")
    On Error Resume Next
    fn = FreeFile
    Open LOG_PATH For Append As #fn
    Print #fn, "STEP|" & stepName & "|" & status & "|" & clean
    Close #fn
    Err.Clear
End Sub

Public Function RunEnduranceLoop() As String
    Dim i As Long, ws As Worksheet, sh As Shape
    Dim dict As Object, re As Object, xmlDoc As Object
    Dim tBatch As Double, tTotal As Double, errCaught As Long
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    tTotal = Timer
    tBatch = Timer
    errCaught = 0

    For i = 1 To 300
        On Error GoTo ErrIter
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "TMP_" & i
        ws.Range("A1:D10").Value = "压测数据-" & i
        Set sh = ws.Shapes.AddShape(1, 20, 20, 100, 40)
        sh.TextFrame.Characters.Text = "S-" & i
        sh.Delete

        Set dict = CreateObject("Scripting.Dictionary")
        dict.Add "K" & i, i * 3.14
        Set dict = Nothing

        Set re = CreateObject("VBScript.RegExp")
        re.Pattern = "(\d+)"
        If re.Test("ITEM-" & i) Then
            ' ok
        End If
        Set re = Nothing

        Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
        xmlDoc.loadXML "<root><n id='" & i & "'>测试</n></root>"
        Set xmlDoc = Nothing

        On Error Resume Next
        Err.Raise vbObjectError + 600, "Endurance", "Intentional " & i
        If Err.Number <> 0 Then
            errCaught = errCaught + 1
            Err.Clear
        End If
        On Error GoTo ErrIter

        ws.Delete
        If (i Mod 25) = 0 Then DoEvents
        If (i Mod 50) = 0 Then
            LogStep "endurance_iter_" & i, "PASS", Format((Timer - tBatch) * 1000, "0") & "ms|errCaught=" & errCaught
            tBatch = Timer
        End If
        GoTo NextIter
ErrIter:
        LogStep "endurance_iter_" & i, "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description & "|" & Err.Source
        Err.Clear
        Resume NextIter
NextIter:
    Next i

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    LogStep "endurance_complete", "PASS", Format((Timer - tTotal) * 1000, "0") & "ms|iters=300,errCaught=" & errCaught
    RunEnduranceLoop = "OK|iters=300|errCaught=" & errCaught
End Function
''',
    )

    paths["endurance_vbs"] = _write_utf16(
        gen_dir / "endurance.vbs",
        r'''Option Explicit

Dim xl, wb, fso, res, logPath
logPath = "Z:\work\results\endurance.steps.log"
Set fso = CreateObject("Scripting.FileSystemObject")

Sub LogStep(name, status, detail)
    Dim f, clean
    clean = Replace(Replace(CStr(detail), vbCr, " "), vbLf, " ")
    On Error Resume Next
    Set f = fso.OpenTextFile(logPath, 8, True, False)
    If Err.Number = 0 Then
        f.WriteLine "STEP|" & name & "|" & status & "|" & clean
        f.Close
    End If
    WScript.StdOut.WriteLine "STEP|" & name & "|" & status & "|" & clean
    Err.Clear
End Sub

On Error Resume Next
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    LogStep "driver_create_excel", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    WScript.Quit 1
End If
xl.Visible = False
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Add
wb.VBProject.VBComponents.Import "Z:\work\generated\modEndurance.bas"
res = xl.Run("RunEnduranceLoop")
If Err.Number <> 0 Then
    LogStep "driver_run_endurance", "FAIL", "0x" & Hex(Err.Number) & "|" & Err.Description
    Err.Clear
Else
    LogStep "driver_run_endurance", "PASS", CStr(res)
End If
wb.Close False
xl.Quit
Set wb = Nothing
Set xl = Nothing
LogStep "driver_done", "PASS", "completed"
''',
    )

    return paths
