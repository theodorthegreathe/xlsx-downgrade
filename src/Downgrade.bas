Attribute VB_Name = "Downgrade"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Entry point: open the workbook to convert, then Alt+F8 -> DowngradeActiveWorkbook.
'
' Convert:  the workbook is saved as a copy "<name> (Excel 2016).xlsx", formulas
'           are rewritten in the copy, and a "Downgrade report" sheet is added to it.
'           The original file is never modified.
' Dry run:  nothing is changed; the report opens in a new workbook.
'
Option Explicit

Public Const XD_VERSION As String = "0.5.0"
Private Const APP_TITLE As String = "xlsx-downgrade " & XD_VERSION
Private Const COPY_SUFFIX As String = " (Excel 2016)"
Private Const REPORT_SHEET As String = "Downgrade report"

' Locale-dependent cell number formats (as VBA's NumberFormat shows them) and
' their fixed replacements
Private Const SYSTEM_DATE_FORMATS As String = "m/d/yyyy|m/d/yyyy h:mm|[$-F800]dddd, mmmm dd, yyyy"
Private Const FIXED_DATE_FORMATS As String = "yyyy-mm-dd|yyyy-mm-dd hh:mm|yyyy-mm-dd"

Private m_portableRun As Boolean   ' also make the workbook independent of regional settings

Private Type RunStats
    Converted As Long
    Deferred As Long
    Failed As Long
    Scanned As Long
End Type

Public Sub DowngradeActiveWorkbook()
    Dim src As Workbook, answer As VbMsgBoxResult, summary As String

    Set src = ActiveWorkbook
    If src Is Nothing Then
        MsgBox "Open the workbook you want to convert first.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    answer = MsgBox("Workbook: " & src.Name & vbCrLf & vbCrLf & _
        "Yes" & vbTab & "= convert. A copy named """ & CopyName(src.Name, 0) & """ is created " & _
        "and converted; the original file is not changed." & vbCrLf & vbCrLf & _
        "No" & vbTab & "= dry run. Only a report is produced; nothing is changed." & vbCrLf & vbCrLf & _
        "Cancel" & vbTab & "= do nothing.", vbYesNoCancel + vbQuestion, APP_TITLE)
    If answer = vbCancel Then Exit Sub

    Select Case MsgBox("Also make the workbook independent of the computer's regional settings?" & vbCrLf & vbCrLf & _
        "- date formats in TEXT() formulas, e.g. TEXT(A1,""YYYY-MM-DD""), are rebuilt from " & _
        "YEAR/MONTH/DAY, so they work in any language" & vbCrLf & _
        "- SUBSTITUTE(FIXED(x,2,TRUE),""."",...) gets the decimal separator of each computer" & vbCrLf & _
        "- cells shown in the system date format (which differs per computer) get the fixed " & _
        "format yyyy-mm-dd" & vbCrLf & vbCrLf & _
        "Recommended for files shared between countries.", vbYesNoCancel + vbQuestion, APP_TITLE)
    Case vbCancel: Exit Sub
    Case vbYes: m_portableRun = True
    Case Else: m_portableRun = False
    End Select

    summary = RunDowngrade(src, (answer = vbNo), True)
    If summary <> "" Then MsgBox summary, vbInformation, APP_TITLE
End Sub

' Non-interactive variant for automation and tests. Converts (or dry-runs) the
' file at path, closes everything it opened and returns a one-line summary.
Public Function DowngradeFile(ByVal path As String, Optional ByVal dryRun As Boolean = False, _
                              Optional ByVal portable As Boolean = False) As String
    Dim src As Workbook
    m_portableRun = portable
    Set src = OpenWithoutEvents(path, True)
    If src Is Nothing Then
        DowngradeFile = "Could not open " & path
        Exit Function
    End If
    DowngradeFile = RunDowngrade(src, dryRun, False)
    src.Close SaveChanges:=False
End Function

' Opens a workbook without running its Workbook_Open macro (relevant for .xlsm files).
' Returns Nothing if it cannot be opened.
Private Function OpenWithoutEvents(ByVal path As String, Optional ByVal readOnly As Boolean = False) As Workbook
    Dim oldEvents As Boolean
    oldEvents = Application.EnableEvents
    Application.EnableEvents = False
    On Error Resume Next
    Set OpenWithoutEvents = Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=readOnly)
    On Error GoTo 0
    Application.EnableEvents = oldEvents
End Function

' ---------------------------------------------------------------------------

Private Function RunDowngrade(ByVal src As Workbook, ByVal dryRun As Boolean, _
                              ByVal interactive As Boolean) As String
    Dim target As Workbook, rows As New Collection, stats As RunStats
    Dim copyPath As String, errMsg As String, reportBook As Workbook
    Dim oldScreen As Boolean, oldEvents As Boolean, oldCalc As Long, oldAutoFill As Boolean

    If dryRun Then
        Set target = src
    Else
        If src.Path = "" Then
            RunDowngrade = "Please save the workbook first, then run the conversion again."
            Exit Function
        End If
        copyPath = NewCopyPath(src)
        src.SaveCopyAs copyPath
        Set target = OpenWithoutEvents(copyPath)
        If target Is Nothing Then
            RunDowngrade = "The copy was saved as " & copyPath & ", but could not be opened for conversion."
            Exit Function
        End If
    End If

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldCalc = Application.Calculation
    oldAutoFill = Application.AutoCorrect.AutoFillFormulasInLists

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutoCorrect.AutoFillFormulasInLists = False   ' no auto-fill in table columns

    ProcessWorkbook target, Not dryRun, rows, stats
    If m_portableRun Then FixDateFormats target, Not dryRun, rows

AfterWork:
    On Error GoTo 0
    Application.AutoCorrect.AutoFillFormulasInLists = oldAutoFill
    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen

    If errMsg <> "" Then
        RunDowngrade = "Stopped because of an error: " & errMsg & _
                       IIf(dryRun, "", vbCrLf & "The copy " & copyPath & " was left open and not saved.")
        Exit Function
    End If

    If dryRun Then
        Set reportBook = Workbooks.Add(xlWBATWorksheet)
        WriteReport reportBook.Worksheets(1), rows, stats, src, Nothing
        If Not interactive Then reportBook.Close SaveChanges:=False
        RunDowngrade = "Dry run of " & src.Name & ": " & stats.Converted & " formula(s) can be converted, " & _
                       stats.Deferred & " cannot (see the report). Nothing was changed."
    Else
        Application.Calculate
        WriteReport AddReportSheet(target), rows, stats, src, target
        target.Save
        If Not interactive Then target.Close SaveChanges:=False
        RunDowngrade = "Converted " & stats.Converted & " formula(s); " & stats.Deferred & _
                       " could not be converted; " & stats.Failed & " rejected by Excel." & vbCrLf & _
                       "Saved as: " & copyPath & vbCrLf & _
                       "Details are on the """ & REPORT_SHEET & """ sheet. The original file was not changed."
    End If
    Exit Function

Failed:
    errMsg = Err.Description
    Resume AfterWork
End Function

Private Sub ProcessWorkbook(ByVal wb As Workbook, ByVal doWrite As Boolean, _
                            ByVal rows As Collection, ByRef stats As RunStats)
    Dim ws As Worksheet, fcells As Range, c As Range
    For Each ws In wb.Worksheets
        Set fcells = FormulaCells(ws)
        If Not fcells Is Nothing Then
            For Each c In fcells.Cells
                ProcessCell ws, c, doWrite, rows, stats
            Next
        End If
    Next
End Sub

Private Function FormulaCells(ByVal ws As Worksheet) As Range
    On Error Resume Next
    Set FormulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
End Function

Private Sub ProcessCell(ByVal ws As Worksheet, ByVal c As Range, ByVal doWrite As Boolean, _
                        ByVal rows As Collection, ByRef stats As RunStats)
    Dim f As String, nf As String, note As String, st As Long
    Dim isArr As Boolean, area As Range, addr As String

    isArr = c.HasArray
    If isArr Then
        Set area = c.CurrentArray
        If area.Cells(1, 1).Address <> c.Address Then Exit Sub   ' handle each array once
        f = c.FormulaArray
        addr = area.Address(False, False)
    Else
        f = c.Formula
        addr = c.Address(False, False)
    End If
    stats.Scanned = stats.Scanned + 1
    If Not FormulaMightNeedWork(f, m_portableRun) Then Exit Sub

    st = DowngradeFormula(f, nf, note, isArr, m_portableRun)
    If st = DG_UNCHANGED Then Exit Sub
    Dim first As String, ph() As String, rep() As String, problem As String
    If st = DG_CONVERTED And isArr Then
        If PlanArrayEntry(nf, first, ph, rep) < 0 Then
            st = DG_DEFERRED
            note = "array formula is longer than 255 characters and cannot be split for entry"
        End If
    End If

    If st = DG_CONVERTED And doWrite Then
        If isArr Then
            problem = WriteArrayFormula(area, nf)
            If problem <> "" Then
                If WriteArrayFormula(area, f) <> "" Then problem = problem & " (the original formula could not be restored)"
            End If
        Else
            On Error Resume Next
            c.Formula = nf
            If Err.Number <> 0 Then problem = Err.Description
            On Error GoTo 0
        End If
        If problem <> "" Then
            st = DG_FAILED
            note = "Excel rejected the new formula: " & problem
        End If
    End If

    Select Case st
    Case DG_CONVERTED: stats.Converted = stats.Converted + 1
    Case DG_DEFERRED: stats.Deferred = stats.Deferred + 1
    Case DG_FAILED: stats.Failed = stats.Failed + 1
    End Select
    If st = DG_DEFERRED Then nf = ""
    rows.Add Array(ws.Name, addr, StatusLabel(st, doWrite), f, nf, note)
End Sub

' Enters an array formula of any length (FormulaArray itself takes at most 255
' characters): a short first version with placeholders, then Range.Replace.
' Returns "" on success, otherwise a description of the problem.
Private Function WriteArrayFormula(ByVal area As Range, ByVal f As String) As String
    Dim first As String, ph() As String, rep() As String, n As Long, k As Long

    On Error Resume Next
    area.FormulaArray = f                    ' works when short enough
    If Err.Number = 0 Then Exit Function
    On Error GoTo 0

    n = PlanArrayEntry(f, first, ph, rep)
    If n < 0 Then
        WriteArrayFormula = "array formula cannot be split for entry"
        Exit Function
    End If
    On Error GoTo Failed
    area.FormulaArray = first
    For k = 1 To n
        area.Replace What:=ph(k), Replacement:=rep(k), LookAt:=xlPart, SearchOrder:=xlByRows, _
                     MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Next
    If InStr(1, area.Cells(1, 1).FormulaArray, "xdph_", vbTextCompare) > 0 Or Not area.Cells(1, 1).HasArray Then
        WriteArrayFormula = "long array formula could not be completed"
    End If
    Exit Function
Failed:
    WriteArrayFormula = Err.Description
End Function

' Cells shown in the system date format look different on every computer
' (13.11.2026, 11/13/2026, 2026-11-13); they get a fixed format instead.
' Only cells holding numbers (dates) are changed, not empty formatted cells.
Private Sub FixDateFormats(ByVal wb As Workbook, ByVal doWrite As Boolean, ByVal rows As Collection)
    Dim ws As Worksheet, fromF() As String, toF() As String, k As Long
    Dim cnt() As Long, firstAddr() As String, nums As Range, part As Range, c As Range, nf As String

    fromF = Split(SYSTEM_DATE_FORMATS, "|")
    toF = Split(FIXED_DATE_FORMATS, "|")
    For Each ws In wb.Worksheets
        ReDim cnt(0 To UBound(fromF))
        ReDim firstAddr(0 To UBound(fromF))
        Set nums = Nothing
        Set part = Nothing
        On Error Resume Next
        Set nums = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlNumbers)
        Set part = ws.UsedRange.SpecialCells(xlCellTypeFormulas, xlNumbers)
        On Error GoTo 0
        If nums Is Nothing Then
            Set nums = part
        ElseIf Not part Is Nothing Then
            Set nums = Union(nums, part)
        End If
        If Not nums Is Nothing Then
            For Each c In nums.Cells
                nf = c.NumberFormat
                For k = 0 To UBound(fromF)
                    If nf = fromF(k) Then
                        cnt(k) = cnt(k) + 1
                        If cnt(k) = 1 Then firstAddr(k) = c.Address(False, False)
                        If doWrite Then c.NumberFormat = toF(k)
                        Exit For
                    End If
                Next
            Next
        End If
        For k = 0 To UBound(fromF)
            If cnt(k) > 0 Then
                rows.Add Array(ws.Name, firstAddr(k) & IIf(cnt(k) > 1, " and " & (cnt(k) - 1) & " more", ""), _
                               IIf(doWrite, "Format changed", "Would change format"), _
                               "format " & fromF(k), "format " & toF(k), _
                               "system date format, shown differently on each computer")
            End If
        Next
    Next
End Sub

Private Function StatusLabel(ByVal st As Long, ByVal doWrite As Boolean) As String
    Select Case st
    Case DG_CONVERTED: StatusLabel = IIf(doWrite, "Converted", "Would convert")
    Case DG_DEFERRED: StatusLabel = "Not converted"
    Case DG_FAILED: StatusLabel = "Rejected by Excel"
    End Select
End Function

' ---------------------------------------------------------------------------
' Report

Private Function AddReportSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet, nm As String, k As Long
    nm = REPORT_SHEET
    k = 2
    Do While SheetExists(wb, nm)
        nm = REPORT_SHEET & " " & k
        k = k + 1
    Loop
    Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = nm
    Set AddReportSheet = ws
End Function

Private Sub WriteReport(ByVal ws As Worksheet, ByVal rows As Collection, ByRef stats As RunStats, _
                        ByVal src As Workbook, ByVal target As Workbook)
    Const HEADER_ROW As Long = 9
    Dim data() As Variant, i As Long, j As Long, r As Variant

    If target Is Nothing Then ws.Name = REPORT_SHEET
    ws.Range("A1").Value = "xlsx-downgrade " & XD_VERSION & " report"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Value = "Source workbook": ws.Range("B2").Value = "'" & src.FullName
    ws.Range("A3").Value = "Result"
    If target Is Nothing Then
        ws.Range("B3").Value = "Dry run - nothing was changed"
    Else
        ws.Range("B3").Value = "'" & target.FullName
    End If
    ws.Range("A4").Value = "Date": ws.Range("B4").Value = Now
    ws.Range("B4").NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range("A5").Value = "Formulas scanned": ws.Range("B5").Value = stats.Scanned
    ws.Range("A6").Value = IIf(target Is Nothing, "Can be converted", "Converted")
    ws.Range("B6").Value = stats.Converted
    ws.Range("A7").Value = "Not converted": ws.Range("B7").Value = stats.Deferred
    If stats.Failed > 0 Then ws.Range("C7").Value = stats.Failed & " rejected by Excel"
    ws.Range("A2:A7").Font.Bold = True
    ws.Range("B5:B7").HorizontalAlignment = xlLeft

    ws.Range("A" & HEADER_ROW).Resize(1, 6).Value = _
        Array("Sheet", "Cell", "Status", "Original formula", "New formula", "Notes")
    ws.Range("A" & HEADER_ROW).Resize(1, 6).Font.Bold = True

    If rows.Count = 0 Then
        ws.Range("A" & HEADER_ROW + 1).Value = "No formulas needing conversion were found."
    Else
        ReDim data(1 To rows.Count, 1 To 6)
        For i = 1 To rows.Count
            r = rows(i)
            For j = 0 To 5
                If r(j) <> "" Then data(i, j + 1) = "'" & r(j)   ' always store as text
            Next
        Next
        ws.Range("A" & HEADER_ROW + 1).Resize(rows.Count, 6).Value = data
        ws.Range("A" & HEADER_ROW).Resize(rows.Count + 1, 6).AutoFilter
    End If

    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 60
    ws.Columns("E").ColumnWidth = 60
    ws.Columns("F").ColumnWidth = 60

    ' Freezing panes needs a visible window: in a hidden Excel (automation) it
    ' saves a frozen pane without a position, and Excel then refuses to open the file.
    If Not Application.Visible Then Exit Sub
    On Error Resume Next
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = 0
        .SplitRow = HEADER_ROW
        .FreezePanes = True
    End With
    ws.Range("A1").Select
End Sub

' ---------------------------------------------------------------------------
' Files

Private Function NewCopyPath(ByVal src As Workbook) As String
    Dim folder As String, k As Long
    folder = src.Path
    If LCase$(Left$(folder, 4)) = "http" Then folder = Environ$("USERPROFILE") & "\Documents"
    Do
        NewCopyPath = folder & "\" & CopyName(src.Name, k)
        If Len(Dir$(NewCopyPath)) = 0 And Not IsWorkbookOpen(CopyName(src.Name, k)) Then Exit Do
        k = k + 1
    Loop
End Function

' "Book.xlsx" -> "Book (Excel 2016).xlsx", or "Book (Excel 2016) 2.xlsx" for k >= 1
Private Function CopyName(ByVal fileName As String, ByVal k As Long) As String
    Dim dot As Long, base As String, ext As String
    dot = InStrRev(fileName, ".")
    If dot > 0 Then
        base = Left$(fileName, dot - 1)
        ext = Mid$(fileName, dot)
    Else
        base = fileName
    End If
    If k = 0 Then
        CopyName = base & COPY_SUFFIX & ext
    Else
        CopyName = base & COPY_SUFFIX & " " & (k + 1) & ext
    End If
End Function

Private Function IsWorkbookOpen(ByVal fileName As String) As Boolean
    Dim wb As Workbook
    For Each wb In Workbooks
        If StrComp(wb.Name, fileName, vbTextCompare) = 0 Then
            IsWorkbookOpen = True
            Exit Function
        End If
    Next
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(sh.Name, nm, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next
End Function
