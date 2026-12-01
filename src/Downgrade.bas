Attribute VB_Name = "Downgrade"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Entry points: open the workbook to convert, then Alt+F8 ->
'   DowngradeActiveWorkbook  for Excel 2010, 2013 and 2016
'   DowngradeTo2007          for Excel 2007
'
' Convert:  the workbook is saved as a copy "<name> (Excel 2016).xlsx" (or
'           "(Excel 2007)"), formulas are rewritten in the copy, and a
'           "Downgrade report" sheet is added to it. The original file is never modified.
' Dry run:  nothing is changed; the report opens in a new workbook.
'
Option Explicit

Public Const XD_VERSION As String = "0.7.0"
Private Const APP_TITLE As String = "xlsx-downgrade " & XD_VERSION
Private Const REPORT_SHEET As String = "Downgrade report"

' Locale-dependent cell number formats (as VBA's NumberFormat shows them) and
' their fixed replacements
Private Const SYSTEM_DATE_FORMATS As String = "m/d/yyyy|m/d/yyyy h:mm|[$-F800]dddd, mmmm dd, yyyy"
Private Const FIXED_DATE_FORMATS As String = "yyyy-mm-dd|yyyy-mm-dd hh:mm|yyyy-mm-dd"

Private m_portableRun As Boolean   ' also make the workbook independent of regional settings
Private m_targetRun As Long        ' TARGET_2010 (Excel 2010-2016) or TARGET_2007
Private m_translator As Worksheet  ' temporary sheet that translates local formulas to English
Private Const TRANSLATOR_NAME As String = "xd_translator_tmp"
Private Const OTHER_SHEET_NOTE As String = "Excel 2007 does not allow this rule to refer to another sheet; " & _
    "it has to be rebuilt by hand, for example with a defined name"

Private Type RunStats
    Converted As Long
    Deferred As Long
    Failed As Long
    Scanned As Long
End Type

' Converts the active workbook for Excel 2010, 2013 and 2016.
Public Sub DowngradeActiveWorkbook()
    RunInteractive TARGET_2010
End Sub

' Converts the active workbook for Excel 2007: also replaces the functions that
' came with Excel 2010 and 2013.
Public Sub DowngradeTo2007()
    RunInteractive TARGET_2007
End Sub

Private Sub RunInteractive(ByVal target As Long)
    Dim src As Workbook, answer As VbMsgBoxResult, summary As String

    m_targetRun = target
    Set src = ActiveWorkbook
    If src Is Nothing Then
        MsgBox "Open the workbook you want to convert first.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    answer = MsgBox("Workbook: " & src.Name & vbCrLf & "Target: " & TargetDescription() & vbCrLf & vbCrLf & _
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
                              Optional ByVal portable As Boolean = False, _
                              Optional ByVal target As Long = TARGET_2010) As String
    Dim src As Workbook
    ' never stop with an error dialog: automation runs in a hidden Excel
    On Error GoTo Failed
    m_portableRun = portable
    m_targetRun = target
    Set src = OpenWithoutEvents(path, True)
    If src Is Nothing Then
        DowngradeFile = "Could not open " & path
        Exit Function
    End If
    DowngradeFile = RunDowngrade(src, dryRun, False)
    src.Close SaveChanges:=False
    Exit Function
Failed:
    DowngradeFile = "Error: " & Err.Description
    On Error Resume Next
    If Not src Is Nothing Then src.Close SaveChanges:=False
End Function

' Non-interactive variant for a workbook that is already open (automation and
' tests, e.g. a workbook that contains the macro itself).
Public Function DowngradeOpenWorkbook(ByVal wb As Workbook, Optional ByVal dryRun As Boolean = False, _
                                      Optional ByVal portable As Boolean = False, _
                                      Optional ByVal target As Long = TARGET_2010) As String
    On Error GoTo Failed
    m_portableRun = portable
    m_targetRun = target
    DowngradeOpenWorkbook = RunDowngrade(wb, dryRun, False)
    Exit Function
Failed:
    DowngradeOpenWorkbook = "Error: " & Err.Description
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
    Dim wasSaved As Boolean, startSheet As Object, copyNote As String

    If dryRun Then
        Set target = src
    Else
        If src.Path = "" Then
            RunDowngrade = "Please save the workbook first, then run the conversion again."
            Exit Function
        End If
        copyPath = NewCopyPath(src)
        errMsg = MakeCopy(src, copyPath, copyNote)
        If errMsg <> "" Then
            RunDowngrade = "The copy could not be saved as " & copyPath & ": " & errMsg
            Exit Function
        End If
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
    wasSaved = src.Saved

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutoCorrect.AutoFillFormulasInLists = False   ' no auto-fill in table columns

    ProcessWorkbook target, Not dryRun, rows, stats
    ProcessNames target, Not dryRun, rows, stats
    Set startSheet = target.ActiveSheet
    CreateTranslator target
    ProcessConditionalFormats target, Not dryRun, rows, stats
    ProcessValidations target, Not dryRun, rows, stats
    DeleteTranslator
    startSheet.Select True            ' one selected sheet: grouped sheets refuse most changes
    If m_portableRun Then FixDateFormats target, Not dryRun, rows

AfterWork:
    On Error Resume Next                     ' cleanup must always run completely
    DeleteTranslator
    If dryRun Then src.Saved = wasSaved      ' the temporary translator sheet touched it
    Application.AutoCorrect.AutoFillFormulasInLists = oldAutoFill
    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    On Error GoTo 0

    If errMsg <> "" Then
        If Not interactive And Not dryRun Then
            target.Close SaveChanges:=False
            RunDowngrade = "Stopped because of an error: " & errMsg & " (the copy was not saved)"
        Else
            RunDowngrade = "Stopped because of an error: " & errMsg & _
                           IIf(dryRun, "", vbCrLf & "The copy " & copyPath & " was left open and not saved.")
        End If
        Exit Function
    End If

    On Error GoTo ReportFailed
    If dryRun Then
        Set reportBook = Workbooks.Add(xlWBATWorksheet)
        WriteReport reportBook.Worksheets(1), rows, stats, src, Nothing
        If Not interactive Then reportBook.Close SaveChanges:=False
        RunDowngrade = "Dry run of " & src.Name & ": " & stats.Converted & " formula(s) can be converted, " & _
                       stats.Deferred & " cannot (see the report). Nothing was changed."
    Else
        Application.Calculate
        WriteReport AddReportSheet(target), rows, stats, src, target
        SaveWorkbook target
        If Not interactive Then target.Close SaveChanges:=False
        RunDowngrade = "Converted " & stats.Converted & " formula(s); " & stats.Deferred & _
                       " could not be converted; " & stats.Failed & " rejected by Excel." & vbCrLf & _
                       "Saved as: " & copyPath & vbCrLf & _
                       "Details are on the """ & REPORT_SHEET & """ sheet. The original file was not changed." & _
                       IIf(copyNote = "", "", vbCrLf & vbCrLf & copyNote)
    End If
    Exit Function

ReportFailed:
    RunDowngrade = "The formulas were processed, but the report could not be written: " & Err.Description & _
                   IIf(dryRun, "", vbCrLf & "The copy " & copyPath & " was not saved.")
    On Error Resume Next
    If Not interactive Then
        If Not dryRun Then target.Close SaveChanges:=False
        If Not reportBook Is Nothing Then reportBook.Close SaveChanges:=False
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
    If Not FormulaMightNeedWork(f, m_portableRun, m_targetRun) Then Exit Sub

    st = DowngradeFormula(f, nf, note, isArr, m_portableRun, m_targetRun)
    If st = DG_UNCHANGED Then Exit Sub
    Dim first As String, ph() As String, rep() As String, problem As String
    ' MAXIFS/MINIFS for Excel 2007 turn a normal cell into an array formula
    Dim makeArray As Boolean
    makeArray = (st = DG_CONVERTED And Not isArr And NeedsArrayEntry())
    If makeArray Then note = IIf(note = "", "", note & "; ") & "entered as an array formula (Ctrl+Shift+Enter), " & _
                             "because Excel 2007 has no AGGREGATE"
    If st = DG_CONVERTED And (isArr Or makeArray) Then
        If PlanArrayEntry(nf, first, ph, rep) < 0 Then
            st = DG_DEFERRED
            note = "array formula is longer than 255 characters and cannot be split for entry"
        End If
    End If

    If st = DG_CONVERTED And doWrite Then
        ' Entering a formula lets Excel copy the number format of a referenced cell
        ' into a General cell; the cells keep exactly the formats they had.
        Dim formats As Collection, cell As Range, k As Long, written As Range
        Set formats = New Collection
        If isArr Then Set written = area Else Set written = c
        For Each cell In written.Cells
            formats.Add cell.NumberFormat
        Next
        If isArr Then
            problem = WriteArrayFormula(area, nf)
            If problem <> "" Then
                If WriteArrayFormula(area, f) <> "" Then problem = problem & " (the original formula could not be restored)"
            End If
        ElseIf makeArray Then
            problem = WriteArrayFormula(c, nf)
            If problem <> "" Then
                On Error Resume Next
                c.Formula = f
                If Err.Number <> 0 Then problem = problem & " (the original formula could not be restored)"
                On Error GoTo 0
            End If
        Else
            On Error Resume Next
            c.Formula = nf
            If Err.Number <> 0 Then problem = Err.Description
            On Error GoTo 0
        End If
        k = 0
        On Error Resume Next
        For Each cell In written.Cells
            k = k + 1
            If cell.NumberFormat <> formats(k) Then cell.NumberFormat = formats(k)
        Next
        On Error GoTo 0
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

' ---------------------------------------------------------------------------
' Formulas outside cells: defined names, conditional formatting, data validation

Private Sub ProcessNames(ByVal wb As Workbook, ByVal doWrite As Boolean, _
                         ByVal rows As Collection, ByRef stats As RunStats)
    Dim nm As Name, f As String, nf As String, note As String, st As Long, problem As String

    For Each nm In wb.Names
        If Not IsSpecialName(nm.Name) Then
            f = ""
            On Error Resume Next
            f = nm.RefersTo
            On Error GoTo 0
            If Left$(f, 1) = "=" And FormulaMightNeedWork(f, m_portableRun, m_targetRun) Then
                ' a name is evaluated like an array formula wherever it is used
                st = DowngradeFormula(f, nf, note, True, m_portableRun, m_targetRun)
                If st = DG_CONVERTED And doWrite Then
                    problem = ""
                    On Error Resume Next
                    nm.RefersTo = nf
                    If Err.Number <> 0 Then problem = Err.Description
                    On Error GoTo 0
                    If problem <> "" Then
                        st = DG_FAILED
                        note = "Excel rejected the new formula: " & problem
                    End If
                End If
                RecordOther rows, stats, NameScope(nm), "name " & Mid$(nm.Name, InStrRev(nm.Name, "!") + 1), _
                            st, f, nf, note, doWrite
            End If
        End If
    Next
End Sub

Private Sub ProcessConditionalFormats(ByVal wb As Workbook, ByVal doWrite As Boolean, _
                                     ByVal rows As Collection, ByRef stats As RunStats)
    Dim ws As Worksheet, fcs As Object, fc As Object, i As Long, n As Long, t As Long, op As Long
    Dim l1 As String, l2 As String, e1 As String, e2 As String, n1 As String, n2 As String
    Dim s1 As Long, s2 As Long, note As String, st As Long, addr As String, problem As String, own As Object

    For Each ws In wb.Worksheets
        n = 0
        On Error Resume Next
        Set fcs = ws.Cells.FormatConditions
        n = fcs.Count
        On Error GoTo 0
        For i = 1 To n
            t = 0: l1 = "": l2 = "": op = 0: addr = "": note = ""
            Set fc = Nothing
            On Error Resume Next
            Set fc = fcs(i)
            t = fc.Type
            If t = xlExpression Or t = xlCellValue Then
                l1 = fc.Formula1
                l2 = fc.Formula2
                op = fc.Operator
                addr = fc.AppliesTo.Address(False, False)
            End If
            On Error GoTo 0
            If t = xlExpression Or t = xlCellValue Then
                s1 = ConvertLocal(wb, l1, e1, n1, note)
                s2 = ConvertLocal(wb, l2, e2, n2, note)
                st = CombinedStatus(s1, s2)
                If m_targetRun = TARGET_2007 And OtherSheetRule(ws, l1 & " " & l2) Then
                    If st = DG_UNCHANGED Then st = DG_DEFERRED
                    note = IIf(note = "", "", note & "; ") & OTHER_SHEET_NOTE
                End If
                If st <> DG_UNCHANGED Then
                    If st = DG_CONVERTED And doWrite Then
                        problem = ""
                        If s1 <> DG_CONVERTED Then n1 = l1
                        If s2 <> DG_CONVERTED Then n2 = l2
                        ' Modify takes local formulas, and only works reliably with
                        ' positional arguments (named ones misplace references) on
                        ' the rule taken from its own range, not from ws.Cells
                        Set own = OwnRule(fc)
                        If own Is Nothing Then
                            problem = "the rule could not be located"
                        Else
                            problem = ModifyRule(own, t, op, n1, n2, l2 <> "", addr)
                            If problem <> "" Then
                                If ModifyRule(own, t, op, l1, l2, l2 <> "", addr) <> "" Then
                                    problem = problem & " (the old rule could not be restored)"
                                End If
                            End If
                        End If
                        If problem <> "" Then
                            st = DG_FAILED
                            note = "Excel rejected the new formula: " & problem
                        End If
                    End If
                    RecordOther rows, stats, ws.Name, "conditional formatting " & ShortAddress(addr), st, _
                                JoinFormulas(e1, e2, l1, l2), JoinFormulas(NewOrOld(s1, e1, n1, l1), NewOrOld(s2, e2, n2, l2), "", ""), _
                                note, doWrite
                End If
            End If
        Next
    Next
End Sub

Private Sub ProcessValidations(ByVal wb As Workbook, ByVal doWrite As Boolean, _
                               ByVal rows As Collection, ByRef stats As RunStats)
    Dim ws As Worksheet, all As Range, area As Range, c As Range, same As Range, done As Range, isect As Range

    For Each ws In wb.Worksheets
        Set all = Nothing
        Set done = Nothing
        On Error Resume Next
        Set all = ws.Cells.SpecialCells(xlCellTypeAllValidation)
        On Error GoTo 0
        If Not all Is Nothing Then
            For Each area In all.Areas
                For Each c In area.Cells
                    Set isect = Nothing
                    If Not done Is Nothing Then Set isect = Intersect(c, done)
                    If isect Is Nothing Then
                        Set same = c
                        On Error Resume Next
                        Set same = c.SpecialCells(xlCellTypeSameValidation)
                        On Error GoTo 0
                        ProcessOneValidation wb, ws, same, doWrite, rows, stats
                        If done Is Nothing Then Set done = same Else Set done = Union(done, same)
                    End If
                    ' usually the first cell's validation covers the whole area
                    Set isect = Intersect(area, done)
                    If Not isect Is Nothing Then
                        If isect.CountLarge = area.CountLarge Then Exit For
                    End If
                Next
            Next
        End If
    Next
End Sub

Private Sub ProcessOneValidation(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal same As Range, _
                                 ByVal doWrite As Boolean, ByVal rows As Collection, ByRef stats As RunStats)
    Dim v As Validation, t As Long, op As Long, alert As Long
    Dim l1 As String, l2 As String, e1 As String, e2 As String, n1 As String, n2 As String
    Dim s1 As Long, s2 As Long, note As String, st As Long, problem As String, w1 As String, w2 As String

    ' read from the top-left cell of the range that Modify is applied to
    note = ""
    On Error Resume Next
    Set v = same.Areas(1).Cells(1, 1).Validation
    t = v.Type
    alert = v.AlertStyle
    op = v.Operator
    l1 = v.Formula1
    l2 = v.Formula2
    On Error GoTo 0

    s1 = ConvertLocal(wb, l1, e1, n1, note)
    s2 = ConvertLocal(wb, l2, e2, n2, note)
    st = CombinedStatus(s1, s2)
    If m_targetRun = TARGET_2007 And OtherSheetRule(ws, l1 & " " & l2) Then
        If st = DG_UNCHANGED Then st = DG_DEFERRED
        note = IIf(note = "", "", note & "; ") & OTHER_SHEET_NOTE
    End If
    If st = DG_UNCHANGED Then Exit Sub

    If st = DG_CONVERTED And doWrite Then
        ' Validation.Modify and Add take English formulas (reading gives local ones)
        If s1 <> DG_CONVERTED Then n1 = l1
        If s2 <> DG_CONVERTED Then n2 = l2
        w1 = EnglishOf(wb, s1, e1, l1)
        w2 = EnglishOf(wb, s2, e2, l2)
        On Error Resume Next
        If l2 <> "" Then
            same.Validation.Modify Type:=t, AlertStyle:=alert, Operator:=op, Formula1:=w1, Formula2:=w2
        Else
            same.Validation.Modify Type:=t, AlertStyle:=alert, Operator:=op, Formula1:=w1
        End If
        If Err.Number <> 0 Then                    ' list and custom rules take no operator
            Err.Clear
            same.Validation.Modify Type:=t, AlertStyle:=alert, Formula1:=w1
        End If
        On Error GoTo 0
        problem = ValidationStoredAs(same, n1, n2, l2 <> "")
        If problem <> "" Then
            problem = RecreateValidation(same, v, t, alert, op, w1, w2, n1, n2, _
                                         EnglishOf(wb, DG_UNCHANGED, OldPart(e1, ""), l1), _
                                         EnglishOf(wb, DG_UNCHANGED, OldPart(e2, ""), l2), l1, l2)
        End If
        If problem <> "" Then
            st = DG_FAILED
            note = "Excel rejected the new formula: " & problem
        End If
    End If
    RecordOther rows, stats, ws.Name, "data validation " & ShortAddress(same.Address(False, False)), st, _
                JoinFormulas(e1, e2, l1, l2), JoinFormulas(NewOrOld(s1, e1, n1, l1), NewOrOld(s2, e2, n2, l2), "", ""), _
                note, doWrite
End Sub

' Sets the formulas of a conditional formatting rule and checks that Excel
' stored exactly them. Returns "" or the problem.
Private Function ModifyRule(ByVal fc As Object, ByVal t As Long, ByVal op As Long, ByVal f1 As String, _
                            ByVal f2 As String, ByVal hasSecond As Boolean, ByVal addr As String) As String
    On Error Resume Next
    If t = xlExpression Then
        fc.Modify t, , f1
    ElseIf Not hasSecond Then
        fc.Modify t, op, f1
    Else
        fc.Modify t, op, f1, f2
    End If
    If Err.Number <> 0 Then
        ModifyRule = Err.Description
    ElseIf fc.Formula1 <> f1 Then
        ModifyRule = "the rule was stored as " & fc.Formula1
    ElseIf hasSecond And fc.Formula2 <> f2 Then
        ModifyRule = "the rule was stored as " & fc.Formula2
    ElseIf fc.AppliesTo.Address(False, False) <> addr Then
        ModifyRule = "the rule moved to " & fc.AppliesTo.Address(False, False)
    End If
End Function

' The same rule, taken from the FormatConditions of its own range (rules taken
' from ws.Cells.FormatConditions must not be modified). Rules are told apart by
' their priority, which is unique on a sheet.
Private Function OwnRule(ByVal fc As Object) As Object
    Dim fcs As Object, k As Long, p As Long
    On Error GoTo Failed
    p = fc.Priority
    Set fcs = fc.AppliesTo.FormatConditions
    For k = 1 To fcs.Count
        If fcs(k).Priority = p Then
            Set OwnRule = fcs(k)
            Exit Function
        End If
    Next
Failed:
End Function

' English form of a rule formula: the converted one, the translated original,
' or the original translated now.
Private Function EnglishOf(ByVal wb As Workbook, ByVal st As Long, ByVal eng As String, ByVal localF As String) As String
    Dim x As String
    If st = DG_CONVERTED Then
        EnglishOf = Mid$(eng, InStr(eng, vbLf) + 1)
    ElseIf eng <> "" Then
        EnglishOf = eng
    ElseIf Left$(localF, 1) <> "=" Then
        EnglishOf = localF                       ' a constant, e.g. a number
    ElseIf Translate(wb, localF, True, x) Then
        EnglishOf = x
    Else
        EnglishOf = localF
    End If
End Function

' "" if the validation of the range now has exactly these (local) formulas.
Private Function ValidationStoredAs(ByVal same As Range, ByVal f1 As String, ByVal f2 As String, _
                                    ByVal hasSecond As Boolean) As String
    Dim v As Validation, g1 As String, g2 As String
    On Error Resume Next
    Set v = same.Areas(1).Cells(1, 1).Validation
    g1 = v.Formula1
    If hasSecond Then g2 = v.Formula2
    On Error GoTo 0
    If g1 <> f1 Or (hasSecond And g2 <> f2) Then
        ValidationStoredAs = "the rule was stored as " & g1 & IIf(hasSecond, " / " & g2, "")
    End If
End Function

' When Modify does not work: delete the rule and add it again with the new
' (English) formulas w1/w2, keeping its other settings. Restores the old rule
' (o1/o2, English) if the new one is refused. Returns "" or the problem.
Private Function RecreateValidation(ByVal same As Range, ByVal v As Validation, ByVal t As Long, _
                                    ByVal alert As Long, ByVal op As Long, ByVal w1 As String, ByVal w2 As String, _
                                    ByVal n1 As String, ByVal n2 As String, ByVal o1 As String, ByVal o2 As String, _
                                    ByVal l1 As String, ByVal l2 As String) As String
    Dim ignoreBlank As Boolean, dropDown As Boolean, showIn As Boolean, showErr As Boolean
    Dim inTitle As String, inMsg As String, errTitle As String, errMsg As String, problem As String

    On Error Resume Next
    ignoreBlank = v.IgnoreBlank: dropDown = v.InCellDropdown
    showIn = v.ShowInput: showErr = v.ShowError
    inTitle = v.InputTitle: inMsg = v.InputMessage
    errTitle = v.ErrorTitle: errMsg = v.ErrorMessage
    Err.Clear
    On Error GoTo 0

    problem = AddValidation(same, t, alert, op, w1, w2)
    If problem = "" Then problem = ValidationStoredAs(same, n1, n2, l2 <> "")
    If problem <> "" Then
        If AddValidation(same, t, alert, op, o1, o2) <> "" Then
            problem = problem & " (the old rule could not be restored)"
        ElseIf ValidationStoredAs(same, l1, l2, l2 <> "") <> "" Then
            problem = problem & " (the old rule could not be restored)"
        End If
    End If
    On Error Resume Next
    With same.Validation
        .IgnoreBlank = ignoreBlank: .InCellDropdown = dropDown
        .ShowInput = showIn: .ShowError = showErr
        .InputTitle = inTitle: .InputMessage = inMsg
        .ErrorTitle = errTitle: .ErrorMessage = errMsg
    End With
    RecreateValidation = problem
End Function

Private Function AddValidation(ByVal same As Range, ByVal t As Long, ByVal alert As Long, ByVal op As Long, _
                               ByVal f1 As String, ByVal f2 As String) As String
    On Error Resume Next
    same.Validation.Delete
    Err.Clear
    If f2 <> "" Then
        same.Validation.Add Type:=t, AlertStyle:=alert, Operator:=op, Formula1:=f1, Formula2:=f2
    ElseIf t = xlValidateList Or t = xlValidateCustom Then
        same.Validation.Add Type:=t, AlertStyle:=alert, Formula1:=f1
    Else
        same.Validation.Add Type:=t, AlertStyle:=alert, Operator:=op, Formula1:=f1
    End If
    If Err.Number <> 0 Then AddValidation = Err.Description
End Function

' Converts a formula as conditional formatting and data validation return it:
' in the local language and separators. Returns the status; eng receives the
' English original, newLocal the converted formula in local form.
Private Function ConvertLocal(ByVal wb As Workbook, ByVal localF As String, ByRef eng As String, _
                              ByRef newLocal As String, ByRef note As String) As Long
    Dim nEng As String, n As String

    eng = "": newLocal = ""
    ConvertLocal = DG_UNCHANGED
    If Left$(localF, 1) <> "=" Then Exit Function
    If Not FormulaMightNeedWork(localF, m_portableRun, m_targetRun) Then Exit Function
    If Not Translate(wb, localF, True, eng) Then
        note = "the formula could not be read (needs a temporary sheet; is the workbook structure protected?)"
        ConvertLocal = DG_DEFERRED
        Exit Function
    End If
    ConvertLocal = DowngradeFormula(eng, nEng, n, True, m_portableRun, m_targetRun)
    If n <> "" Then note = IIf(note = "", "", note & "; ") & n
    If ConvertLocal = DG_CONVERTED Then
        If Not Translate(wb, nEng, False, newLocal) Then
            note = "the converted formula could not be entered"
            ConvertLocal = DG_FAILED
        Else
            eng = eng & vbLf & nEng                  ' keep both for the report
        End If
    End If
End Function

' Local <-> English formula text through a cell of a temporary hidden sheet
' (a cell keeps the text of references as it is; a name would bind them to
' the active sheet).
Private Function Translate(ByVal wb As Workbook, ByVal f As String, ByVal toEnglish As Boolean, _
                           ByRef result As String) As Boolean
    Dim c As Range
    On Error GoTo Failed
    If m_translator Is Nothing Then Exit Function
    Set c = m_translator.Range("A1")
    If toEnglish Then
        c.FormulaLocal = f
        result = c.Formula
    Else
        c.Formula = f
        result = c.FormulaLocal
    End If
    c.ClearContents
    Translate = True
Failed:
End Function

' Creates the hidden translator sheet (once per run).
Private Sub CreateTranslator(ByVal wb As Workbook)
    Dim before As Object
    If Not m_translator Is Nothing Then Exit Sub
    Set before = wb.ActiveSheet
    On Error Resume Next
    Set m_translator = wb.Worksheets.Add(After:=LastVisibleSheet(wb))
    If Not m_translator Is Nothing Then
        m_translator.Name = TRANSLATOR_NAME
        before.Select True            ' select the previous sheet alone before hiding the new one
        m_translator.Visible = xlSheetHidden
    End If
    before.Select True
End Sub

Private Sub DeleteTranslator()
    Dim alerts As Boolean
    If m_translator Is Nothing Then Exit Sub
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    m_translator.Visible = xlSheetVisible
    m_translator.Delete
    Application.DisplayAlerts = alerts
    Set m_translator = Nothing
End Sub

' New sheets go after the last visible sheet: in Excel 2016, a sheet added
' after a hidden last sheet cannot be renamed ("Out of memory").
Private Function LastVisibleSheet(ByVal wb As Workbook) As Object
    Dim k As Long
    For k = wb.Sheets.Count To 1 Step -1
        If wb.Sheets(k).Visible = xlSheetVisible Then
            Set LastVisibleSheet = wb.Sheets(k)
            Exit Function
        End If
    Next
    Set LastVisibleSheet = wb.Sheets(wb.Sheets.Count)
End Function


Private Sub RecordOther(ByVal rows As Collection, ByRef stats As RunStats, ByVal sheetName As String, _
                        ByVal location As String, ByVal st As Long, ByVal f As String, ByVal nf As String, _
                        ByVal note As String, ByVal doWrite As Boolean)
    Select Case st
    Case DG_CONVERTED: stats.Converted = stats.Converted + 1
    Case DG_DEFERRED: stats.Deferred = stats.Deferred + 1
    Case DG_FAILED: stats.Failed = stats.Failed + 1
    End Select
    If st = DG_DEFERRED Then nf = ""
    rows.Add Array(sheetName, location, StatusLabel(st, doWrite), f, nf, note)
End Sub

' The worse of two statuses (for rules with two formulas).
Private Function CombinedStatus(ByVal a As Long, ByVal b As Long) As Long
    If a = DG_FAILED Or b = DG_FAILED Then
        CombinedStatus = DG_FAILED
    ElseIf a = DG_DEFERRED Or b = DG_DEFERRED Then
        CombinedStatus = DG_DEFERRED
    ElseIf a = DG_CONVERTED Or b = DG_CONVERTED Then
        CombinedStatus = DG_CONVERTED
    Else
        CombinedStatus = DG_UNCHANGED
    End If
End Function

' English form of a rule formula for the report: the original part of eng (see
' ConvertLocal), or the local text when it was not translated.
Private Function OldPart(ByVal eng As String, ByVal localF As String) As String
    If eng = "" Then
        OldPart = localF
    ElseIf InStr(eng, vbLf) > 0 Then
        OldPart = Left$(eng, InStr(eng, vbLf) - 1)
    Else
        OldPart = eng
    End If
End Function

Private Function NewOrOld(ByVal st As Long, ByVal eng As String, ByVal newLocal As String, ByVal localF As String) As String
    If st = DG_CONVERTED Then
        NewOrOld = Mid$(eng, InStr(eng, vbLf) + 1)
    Else
        NewOrOld = OldPart(eng, localF)
    End If
End Function

Private Function JoinFormulas(ByVal e1 As String, ByVal e2 As String, ByVal l1 As String, ByVal l2 As String) As String
    Dim a As String, b As String
    a = OldPart(e1, l1)
    b = OldPart(e2, l2)
    JoinFormulas = a
    If b <> "" Then JoinFormulas = a & "  and  " & b
End Function

' True if a rule formula refers to a sheet other than ws (Excel 2007 does not
' allow that in conditional formatting and data validation).
Private Function OtherSheetRule(ByVal ws As Worksheet, ByVal f As String) As Boolean
    Dim tt() As FToken, cnt As Long, j As Long, t As String, sheetPart As String
    On Error GoTo Done
    cnt = Tokenize(f, tt)
    For j = 1 To cnt
        If tt(j).Kind = TK_REF Then
            t = tt(j).Text
            If InStrRev(t, "!") > 0 Then
                sheetPart = Left$(t, InStrRev(t, "!") - 1)
                If Left$(sheetPart, 1) = "'" And Right$(sheetPart, 1) = "'" Then
                    sheetPart = Replace(Mid$(sheetPart, 2, Len(sheetPart) - 2), "''", "'")
                End If
                If StrComp(sheetPart, ws.Name, vbTextCompare) <> 0 Then
                    OtherSheetRule = True
                    Exit Function
                End If
            End If
        End If
    Next
Done:
End Function

Private Function ShortAddress(ByVal addr As String) As String
    If Len(addr) > 60 Then addr = Left$(addr, 57) & "..."
    ShortAddress = addr
End Function

Private Function NameScope(ByVal nm As Name) As String
    If TypeOf nm.Parent Is Worksheet Then NameScope = nm.Parent.Name Else NameScope = "(workbook)"
End Function

Private Function IsSpecialName(ByVal nmName As String) As Boolean
    Dim u As String
    u = UCase$(nmName)
    IsSpecialName = (InStr(u, "_XLFN.") > 0 Or InStr(u, "_XLNM.") > 0 Or u = UCase$(TRANSLATOR_NAME))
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
    Set ws = wb.Worksheets.Add(After:=LastVisibleSheet(wb))
    ws.Select True                ' only this sheet selected (grouped sheets refuse formatting)
    On Error Resume Next          ' an unusual workbook may refuse the name; keep Excel's default then
    ws.Name = nm
    On Error GoTo 0
    Set AddReportSheet = ws
End Function

Private Sub WriteReport(ByVal ws As Worksheet, ByVal rows As Collection, ByRef stats As RunStats, _
                        ByVal src As Workbook, ByVal target As Workbook)
    Const HEADER_ROW As Long = 9
    Dim data() As Variant, i As Long, j As Long, r As Variant

    If target Is Nothing Then ws.Name = REPORT_SHEET
    ws.Range("A1").Value = "xlsx-downgrade " & XD_VERSION & " report (target: " & TargetDescription() & ")"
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

' Makes the copy to convert. A save started from VBA writes Excel's built-in
' Currency and Accounting formats in their US form (brackets for negative
' numbers) in Excel 2016, so the copy is a plain file copy of the workbook as
' last saved. Returns "" or the problem; note receives what the user should know.
Private Function MakeCopy(ByVal src As Workbook, ByVal copyPath As String, ByRef note As String) As String
    Dim alerts As Boolean
    note = ""
    If LCase$(Left$(src.FullName, 4)) <> "http" Then
        On Error Resume Next
        CreateObject("Scripting.FileSystemObject").CopyFile src.FullName, copyPath, False
        If Err.Number = 0 Then
            ' (Excel marks a workbook from a newer version as changed as soon as it
            ' recalculates it, so this note may appear without any edit of the user's.)
            If Not src.Saved Then
                note = "The copy was made from " & src.Name & " as it was last saved. If you edited " & _
                       "the workbook without saving, those edits are not in the copy."
            End If
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
    End If
    ' Fallback, e.g. for a workbook opened from the web: let Excel save a copy
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    src.SaveCopyAs copyPath
    MakeCopy = Err.Description
    On Error GoTo 0
    Application.DisplayAlerts = alerts
    If MakeCopy = "" Then
        note = "Excel saved this copy from a macro. In Excel 2016 this can turn Currency and Accounting " & _
               "formats into their US form, with negative numbers in brackets."
    End If
End Function

' Saves with Excel's own Save command: a save started by VBA itself would write
' Currency and Accounting formats in their US form (see MakeCopy).
Private Sub SaveWorkbook(ByVal wb As Workbook)
    Dim alerts As Boolean
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Activate
    Application.CommandBars.ExecuteMso "FileSave"
    If Err.Number <> 0 Or Not wb.Saved Then
        Err.Clear
        wb.Save                    ' fallback; may write the US formats
    End If
    On Error GoTo 0
    Application.DisplayAlerts = alerts
End Sub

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

' The target in copy names: "Excel 2016" or "Excel 2007".
Private Function TargetName() As String
    If m_targetRun = TARGET_2007 Then TargetName = "Excel 2007" Else TargetName = "Excel 2016"
End Function

' The target in questions and in the report.
Private Function TargetDescription() As String
    If m_targetRun = TARGET_2007 Then
        TargetDescription = "Excel 2007"
    Else
        TargetDescription = "Excel 2010, 2013 and 2016"
    End If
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
        CopyName = base & " (" & TargetName() & ")" & ext
    Else
        CopyName = base & " (" & TargetName() & ") " & (k + 1) & ext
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
