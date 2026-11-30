Attribute VB_Name = "FormulaRewriter"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Rewrites formulas that use functions unknown to Excel 2016 into equivalents
' made of older functions. Works on formula text only; no workbook access.
'
' Rules implemented:
'   IFS(c1,v1,c2,v2,...)  ->  IF(c1,v1,IF(c2,v2,...,NA()))
'   CONCAT(a,b,A1:B2)     ->  a&b&A1&B1&A2&B2
'
Option Explicit

Public Const DG_UNCHANGED As Long = 0
Public Const DG_CONVERTED As Long = 1
Public Const DG_DEFERRED As Long = 2   ' needs conversion, but cannot be converted (yet)
Public Const DG_FAILED As Long = 3     ' converted, but Excel rejected the new formula

Public Const MAX_CONCAT_CELLS As Long = 200
Private Const MAX_FORMULA_LEN As Long = 8192
Private Const MAX_NESTING As Long = 64

' Functions missing in Excel 2016 (names without the _xlfn. / _xlws. prefixes)
Private Const UNSUPPORTED As String = "|IFS|SWITCH|MAXIFS|MINIFS|CONCAT|TEXTJOIN|XLOOKUP|XMATCH" & _
    "|FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|RANDARRAY|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL" & _
    "|MAKEARRAY|ISOMITTED|TEXTBEFORE|TEXTAFTER|TEXTSPLIT|VSTACK|HSTACK|TOCOL|TOROW|WRAPROWS" & _
    "|WRAPCOLS|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|EXPAND|ANCHORARRAY|SINGLE|STOCKHISTORY" & _
    "|VALUETOTEXT|ARRAYTOTEXT|IMAGE|GROUPBY|PIVOTBY|PERCENTOF|REGEXTEST|REGEXEXTRACT" & _
    "|REGEXREPLACE|TRIMRANGE|FIELDVALUE|TRANSLATE|DETECTLANGUAGE|COPILOT|"

' Functions that have a rewrite rule here
Private Const HANDLED As String = "|IFS|CONCAT|"

' Functions that reduce range arguments to a single value
Private Const REDUCERS As String = "|SUM|SUMIF|SUMIFS|SUMPRODUCT|PRODUCT|COUNT|COUNTA|COUNTBLANK" & _
    "|COUNTIF|COUNTIFS|AVERAGE|AVERAGEA|AVERAGEIF|AVERAGEIFS|MAX|MAXA|MIN|MINA|MAXIFS|MINIFS" & _
    "|MEDIAN|MODE|MODE.SNGL|LARGE|SMALL|STDEV|STDEVP|STDEV.S|STDEV.P|VAR|VARP|VAR.S|VAR.P" & _
    "|VLOOKUP|HLOOKUP|MATCH|LOOKUP|ROWS|COLUMNS|AND|OR|AGGREGATE|SUBTOTAL|RANK|RANK.EQ" & _
    "|RANK.AVG|PERCENTILE|QUARTILE|CONCAT|TEXTJOIN|"

Private m_reasons As Collection
Private m_names As Variant

' Converts one formula (including the leading "=").
' Returns DG_UNCHANGED, DG_CONVERTED or DG_DEFERRED; newFormula receives the
' result (the original when not converted) and note the reason for deferral.
Public Function DowngradeFormula(ByVal formula As String, ByRef newFormula As String, _
                                 ByRef note As String) As Long
    Dim toks() As FToken, cnt As Long, body As String, result As String, leftovers As String

    newFormula = formula
    note = ""
    DowngradeFormula = DG_UNCHANGED
    If Left$(formula, 1) <> "=" Then Exit Function
    body = Mid$(formula, 2)
    Set m_reasons = New Collection

    On Error GoTo ParseFailed
    cnt = Tokenize(body, toks)
    result = RewriteSpan(toks, 1, cnt, True)
    leftovers = UnsupportedFunctions(result)
    On Error GoTo 0

    If leftovers <> "" Then AddReason "not supported yet: " & leftovers
    If m_reasons.Count > 0 Then
        note = JoinReasons()
        DowngradeFormula = DG_DEFERRED
        Exit Function
    End If
    If result = body Then Exit Function

    If Len(result) + 1 > MAX_FORMULA_LEN Then
        note = "converted formula would be too long (" & (Len(result) + 1) & _
               " characters, Excel allows " & MAX_FORMULA_LEN & ")"
        DowngradeFormula = DG_DEFERRED
        Exit Function
    End If
    If NestingDepth(result) > MAX_NESTING Then
        note = "converted formula would nest more than " & MAX_NESTING & " functions"
        DowngradeFormula = DG_DEFERRED
        Exit Function
    End If

    newFormula = "=" & result
    DowngradeFormula = DG_CONVERTED
    Exit Function

ParseFailed:
    note = "could not parse formula: " & Err.Description
    DowngradeFormula = DG_DEFERRED
End Function

' Cheap pre-check, so that ordinary formulas are not parsed at all.
Public Function FormulaMightNeedWork(ByVal formula As String) As Boolean
    Dim u As String, i As Long
    u = UCase$(formula)
    If InStr(u, "_XLFN.") > 0 Or InStr(u, "_XLWS.") > 0 Then
        FormulaMightNeedWork = True
        Exit Function
    End If
    If IsEmpty(m_names) Then m_names = Split(Mid$(UNSUPPORTED, 2, Len(UNSUPPORTED) - 2), "|")
    For i = LBound(m_names) To UBound(m_names)
        If InStr(u, m_names(i) & "(") > 0 Then
            FormulaMightNeedWork = True
            Exit Function
        End If
    Next
End Function

' Function name without _xlfn. / _xlws. prefixes, upper case.
Public Function BaseName(ByVal name As String) As String
    Dim u As String
    u = UCase$(name)
    Do
        If Left$(u, 6) = "_XLFN." Or Left$(u, 6) = "_XLWS." Then
            u = Mid$(u, 7)
        Else
            Exit Do
        End If
    Loop
    BaseName = u
End Function

' ---------------------------------------------------------------------------
' Rewriting

' Rewrites toks(a..b). standalone = the span is a whole formula or a whole
' function argument, so a rewritten call filling it needs no parentheses.
Private Function RewriteSpan(toks() As FToken, ByVal a As Long, ByVal b As Long, _
                             ByVal standalone As Boolean) As String
    Dim i As Long, closeIdx As Long, out As String, expr As String
    Dim firstTok As Long, lastTok As Long

    firstTok = a
    Do While firstTok <= b
        If toks(firstTok).Kind <> TK_SPACE Then Exit Do
        firstTok = firstTok + 1
    Loop
    lastTok = b
    Do While lastTok >= a
        If toks(lastTok).Kind <> TK_SPACE Then Exit Do
        lastTok = lastTok - 1
    Loop

    i = a
    Do While i <= b
        If toks(i).Kind = TK_FUNC Then
            expr = RewriteCall(toks, i, b, closeIdx)
            If Not (standalone And i = firstTok And closeIdx = lastTok) Then
                If Not IsAtomic(expr) Then expr = "(" & expr & ")"
            End If
            out = out & expr
            i = closeIdx + 1
        Else
            out = out & toks(i).Text
            i = i + 1
        End If
    Loop
    RewriteSpan = out
End Function

' Rewrites the call starting at toks(i) (the function name). Arguments are
' rewritten first, so nested calls are handled from the inside out.
Private Function RewriteCall(toks() As FToken, ByVal i As Long, ByVal b As Long, _
                             ByRef closeIdx As Long) As String
    Dim openIdx As Long, j As Long, depth As Long, argStart As Long
    Dim n As Long, args() As String

    openIdx = i + 1
    closeIdx = MatchingClose(toks, openIdx, b)
    If closeIdx > openIdx + 1 Then
        argStart = openIdx + 1
        For j = openIdx + 1 To closeIdx
            If j = closeIdx Or (toks(j).Kind = TK_SEP And depth = 0) Then
                n = n + 1
                ReDim Preserve args(1 To n)
                args(n) = RewriteSpan(toks, argStart, j - 1, True)
                argStart = j + 1
            ElseIf toks(j).Kind = TK_OPEN Then
                depth = depth + 1
            ElseIf toks(j).Kind = TK_CLOSE Then
                depth = depth - 1
            End If
        Next
    End If
    RewriteCall = ApplyRule(toks(i).Text, args, n)
End Function

Private Function ApplyRule(ByVal name As String, args() As String, ByVal n As Long) As String
    Select Case BaseName(name)
    Case "IFS":    ApplyRule = RuleIfs(name, args, n)
    Case "CONCAT": ApplyRule = RuleConcat(name, args, n)
    Case Else:     ApplyRule = RebuildCall(name, args, n)
    End Select
End Function

Private Function RebuildCall(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim k As Long, s As String
    s = name & "("
    For k = 1 To n
        If k > 1 Then s = s & ","
        s = s & args(k)
    Next
    RebuildCall = s & ")"
End Function

' IFS(c1,v1,...,cn,vn) -> IF(c1,v1,IF(...,IF(cn,vn,NA())))
' NA() is what IFS returns when no condition is met. A final TRUE condition
' becomes the plain last value.
Private Function RuleIfs(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim p As Long, lastPair As Long, tail As String

    If n < 2 Or (n Mod 2) <> 0 Then
        AddReason "IFS: needs condition/value pairs, found " & n & " argument(s)"
        RuleIfs = RebuildCall(name, args, n)
        Exit Function
    End If

    lastPair = n \ 2
    If UCase$(TrimWs(args(n - 1))) = "TRUE" Then
        tail = TrimWs(args(n))
        If tail = "" Then tail = "0"
        lastPair = lastPair - 1
    Else
        tail = "NA()"
    End If
    For p = lastPair To 1 Step -1
        tail = "IF(" & args(2 * p - 1) & "," & args(2 * p) & "," & tail & ")"
    Next
    RuleIfs = tail
End Function

' CONCAT(...) -> chain of "&". Ranges are expanded cell by cell, row by row.
' Arguments that could produce several values (array expressions, whole
' columns, names, tables) cannot be expanded at conversion time and are deferred.
Private Function RuleConcat(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim k As Long, t As String, tt() As FToken, cnt As Long
    Dim pieces As New Collection, problem As String, r As RefInfo, cell As Variant, out As String

    For k = 1 To n
        t = TrimWs(args(k))
        If t <> "" Then
            cnt = Tokenize(t, tt)
            If cnt = 1 Then
                Select Case tt(1).Kind
                Case TK_NUMBER, TK_STRING, TK_BOOL, TK_ERROR
                    pieces.Add t
                Case TK_REF
                    r = ParseRef(t)
                    Select Case r.Kind
                    Case REF_CELL
                        pieces.Add t
                    Case REF_AREA
                        If CellCount(r) > MAX_CONCAT_CELLS Then
                            problem = "range " & t & " has " & CellCount(r) & _
                                      " cells (limit " & MAX_CONCAT_CELLS & ")"
                        Else
                            For Each cell In AreaCells(r)
                                pieces.Add cell
                            Next
                        End If
                    Case REF_COLS, REF_ROWS
                        problem = "whole column/row reference " & t
                    Case REF_NAME
                        problem = "defined name " & t & " may refer to several cells"
                    Case REF_TABLE
                        problem = "table reference " & t
                    Case REF_3D
                        problem = "3-D reference " & t
                    Case Else
                        problem = "unsupported reference " & t
                    End Select
                Case TK_ARRAY
                    problem = "array constant " & t
                Case Else
                    problem = "unexpected argument " & t
                End Select
            ElseIf MayReturnArray(tt, cnt) Then
                problem = "argument may return several values: " & t
            ElseIf HasTopLevelComparison(tt, cnt) Then
                pieces.Add "(" & t & ")"
            Else
                pieces.Add t
            End If
            If problem <> "" Then Exit For
        End If
    Next

    If problem <> "" Then
        AddReason "CONCAT: " & problem
        RuleConcat = RebuildCall(name, args, n)
        Exit Function
    End If

    Select Case pieces.Count
    Case 0
        out = """"""
    Case 1
        out = pieces(1)
        If Left$(out, 1) <> """" Then out = out & "&"""""   ' CONCAT always returns text
    Case Else
        For k = 1 To pieces.Count
            If k > 1 Then out = out & "&"
            out = out & pieces(k)
        Next
    End Select
    RuleConcat = out
End Function

' ---------------------------------------------------------------------------
' Helpers

' True if the expression contains a multi-cell reference, name or array that
' is not inside a function reducing it to a single value (SUM, COUNTIF, ...).
Private Function MayReturnArray(tt() As FToken, ByVal cnt As Long) As Boolean
    Dim j As Long, level As Long, safe As Long, pending As Boolean
    Dim st() As Boolean, r As RefInfo

    ReDim st(0 To cnt)
    For j = 1 To cnt
        Select Case tt(j).Kind
        Case TK_FUNC
            pending = (InStr(REDUCERS, "|" & BaseName(tt(j).Text) & "|") > 0)
        Case TK_OPEN
            level = level + 1
            st(level) = pending
            If pending Then safe = safe + 1
            pending = False
        Case TK_CLOSE
            If level > 0 Then
                If st(level) Then safe = safe - 1
                level = level - 1
            End If
        Case TK_REF
            If safe = 0 Then
                r = ParseRef(tt(j).Text)
                If r.Kind <> REF_CELL Then
                    MayReturnArray = True
                    Exit Function
                End If
            End If
        Case TK_ARRAY
            If safe = 0 Then
                MayReturnArray = True
                Exit Function
            End If
        Case TK_OP
            If tt(j).Text = ":" And safe = 0 Then
                MayReturnArray = True
                Exit Function
            End If
        End Select
    Next
End Function

' "&" binds tighter than comparisons: A1=B1 must become (A1=B1)&...
Private Function HasTopLevelComparison(tt() As FToken, ByVal cnt As Long) As Boolean
    Dim j As Long, depth As Long
    For j = 1 To cnt
        Select Case tt(j).Kind
        Case TK_OPEN
            depth = depth + 1
        Case TK_CLOSE
            depth = depth - 1
        Case TK_OP
            If depth = 0 Then
                Select Case tt(j).Text
                Case "=", "<>", "<", ">", "<=", ">="
                    HasTopLevelComparison = True
                    Exit Function
                End Select
            End If
        End Select
    Next
End Function

' True if expr can replace a function call without parentheses: a single
' value/reference, a single function call or a parenthesized group.
Private Function IsAtomic(ByVal expr As String) As Boolean
    Dim t As String, tt() As FToken, cnt As Long

    t = TrimWs(expr)
    If t = "" Then
        IsAtomic = True
        Exit Function
    End If
    On Error GoTo NotAtomic
    cnt = Tokenize(t, tt)
    If cnt = 1 Then
        IsAtomic = (tt(1).Kind <> TK_OP)
    ElseIf tt(1).Kind = TK_FUNC Then
        IsAtomic = (MatchingClose(tt, 2, cnt) = cnt)
    ElseIf tt(1).Kind = TK_OPEN Then
        IsAtomic = (MatchingClose(tt, 1, cnt) = cnt)
    End If
    Exit Function
NotAtomic:
    IsAtomic = False
End Function

' Deepest nesting of function calls.
Private Function NestingDepth(ByVal body As String) As Long
    Dim tt() As FToken, cnt As Long, j As Long, level As Long, funcs As Long, best As Long
    Dim st() As Boolean, pending As Boolean

    cnt = Tokenize(body, tt)
    ReDim st(0 To cnt)
    For j = 1 To cnt
        Select Case tt(j).Kind
        Case TK_FUNC
            pending = True
        Case TK_OPEN
            level = level + 1
            st(level) = pending
            If pending Then funcs = funcs + 1
            If funcs > best Then best = funcs
            pending = False
        Case TK_CLOSE
            If level > 0 Then
                If st(level) Then funcs = funcs - 1
                level = level - 1
            End If
        End Select
    Next
    NestingDepth = best
End Function

' Comma-separated list of functions in body that Excel 2016 lacks and that
' have no rule here (failed rules already explain themselves).
Private Function UnsupportedFunctions(ByVal body As String) As String
    Dim tt() As FToken, cnt As Long, j As Long, base As String, found As String

    cnt = Tokenize(body, tt)
    found = "|"
    For j = 1 To cnt
        If tt(j).Kind = TK_FUNC Then
            base = BaseName(tt(j).Text)
            If InStr(HANDLED, "|" & base & "|") = 0 Then
                If InStr(UNSUPPORTED, "|" & base & "|") > 0 Or HasFuturePrefix(tt(j).Text) Then
                    If InStr(found, "|" & base & "|") = 0 Then found = found & base & "|"
                End If
            End If
        End If
    Next
    If found <> "|" Then
        UnsupportedFunctions = Replace(Mid$(found, 2, Len(found) - 2), "|", ", ")
    End If
End Function

' Excel shows the _xlfn. prefix for functions the running version does not know.
Private Function HasFuturePrefix(ByVal name As String) As Boolean
    Dim u As String
    u = UCase$(name)
    HasFuturePrefix = (Left$(u, 6) = "_XLFN." Or Left$(u, 6) = "_XLWS.")
End Function

Private Function TrimWs(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case Left$(s, 1)
        Case " ", vbTab, vbCr, vbLf: s = Mid$(s, 2)
        Case Else: Exit Do
        End Select
    Loop
    Do While Len(s) > 0
        Select Case Right$(s, 1)
        Case " ", vbTab, vbCr, vbLf: s = Left$(s, Len(s) - 1)
        Case Else: Exit Do
        End Select
    Loop
    TrimWs = s
End Function

Private Sub AddReason(ByVal msg As String)
    Dim v As Variant
    For Each v In m_reasons
        If v = msg Then Exit Sub
    Next
    m_reasons.Add msg
End Sub

Private Function JoinReasons() As String
    Dim v As Variant, s As String
    For Each v In m_reasons
        If s <> "" Then s = s & "; "
        s = s & v
    Next
    JoinReasons = s
End Function
