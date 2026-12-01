Attribute VB_Name = "FormulaRewriter"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Rewrites formulas that use functions unknown to Excel 2016 into equivalents
' made of older functions. Works on formula text only; no workbook access.
'
' Rules implemented:
'   IFS(c1,v1,c2,v2,...)        ->  IF(c1,v1,IF(c2,v2,...,NA()))
'   SWITCH(x,v1,r1,v2,r2,def)   ->  IF(x=v1,r1,IF(x=v2,r2,def))
'   CONCAT(a,b,A1:B2)           ->  a&b&A1&B1&A2&B2
'   TEXTJOIN(d,FALSE,A1:A3)     ->  A1&d&A2&d&A3
'   TEXTJOIN(d,TRUE,A1:A3)      ->  MID(IF(A1="","",d&A1)&...,LEN(d)+1,32767)
'   MAXIFS(m,r1,c1,...)         ->  IFERROR(AGGREGATE(14,6,m/(ISNUMBER(m)*(cond1)*...),1),0)
'   MINIFS(m,r1,c1,...)         ->  the same with AGGREGATE(15,...)
'   XLOOKUP(x,la,ra)            ->  INDEX(ra,MATCH(x,la,0))
'   XLOOKUP(x,la,ra,nf)         ->  IF(ISNA(MATCH(x,la,0)),nf,INDEX(ra,MATCH(x,la,0)))
'   XMATCH(x,la)                ->  MATCH(x,la,0)
'   SINGLE(x)  (shown as @x)    ->  x, where Excel 2016 intersects implicitly anyway
'
' Optional "portable" rules (independent of the regional settings of the computer):
'   TEXT(d,"YYYY-MM-DD")        ->  YEAR(d)&"-"&TEXT(MONTH(d),"00")&"-"&TEXT(DAY(d),"00")
'                                   (date codes of several languages are recognized)
'   SUBSTITUTE(FIXED(x,2,TRUE),".",y)  ->  SUBSTITUTE(FIXED(x,2,TRUE),MID(1/2,2,1),y)
'
' Also: PlanArrayEntry splits array formulas longer than 255 characters into
' a short first formula plus replacements (see Downgrade.WriteArrayFormula).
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
Private Const HANDLED As String = "|IFS|SWITCH|CONCAT|TEXTJOIN|MAXIFS|MINIFS|XLOOKUP|XMATCH|SINGLE|"

' Targets: Excel 2010-2016 (the default) or Excel 2007
Public Const TARGET_2010 As Long = 2010
Public Const TARGET_2007 As Long = 2007

' Functions that came with Excel 2010 and Excel 2013 (missing in Excel 2007)
Private Const NEW_IN_2010 As String = "|AGGREGATE|NETWORKDAYS.INTL|WORKDAY.INTL|CEILING.PRECISE" & _
    "|FLOOR.PRECISE|ISO.CEILING|BETA.DIST|BETA.INV|BINOM.DIST|BINOM.INV|CHISQ.DIST|CHISQ.DIST.RT" & _
    "|CHISQ.INV|CHISQ.INV.RT|CHISQ.TEST|CONFIDENCE.NORM|CONFIDENCE.T|COVARIANCE.P|COVARIANCE.S" & _
    "|ERF.PRECISE|ERFC.PRECISE|EXPON.DIST|F.DIST|F.DIST.RT|F.INV|F.INV.RT|F.TEST|GAMMA.DIST" & _
    "|GAMMA.INV|GAMMALN.PRECISE|HYPGEOM.DIST|LOGNORM.DIST|LOGNORM.INV|MODE.MULT|MODE.SNGL" & _
    "|NEGBINOM.DIST|NORM.DIST|NORM.INV|NORM.S.DIST|NORM.S.INV|PERCENTILE.EXC|PERCENTILE.INC" & _
    "|PERCENTRANK.EXC|PERCENTRANK.INC|POISSON.DIST|QUARTILE.EXC|QUARTILE.INC|RANK.AVG|RANK.EQ" & _
    "|STDEV.P|STDEV.S|T.DIST|T.DIST.2T|T.DIST.RT|T.INV|T.INV.2T|T.TEST|VAR.P|VAR.S|WEIBULL.DIST|Z.TEST|"
Private Const NEW_IN_2013 As String = "|ACOT|ACOTH|ARABIC|BASE|BINOM.DIST.RANGE|BITAND|BITLSHIFT" & _
    "|BITOR|BITRSHIFT|BITXOR|CEILING.MATH|COMBINA|COT|COTH|CSC|CSCH|DAYS|DECIMAL|ENCODEURL|FILTERXML" & _
    "|FLOOR.MATH|FORMULATEXT|GAMMA|GAUSS|IFNA|IMCOSH|IMCOT|IMCSC|IMCSCH|IMSEC|IMSECH|IMSINH|IMTAN" & _
    "|ISFORMULA|ISOWEEKNUM|MUNIT|NUMBERVALUE|PDURATION|PERMUTATIONA|PHI|RRI|SEC|SECH|SHEET|SHEETS" & _
    "|SKEW.P|UNICHAR|UNICODE|WEBSERVICE|XOR|"

' Excel 2010 functions that only got a new name: new=old, with the same arguments
Private Const RENAMED_2010 As String = "|STDEV.S=STDEV|STDEV.P=STDEVP|VAR.S=VAR|VAR.P=VARP" & _
    "|MODE.SNGL=MODE|PERCENTILE.INC=PERCENTILE|QUARTILE.INC=QUARTILE|PERCENTRANK.INC=PERCENTRANK" & _
    "|RANK.EQ=RANK|NORM.DIST=NORMDIST|NORM.INV=NORMINV|NORM.S.INV=NORMSINV|LOGNORM.INV=LOGINV" & _
    "|BINOM.DIST=BINOMDIST|BINOM.INV=CRITBINOM|EXPON.DIST=EXPONDIST|GAMMA.DIST=GAMMADIST" & _
    "|GAMMA.INV=GAMMAINV|POISSON.DIST=POISSON|WEIBULL.DIST=WEIBULL|CONFIDENCE.NORM=CONFIDENCE" & _
    "|COVARIANCE.P=COVAR|CHISQ.DIST.RT=CHIDIST|CHISQ.INV.RT=CHIINV|CHISQ.TEST=CHITEST" & _
    "|F.DIST.RT=FDIST|F.INV.RT=FINV|F.TEST=FTEST|T.TEST=TTEST|T.INV.2T=TINV|Z.TEST=ZTEST" & _
    "|GAMMALN.PRECISE=GAMMALN|ERF.PRECISE=ERF|ERFC.PRECISE=ERFC|BETA.INV=BETAINV|"

' Functions from Excel 2010 and 2013 with a formula rule for Excel 2007 (besides the renames)
Private Const RULES_2007 As String = "|NORM.S.DIST|LOGNORM.DIST|T.DIST.2T|T.DIST.RT|T.DIST|T.INV" & _
    "|CHISQ.DIST|CHISQ.INV|F.DIST|F.INV|HYPGEOM.DIST|BETA.DIST|NEGBINOM.DIST|RANK.AVG|CONFIDENCE.T" & _
    "|NETWORKDAYS.INTL|WORKDAY.INTL|CEILING.PRECISE|ISO.CEILING|CEILING.MATH|FLOOR.PRECISE|FLOOR.MATH" & _
    "|IFNA|XOR|DAYS|ISOWEEKNUM|COT|CSC|SEC|COTH|CSCH|SECH|ACOT|ACOTH|GAUSS|PHI|PDURATION|RRI" & _
    "|PERMUTATIONA|"

' Groups of unsupported functions, for the explanation in the report
Private Const SPILLERS As String = "|FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|RANDARRAY|VSTACK|HSTACK" & _
    "|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|EXPAND|TEXTSPLIT|GROUPBY" & _
    "|PIVOTBY|TRIMRANGE|"
Private Const LAMBDAS As String = "|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|ISOMITTED|"
Private Const ONLINE As String = "|STOCKHISTORY|IMAGE|FIELDVALUE|TRANSLATE|DETECTLANGUAGE|COPILOT|"

' Array formula entry (Range.FormulaArray) accepts at most this many characters
Public Const ARRAY_FORMULA_LIMIT As Long = 255
Private Const PLACEHOLDER_STEM As String = "xdph_"

' Functions returning a different value on every evaluation (must not be repeated)
Private Const RANDOM_FUNCS As String = "|RAND|RANDBETWEEN|RANDARRAY|"

' Functions that reduce range arguments to a single value
Private Const REDUCERS As String = "|SUM|SUMIF|SUMIFS|SUMPRODUCT|PRODUCT|COUNT|COUNTA|COUNTBLANK" & _
    "|COUNTIF|COUNTIFS|AVERAGE|AVERAGEA|AVERAGEIF|AVERAGEIFS|MAX|MAXA|MIN|MINA|MAXIFS|MINIFS" & _
    "|MEDIAN|MODE|MODE.SNGL|LARGE|SMALL|STDEV|STDEVP|STDEV.S|STDEV.P|VAR|VARP|VAR.S|VAR.P" & _
    "|VLOOKUP|HLOOKUP|MATCH|LOOKUP|ROWS|COLUMNS|AND|OR|AGGREGATE|SUBTOTAL|RANK|RANK.EQ" & _
    "|RANK.AVG|PERCENTILE|QUARTILE|CONCAT|TEXTJOIN|"

Private m_reasons As Collection
Private m_names As Variant
Private m_phCount As Long
Private m_ph() As String
Private m_rep() As String
Private m_isArray As Boolean     ' the formula is an array formula (Ctrl+Shift+Enter)
Private m_callDepth As Long      ' number of function calls enclosing the call being rewritten
Private m_portable As Boolean    ' also apply the regional-settings rules
Private m_target As Long         ' TARGET_2010 or TARGET_2007
Private m_needsArray As Boolean  ' the converted formula must be entered as an array formula
Private m_warnings As Collection ' problems that do not block other conversions in the cell


' Converts one formula (including the leading "=").
' Returns DG_UNCHANGED, DG_CONVERTED or DG_DEFERRED; newFormula receives the
' result (the original when not converted) and note the reason for deferral.
Public Function DowngradeFormula(ByVal formula As String, ByRef newFormula As String, _
                                 ByRef note As String, _
                                 Optional ByVal isArrayFormula As Boolean = False, _
                                 Optional ByVal portable As Boolean = False, _
                                 Optional ByVal target As Long = TARGET_2010) As Long
    Dim toks() As FToken, cnt As Long, body As String, result As String

    newFormula = formula
    note = ""
    DowngradeFormula = DG_UNCHANGED
    If Left$(formula, 1) <> "=" Then Exit Function
    body = Mid$(formula, 2)
    Set m_reasons = New Collection
    Set m_warnings = New Collection
    m_isArray = isArrayFormula
    m_portable = portable
    If target = TARGET_2007 Then m_target = TARGET_2007 Else m_target = TARGET_2010
    m_callDepth = 0
    m_needsArray = False

    On Error GoTo ParseFailed
    cnt = Tokenize(body, toks)
    result = RewriteSpan(toks, 1, cnt, True)
    ReportUnsupported result
    If m_needsArray Then
        If RestMayReturnArray(toks, cnt) Then
            AddReason "MAXIFS/MINIFS: for Excel 2007 the cell must become an array formula, which would " & _
                      "change how the other ranges in this formula are calculated"
        End If
    End If
    On Error GoTo 0

    ' warnings only block the cell when nothing else changes in it
    Dim v As Variant
    For Each v In m_warnings
        If result = body Then AddReason v
    Next
    If m_reasons.Count > 0 Then
        note = JoinReasons()
        DowngradeFormula = DG_DEFERRED
        Exit Function
    End If
    If result = body Then Exit Function
    For Each v In m_warnings
        If note <> "" Then note = note & "; "
        note = note & "left as is: " & v
    Next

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

' True when the formula converted last must be entered as an array formula
' (Ctrl+Shift+Enter): MAXIFS/MINIFS for Excel 2007 in a normal cell.
Public Function NeedsArrayEntry() As Boolean
    NeedsArrayEntry = m_needsArray
End Function

' True if the formula, without its MAXIFS/MINIFS calls, contains a range where a
' single value is expected: in an array formula, such a range is no longer
' reduced to the value in the formula's row or column.
Private Function RestMayReturnArray(toks() As FToken, ByVal cnt As Long) As Boolean
    Dim i As Long, rest As String, base As String
    i = 1
    Do While i <= cnt
        base = ""
        If toks(i).Kind = TK_FUNC Then base = BaseName(toks(i).Text)
        If base = "MAXIFS" Or base = "MINIFS" Then
            rest = rest & "0"
            i = MatchingClose(toks, i + 1, cnt) + 1
        Else
            rest = rest & toks(i).Text
            i = i + 1
        End If
    Loop
    RestMayReturnArray = MayReturnArrayText(rest)
End Function

' Cheap pre-check, so that ordinary formulas are not parsed at all.
Public Function FormulaMightNeedWork(ByVal formula As String, _
                                     Optional ByVal portable As Boolean = False, _
                                     Optional ByVal target As Long = TARGET_2010) As Boolean
    Dim u As String, i As Long, names07 As Variant
    u = UCase$(formula)
    If target = TARGET_2007 Then
        names07 = Split(Mid$(NEW_IN_2010, 2) & Mid$(NEW_IN_2013, 2, Len(NEW_IN_2013) - 2), "|")
        For i = LBound(names07) To UBound(names07)
            If InStr(u, names07(i) & "(") > 0 Then
                FormulaMightNeedWork = True
                Exit Function
            End If
        Next
    End If
    If portable And (InStr(u, "TEXT(") > 0 Or InStr(u, "FIXED(") > 0 Or InStr(u, "SUBSTITUTE(") > 0) Then
        FormulaMightNeedWork = True
        Exit Function
    End If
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
    m_callDepth = m_callDepth + 1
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
    m_callDepth = m_callDepth - 1
    RewriteCall = ApplyRule(toks(i).Text, args, n)
End Function

Private Function ApplyRule(ByVal name As String, args() As String, ByVal n As Long) As String
    Select Case BaseName(name)
    Case "IFS":      ApplyRule = RuleIfs(name, args, n)
    Case "SWITCH":   ApplyRule = RuleSwitch(name, args, n)
    Case "CONCAT":   ApplyRule = RuleConcat(name, args, n)
    Case "TEXTJOIN": ApplyRule = RuleTextJoin(name, args, n)
    Case "MAXIFS":   ApplyRule = RuleMaxMinIfs(name, args, n, True)
    Case "MINIFS":   ApplyRule = RuleMaxMinIfs(name, args, n, False)
    Case "XLOOKUP":  ApplyRule = RuleXLookup(name, args, n)
    Case "XMATCH":   ApplyRule = RuleXMatch(name, args, n)
    Case "SINGLE":   ApplyRule = RuleSingle(name, args, n)
    Case "TEXT"
        If m_portable Then ApplyRule = RuleText(name, args, n) Else ApplyRule = RebuildCall(name, args, n)
    Case "SUBSTITUTE"
        If m_portable Then ApplyRule = RuleSubstitute(name, args, n) Else ApplyRule = RebuildCall(name, args, n)
    Case Else
        If m_target = TARGET_2007 And IsHandled2007(BaseName(name)) Then
            ApplyRule = Rule2007(name, args, n)
        Else
            ApplyRule = RebuildCall(name, args, n)
        End If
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

' SWITCH(x,v1,r1,...,[default]) -> IF(x=v1,r1,IF(...,default or NA()))
' x is repeated in every IF, so expressions with random functions are deferred.
Private Function RuleSwitch(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim x As String, tail As String, p As Long, pairs As Long, v As String, tt() As FToken, cnt As Long, j As Long

    If n < 3 Then
        AddReason "SWITCH: needs an expression and at least one value/result pair, found " & n & " argument(s)"
        RuleSwitch = RebuildCall(name, args, n)
        Exit Function
    End If
    x = TrimWs(args(1))
    cnt = Tokenize(x, tt)
    For j = 1 To cnt
        If tt(j).Kind = TK_FUNC Then
            If InStr(RANDOM_FUNCS, "|" & BaseName(tt(j).Text) & "|") > 0 Then
                AddReason "SWITCH: the tested expression uses " & BaseName(tt(j).Text) & _
                          ", which would give a different value in each IF"
                RuleSwitch = RebuildCall(name, args, n)
                Exit Function
            End If
        End If
    Next
    For p = 2 To n
        If TrimWs(args(p)) = "" And (p Mod 2 = 0) And p < n Then
            AddReason "SWITCH: empty value to compare with"
            RuleSwitch = RebuildCall(name, args, n)
            Exit Function
        End If
    Next
    If x = "" Or Not IsAtomic(x) Then x = "(" & x & ")"

    pairs = (n - 1) \ 2
    If (n - 1) Mod 2 = 1 Then
        tail = TrimWs(args(n))           ' default
        If tail = "" Then tail = "0"
    Else
        tail = "NA()"
    End If
    For p = pairs To 1 Step -1
        v = TrimWs(args(2 * p))
        If Not IsAtomic(v) Then v = "(" & v & ")"
        tail = "IF(" & x & "=" & v & "," & args(2 * p + 1) & "," & tail & ")"
    Next
    RuleSwitch = tail
End Function

' CONCAT(...) -> chain of "&". Ranges are expanded cell by cell, row by row.
' Arguments that could produce several values (array expressions, whole
' columns, names, tables) cannot be expanded at conversion time and are deferred.
Private Function RuleConcat(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim pieces As New Collection, problem As String, k As Long, out As String

    problem = CollectPieces(args, 1, n, pieces)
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

' TEXTJOIN(delimiter, ignore_empty, text1, ...). Ranges are expanded like in CONCAT.
'   ignore_empty FALSE: p1&d&p2&d&p3
'   ignore_empty TRUE:  MID(IF(p1="","",d&p1)&IF(p2="","",d&p2)...,LEN(d)+1,32767)
Private Function RuleTextJoin(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim pieces As New Collection, problem As String, k As Long, out As String
    Dim d As String, ign As String, ignoreEmpty As Boolean, tt() As FToken, cnt As Long, start As String

    If n < 3 Then
        problem = "needs a delimiter, ignore_empty and at least one text argument"
    Else
        d = TrimWs(args(1))
        If d = "" Then d = """"""
        cnt = Tokenize(d, tt)
        If MayReturnArray(tt, cnt) Then
            problem = "delimiter " & d & " may contain several values"
        ElseIf Not IsAtomic(d) Then
            d = "(" & d & ")"
        End If

        ign = UCase$(TrimWs(args(2)))
        If ign = "" Or ign = "FALSE" Or ign = "0" Then
            ignoreEmpty = False
        ElseIf ign = "TRUE" Or (ign Like "#*" And Not ign Like "*[!0-9.]*" And Val(ign) <> 0) Then
            ignoreEmpty = True
        Else
            problem = "ignore_empty (" & TrimWs(args(2)) & ") must be TRUE or FALSE written in the formula"
        End If
    End If
    If problem = "" Then problem = CollectPieces(args, 3, n, pieces)
    If problem <> "" Then
        AddReason "TEXTJOIN: " & problem
        RuleTextJoin = RebuildCall(name, args, n)
        Exit Function
    End If

    If ignoreEmpty Then
        ' empty literals contribute nothing at all
        For k = pieces.Count To 1 Step -1
            If pieces(k) = """""" Then pieces.Remove k
        Next
    End If

    If pieces.Count = 0 Then
        RuleTextJoin = """"""
    ElseIf pieces.Count = 1 Then
        out = pieces(1)
        If Left$(out, 1) <> """" Then out = out & "&"""""
        RuleTextJoin = out
    ElseIf d = """""" Then
        For k = 1 To pieces.Count                 ' empty delimiter: plain concatenation
            If k > 1 Then out = out & "&"
            out = out & pieces(k)
        Next
        RuleTextJoin = out
    ElseIf Not ignoreEmpty Then
        For k = 1 To pieces.Count
            If k > 1 Then out = out & "&" & d & "&"
            out = out & pieces(k)
        Next
        RuleTextJoin = out
    Else
        For k = 1 To pieces.Count
            If k > 1 Then out = out & "&"
            If IsKnownNonEmpty(pieces(k)) Then
                out = out & d & "&" & pieces(k)
            Else
                out = out & "IF(" & pieces(k) & "="""",""""," & d & "&" & pieces(k) & ")"
            End If
        Next
        If Left$(d, 1) = """" Then
            start = CStr(Len(Replace(Mid$(d, 2, Len(d) - 2), """""", """")) + 1)
        Else
            start = "LEN(" & d & ")+1"
        End If
        RuleTextJoin = "MID(" & out & "," & start & ",32767)"
    End If
End Function

' MAXIFS/MINIFS -> AGGREGATE(14/15, 6, m/(ISNUMBER(m)*(cond1)*...), 1) in IFERROR(...,0).
' Dividing by FALSE gives #DIV/0!, which option 6 ignores, so only matching cells
' count; ISNUMBER skips blanks and text like MAXIFS does; no match gives 0 like
' MAXIFS. AGGREGATE evaluates the array itself, so no array formula is needed.
Private Function RuleMaxMinIfs(ByVal name As String, args() As String, ByVal n As Long, _
                               ByVal isMax As Boolean) As String
    Dim fn As String, m As String, factors As String, p As Long, problem As String
    Dim r As String, cond As String, crit As String

    fn = IIf(isMax, "MAXIFS", "MINIFS")
    If n < 3 Or (n Mod 2) = 0 Then
        problem = "needs a range and criteria_range/criteria pairs, found " & n & " argument(s)"
    ElseIf TrimWs(args(1)) = "" Then
        problem = "empty range argument"
    Else
        m = Operand(args(1))
        factors = "ISNUMBER(" & m & ")"
        For p = 1 To (n - 1) \ 2
            r = TrimWs(args(2 * p))
            crit = TrimWs(args(2 * p + 1))
            If r = "" Then
                problem = "empty criteria range"
            ElseIf Not SameShape(TrimWs(args(1)), r) Then
                problem = "ranges " & TrimWs(args(1)) & " and " & r & " have different sizes"
            Else
                cond = CriterionCondition(Operand(r), crit, problem)
            End If
            If problem <> "" Then Exit For
            factors = factors & "*" & cond
        Next
    End If
    If problem <> "" Then
        AddReason fn & ": " & problem
        RuleMaxMinIfs = RebuildCall(name, args, n)
        Exit Function
    End If
    If m_target = TARGET_2007 Then
        ' Excel 2007 has no AGGREGATE. MAX(IF(...)) gives 0 without a match, like
        ' MAXIFS, but must be entered as an array formula in a cell (names and
        ' rules evaluate arrays anyway).
        RuleMaxMinIfs = IIf(isMax, "MAX", "MIN") & "(IF(" & factors & "," & m & "))"
        If Not m_isArray Then m_needsArray = True
    Else
        RuleMaxMinIfs = "IFERROR(AGGREGATE(" & IIf(isMax, 14, 15) & ",6," & m & "/(" & factors & "),1),0)"
    End If
End Function

' Condition equivalent to a COUNTIFS-style criterion written in the formula.
' Criteria whose meaning is only known when the formula runs are refused.
Private Function CriterionCondition(ByVal r As String, ByVal crit As String, ByRef problem As String) As String
    Dim tt() As FToken, cnt As Long, s As String, op As String, v As String

    If crit = "" Then
        problem = "empty criterion"
        Exit Function
    End If
    cnt = Tokenize(crit, tt)
    If cnt <> 1 Then
        problem = "criterion " & crit & " is calculated; its comparison is only known when the formula runs"
        Exit Function
    End If
    Select Case tt(1).Kind
    Case TK_NUMBER
        CriterionCondition = "(" & r & "=" & crit & ")"
        Exit Function
    Case TK_BOOL
        CriterionCondition = "(" & r & "=" & UCase$(crit) & ")"
        Exit Function
    Case TK_STRING
        ' handled below
    Case TK_REF
        problem = "criterion comes from " & crit & "; its operator and wildcards are only known when the formula runs"
        Exit Function
    Case Else
        problem = "unsupported criterion " & crit
        Exit Function
    End Select

    s = Replace(Mid$(crit, 2, Len(crit) - 2), """""", """")
    If Left$(s, 2) = ">=" Or Left$(s, 2) = "<=" Or Left$(s, 2) = "<>" Then
        op = Left$(s, 2)
    ElseIf Left$(s, 1) = "=" Or Left$(s, 1) = ">" Or Left$(s, 1) = "<" Then
        op = Left$(s, 1)
    End If
    v = Mid$(s, Len(op) + 1)

    If op = "" Or op = "=" Or op = "<>" Then
        If op = "" Then op = "="
        If v Like "*[*?~]*" Then
            problem = "criterion " & crit & " contains wildcards (*, ?, ~)"
        ElseIf IsPlainNumber(v) Then
            CriterionCondition = "(" & r & op & v & ")"
        ElseIf UCase$(v) = "TRUE" Or UCase$(v) = "FALSE" Then
            CriterionCondition = "(" & r & op & UCase$(v) & ")"
        ElseIf v Like "*#*" Then
            problem = "criterion " & crit & " may be read as a date, time or number by Excel"
        Else
            CriterionCondition = "(" & r & op & """" & Replace(v, """", """""") & """)"
        End If
    Else
        If IsPlainNumber(v) Then
            ' COUNTIFS-style comparisons only consider numbers (text would compare as larger)
            CriterionCondition = "ISNUMBER(" & r & ")*(" & r & op & v & ")"
        Else
            problem = "criterion " & crit & " compares text or dates; only numeric comparisons are converted"
        End If
    End If
End Function

Private Function IsPlainNumber(ByVal v As String) As Boolean
    Dim t As String
    t = v
    If Left$(t, 1) = "-" Then t = Mid$(t, 2)
    If t = "" Or t = "." Then Exit Function
    If t Like "*[!0-9.]*" Then Exit Function
    IsPlainNumber = (Len(t) - Len(Replace(t, ".", "")) <= 1)
End Function

' False only when both are plain A1 references of provably different sizes.
Private Function SameShape(ByVal a As String, ByVal b As String) As Boolean
    Dim ra As RefInfo, rb As RefInfo, ta() As FToken, tb() As FToken
    SameShape = True
    If Tokenize(a, ta) <> 1 Or Tokenize(b, tb) <> 1 Then Exit Function
    If ta(1).Kind <> TK_REF Or tb(1).Kind <> TK_REF Then Exit Function
    ra = ParseRef(a)
    rb = ParseRef(b)
    Select Case ra.Kind
    Case REF_CELL, REF_AREA
        If rb.Kind = REF_CELL Or rb.Kind = REF_AREA Then
            SameShape = (ra.Row2 - ra.Row1 = rb.Row2 - rb.Row1) And (ra.Col2 - ra.Col1 = rb.Col2 - rb.Col1)
        ElseIf rb.Kind = REF_COLS Or rb.Kind = REF_ROWS Then
            SameShape = False
        End If
    Case REF_COLS
        If rb.Kind = REF_COLS Then
            SameShape = (ra.Col2 - ra.Col1 = rb.Col2 - rb.Col1)
        ElseIf rb.Kind <> REF_NAME And rb.Kind <> REF_TABLE And rb.Kind <> REF_OTHER Then
            SameShape = False
        End If
    Case REF_ROWS
        If rb.Kind = REF_ROWS Then
            SameShape = (ra.Row2 - ra.Row1 = rb.Row2 - rb.Row1)
        ElseIf rb.Kind <> REF_NAME And rb.Kind <> REF_TABLE And rb.Kind <> REF_OTHER Then
            SameShape = False
        End If
    End Select
End Function

' XLOOKUP(x, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
'   -> INDEX(return_array, MATCH(x, lookup_array, 0)), and with if_not_found
'   -> IF(ISNA(MATCH(...)), if_not_found, INDEX(...)). IF(ISNA()) rather than
' IFERROR, so that an error value in the found cell is returned as XLOOKUP does.
' Only exact (0) and wildcard (2) matching, searching from the first item, and
' plain single-row/column ranges of the same size.
Private Function RuleXLookup(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim problem As String, wildcard As Boolean, x As String, la As String, ra As String, nf As String
    Dim lr As Long, lc As Long, rr As Long, rc As Long, m As String, core As String

    If n < 3 Or n > 6 Then
        problem = "needs 3 to 6 arguments, found " & n
    Else
        problem = ModeProblem(args, n, 5, wildcard)
    End If
    If problem = "" Then
        nf = ""
        If n >= 4 Then nf = TrimWs(args(4))
        x = LookupValue(args(1), wildcard, (nf <> ""), problem)
    End If
    If problem = "" Then
        la = TrimWs(args(2))
        ra = TrimWs(args(3))
        problem = VectorShape("lookup_array", la, lr, lc)
        If problem = "" Then problem = VectorShape("return_array", ra, rr, rc)
    End If
    If problem = "" Then
        If lc = 1 Then                      ' a column (or a single cell)
            If rc <> 1 Then
                problem = "return_array " & ra & " has several columns; XLOOKUP would return several values"
            ElseIf lr > 0 And rr > 0 And lr <> rr Then
                problem = "lookup_array " & la & " and return_array " & ra & " have different sizes"
            End If
        ElseIf lr = 1 Then                  ' a row
            If rr <> 1 Then
                problem = "return_array " & ra & " has several rows; XLOOKUP would return several values"
            ElseIf lc <> rc Then
                problem = "lookup_array " & la & " and return_array " & ra & " have different sizes"
            End If
        Else
            problem = "lookup_array " & la & " is not a single row or column"
        End If
    End If
    If problem <> "" Then
        AddReason "XLOOKUP: " & problem
        RuleXLookup = RebuildCall(name, args, n)
        Exit Function
    End If

    m = "MATCH(" & x & "," & la & ",0)"
    core = "INDEX(" & ra & "," & m & ")"
    If nf = "" Then
        RuleXLookup = core
    Else
        RuleXLookup = "IF(ISNA(" & m & ")," & nf & "," & core & ")"
    End If
End Function

' XMATCH(x, lookup_array, [match_mode], [search_mode]) -> MATCH(x, lookup_array, 0)
Private Function RuleXMatch(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim problem As String, wildcard As Boolean, x As String, la As String, lr As Long, lc As Long

    If n < 2 Or n > 4 Then
        problem = "needs 2 to 4 arguments, found " & n
    Else
        problem = ModeProblem(args, n, 3, wildcard)
    End If
    If problem = "" Then x = LookupValue(args(1), wildcard, False, problem)
    If problem = "" Then
        la = TrimWs(args(2))
        problem = VectorShape("lookup_array", la, lr, lc)
        If problem = "" And lr <> 1 And lc <> 1 Then problem = "lookup_array " & la & " is not a single row or column"
    End If
    If problem <> "" Then
        AddReason "XMATCH: " & problem
        RuleXMatch = RebuildCall(name, args, n)
        Exit Function
    End If
    RuleXMatch = "MATCH(" & x & "," & la & ",0)"
End Function

' SINGLE(x) is how files store the implicit intersection operator @x. Excel 2016
' intersects implicitly wherever a single value is expected, so @ can be dropped
' for single values, and outside any function in a normal (non-array) formula.
' Inside a function that accepts ranges (SUM(@A1:A9)) dropping it would change
' the result.
Private Function RuleSingle(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim x As String, tt() As FToken, cnt As Long, r As RefInfo, ok As Boolean

    If n = 1 Then
        x = TrimWs(args(1))
        cnt = Tokenize(x, tt)
        If cnt = 1 Then
            Select Case tt(1).Kind
            Case TK_NUMBER, TK_STRING, TK_BOOL, TK_ERROR
                ok = True
            Case TK_REF
                r = ParseRef(x)
                ok = (r.Kind = REF_CELL) Or _
                     (r.Kind = REF_TABLE And (InStr(1, x, "#This Row", vbTextCompare) > 0 Or InStr(x, "[@") > 0))
            End Select
        End If
        If Not ok Then ok = (m_callDepth = 0 And Not m_isArray And x <> "")
    End If
    If Not ok Then
        If n <> 1 Then
            AddReason "SINGLE (@): needs one argument, found " & n
        Else
            AddReason "@" & x & ": in this position, Excel 2016 would use all values of " & x & _
                      " instead of the one in the formula's row or column"
        End If
        RuleSingle = RebuildCall(name, args, n)
        Exit Function
    End If
    RuleSingle = x
End Function

' ---------------------------------------------------------------------------
' Excel 2007: functions that came with Excel 2010 and Excel 2013

Private Function IsHandled2007(ByVal base As String) As Boolean
    IsHandled2007 = (Renamed2010(base) <> "" Or InStr(RULES_2007, "|" & base & "|") > 0)
End Function

' The Excel 2007 name of a function that Excel 2010 only renamed, or "".
Private Function Renamed2010(ByVal base As String) As String
    Dim p As Long, q As Long
    p = InStr(RENAMED_2010, "|" & base & "=")
    If p = 0 Then Exit Function
    p = p + Len(base) + 2
    q = InStr(p, RENAMED_2010, "|")
    Renamed2010 = Mid$(RENAMED_2010, p, q - p)
End Function

Private Function Rule2007(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim base As String, problem As String, out As String, k As Long, terms As String
    Dim a1 As String, a2 As String, a3 As String, x As String, s As String, w As String

    base = BaseName(name)
    If Renamed2010(base) <> "" Then
        Rule2007 = RebuildCall(Renamed2010(base), args, n)
        Exit Function
    End If
    If n >= 1 Then a1 = TrimWs(args(1))
    If n >= 2 Then a2 = TrimWs(args(2))
    If n >= 3 Then a3 = TrimWs(args(3))
    x = Operand(a1)

    Select Case base
    Case "NORM.S.DIST"                    ' (z, cumulative)
        problem = ArgCount(n, 2, 2)
        If problem = "" Then
            Select Case LiteralBool(a2)
            Case 1: out = "NORMSDIST(" & a1 & ")"
            Case 0: out = "EXP(-(" & x & "^2)/2)/SQRT(2*PI())"
            Case Else: problem = CumulativeProblem()
            End Select
        End If
    Case "LOGNORM.DIST"                   ' (x, mean, sd, cumulative)
        problem = ArgCount(n, 4, 4)
        If problem = "" Then
            If LiteralBool(args(4)) = 1 Then
                out = "LOGNORMDIST(" & a1 & "," & a2 & "," & a3 & ")"
            Else
                problem = OnlyCumulative(True)
            End If
        End If
    Case "T.DIST.2T"                      ' (x, df)
        problem = ArgCount(n, 2, 2)
        out = "TDIST(" & a1 & "," & a2 & ",2)"
    Case "T.DIST.RT"                      ' (x, df): right tail, also for negative x
        problem = ArgCount(n, 2, 2)
        If problem = "" Then problem = Repeated(a1)
        out = "IF(" & x & "<0,1-TDIST(-" & x & "," & a2 & ",1),TDIST(" & x & "," & a2 & ",1))"
    Case "T.DIST"                         ' (x, df, cumulative): left tail
        problem = ArgCount(n, 3, 3)
        If problem = "" Then problem = Repeated(a1)
        If problem = "" And LiteralBool(a3) <> 1 Then problem = OnlyCumulative(True)
        out = "IF(" & x & "<0,TDIST(-" & x & "," & a2 & ",1),1-TDIST(" & x & "," & a2 & ",1))"
    Case "T.INV"                          ' (p, df): left-tailed inverse
        problem = ArgCount(n, 2, 2)
        If problem = "" Then problem = Repeated(a1)
        out = "IF(" & x & "<0.5,-TINV(2*" & x & "," & a2 & "),TINV(2*(1-" & x & ")," & a2 & "))"
    Case "CHISQ.DIST"                     ' (x, df, cumulative): left tail
        problem = ArgCount(n, 3, 3)
        If problem = "" And LiteralBool(a3) <> 1 Then problem = OnlyCumulative(True)
        out = "1-CHIDIST(" & a1 & "," & a2 & ")"
    Case "CHISQ.INV"                      ' (p, df): left-tailed inverse
        problem = ArgCount(n, 2, 2)
        out = "CHIINV(1-" & x & "," & a2 & ")"
    Case "F.DIST"                         ' (x, df1, df2, cumulative): left tail
        problem = ArgCount(n, 4, 4)
        If problem = "" Then If LiteralBool(args(4)) <> 1 Then problem = OnlyCumulative(True)
        out = "1-FDIST(" & a1 & "," & a2 & "," & a3 & ")"
    Case "F.INV"                          ' (p, df1, df2): left-tailed inverse
        problem = ArgCount(n, 3, 3)
        out = "FINV(1-" & x & "," & a2 & "," & a3 & ")"
    Case "HYPGEOM.DIST"                   ' (s, n, M, N, cumulative)
        problem = ArgCount(n, 5, 5)
        If problem = "" Then If LiteralBool(args(5)) <> 0 Then problem = OnlyCumulative(False)
        If problem = "" Then out = "HYPGEOMDIST(" & a1 & "," & a2 & "," & a3 & "," & TrimWs(args(4)) & ")"
    Case "BETA.DIST"                      ' (x, a, b, cumulative, [A], [B])
        problem = ArgCount(n, 4, 6)
        If problem = "" Then If LiteralBool(args(4)) <> 1 Then problem = OnlyCumulative(True)
        If problem = "" Then
            out = "BETADIST(" & a1 & "," & a2 & "," & a3
            For k = 5 To n
                out = out & "," & TrimWs(args(k))
            Next
            out = out & ")"
        End If
    Case "NEGBINOM.DIST"                  ' (f, s, p, cumulative)
        problem = ArgCount(n, 4, 4)
        If problem = "" Then If LiteralBool(args(4)) <> 0 Then problem = OnlyCumulative(False)
        out = "NEGBINOMDIST(" & a1 & "," & a2 & "," & a3 & ")"
    Case "RANK.AVG"                       ' (x, ref, [order]): ties get their average rank
        problem = ArgCount(n, 2, 3)
        If problem = "" Then problem = Repeated(a1)
        out = "RANK(" & a1 & "," & a2 & IIf(n = 3, "," & a3, "") & ")+(COUNTIF(" & a2 & "," & a1 & ")-1)/2"
    Case "CONFIDENCE.T"                   ' (alpha, sd, size)
        problem = ArgCount(n, 3, 3)
        If problem = "" Then problem = Repeated(a3)
        out = "TINV(" & a1 & "," & Operand(a3) & "-1)*" & Operand(a2) & "/SQRT(" & a3 & ")"
    Case "NETWORKDAYS.INTL", "WORKDAY.INTL"   ' (start, end/days, [weekend], [holidays])
        problem = ArgCount(n, 2, 4)
        If n >= 3 Then w = UCase$(a3)
        If problem = "" And Not (w = "" Or w = "1" Or w = """0000011""") Then
            problem = "weekend " & a3 & " is not Saturday and Sunday; Excel 2007 only knows that weekend"
        End If
        out = Replace(base, ".INTL", "") & "(" & a1 & "," & a2
        If n = 4 Then out = out & "," & TrimWs(args(4))      ' (IIf would read args(4) in any case)
        out = out & ")"
    Case "CEILING.PRECISE", "ISO.CEILING", "CEILING.MATH", "FLOOR.PRECISE", "FLOOR.MATH"
        ' (number, [significance], [mode]): rounded up (or down) to a multiple of |significance|
        problem = ArgCount(n, 1, IIf(Right$(base, 5) = ".MATH", 3, 2))
        If problem = "" And n = 3 Then
            If LiteralBool(a3) <> 0 Then problem = "a mode other than 0 is not converted"
        End If
        s = a2
        If Left$(s, 1) = "-" Then s = Mid$(s, 2)
        If problem = "" And s <> "" And Not IsPlainNumber(s) Then
            problem = "the significance " & a2 & " is not a number written in the formula"
        End If
        If problem = "" Then
            If s = "" Or s = "1" Then
                out = IIf(Left$(base, 5) = "FLOOR", "INT(" & a1 & ")", "-INT(-" & x & ")")
            ElseIf Val(s) = 0 Then
                out = "0"
            ElseIf Left$(base, 5) = "FLOOR" Then
                out = "INT(" & x & "/" & s & ")*" & s
            Else
                out = "-INT(-" & x & "/" & s & ")*" & s
            End If
        End If
    Case "IFNA"                           ' (value, value_if_na)
        problem = ArgCount(n, 2, 2)
        If problem = "" Then problem = Repeated(a1)
        out = "IF(ISNA(" & a1 & ")," & a2 & "," & a1 & ")"
    Case "XOR"                            ' (logical1, ...)
        If n < 1 Then problem = ArgCount(n, 1, 254)
        For k = 1 To n
            If problem = "" Then
                If MayReturnArrayText(TrimWs(args(k))) Then
                    problem = "argument " & TrimWs(args(k)) & " may contain several values; only single values are converted"
                End If
            End If
            ' N(): TRUE/FALSE as 1/0 (FALSE<>0 would be TRUE: a logical never equals a number)
            terms = terms & IIf(k > 1, "+", "") & "(N(" & TrimWs(args(k)) & ")<>0)"
        Next
        out = "MOD(" & terms & ",2)=1"
    Case "DAYS"                           ' (end, start): whole days between the dates
        problem = ArgCount(n, 2, 2)
        out = "INT(" & a1 & ")-INT(" & a2 & ")"
    Case "ISOWEEKNUM"                     ' (date)
        problem = ArgCount(n, 1, 1)
        If problem = "" Then problem = Repeated(a1)
        out = "INT((" & x & "-DATE(YEAR(" & x & "-WEEKDAY(" & x & "-1)+4),1,3)+WEEKDAY(DATE(YEAR(" & _
              x & "-WEEKDAY(" & x & "-1)+4),1,3))+5)/7)"
    Case "COT": problem = ArgCount(n, 1, 1): out = "1/TAN(" & a1 & ")"
    Case "CSC": problem = ArgCount(n, 1, 1): out = "1/SIN(" & a1 & ")"
    Case "SEC": problem = ArgCount(n, 1, 1): out = "1/COS(" & a1 & ")"
    Case "COTH": problem = ArgCount(n, 1, 1): out = "1/TANH(" & a1 & ")"
    Case "CSCH": problem = ArgCount(n, 1, 1): out = "1/SINH(" & a1 & ")"
    Case "SECH": problem = ArgCount(n, 1, 1): out = "1/COSH(" & a1 & ")"
    Case "ACOT": problem = ArgCount(n, 1, 1): out = "PI()/2-ATAN(" & a1 & ")"
    Case "ACOTH"
        problem = ArgCount(n, 1, 1)
        If problem = "" Then problem = Repeated(a1)
        out = "LN((" & x & "+1)/(" & x & "-1))/2"
    Case "GAUSS": problem = ArgCount(n, 1, 1): out = "NORMSDIST(" & a1 & ")-0.5"
    Case "PHI": problem = ArgCount(n, 1, 1): out = "EXP(-(" & x & "^2)/2)/SQRT(2*PI())"
    Case "PDURATION"                      ' (rate, pv, fv)
        problem = ArgCount(n, 3, 3)
        out = "(LN(" & a3 & ")-LN(" & a2 & "))/LN(1+" & x & ")"
    Case "RRI"                            ' (periods, pv, fv)
        problem = ArgCount(n, 3, 3)
        out = "(" & Operand(a3) & "/" & Operand(a2) & ")^(1/" & x & ")-1"
    Case "PERMUTATIONA"                   ' (number, chosen)
        problem = ArgCount(n, 2, 2)
        out = "INT(" & a1 & ")^INT(" & a2 & ")"
    Case Else
        problem = "no conversion"
    End Select

    If problem <> "" Then
        AddReason base & ": " & problem
        Rule2007 = RebuildCall(name, args, n)
    Else
        Rule2007 = out
    End If
End Function

Private Function ArgCount(ByVal n As Long, ByVal lo As Long, ByVal hi As Long) As String
    If n < lo Or n > hi Then
        If lo = hi Then
            ArgCount = "needs " & lo & " argument(s), found " & n
        Else
            ArgCount = "needs " & lo & " to " & hi & " arguments, found " & n
        End If
    End If
End Function

' An argument that the replacement repeats must not use random functions.
Private Function Repeated(ByVal arg As String) As String
    Dim tt() As FToken, cnt As Long, j As Long
    cnt = Tokenize(arg, tt)
    For j = 1 To cnt
        If tt(j).Kind = TK_FUNC Then
            If InStr(RANDOM_FUNCS, "|" & BaseName(tt(j).Text) & "|") > 0 Then
                Repeated = "the argument uses " & BaseName(tt(j).Text) & _
                           ", which would give a different value each time it is repeated"
                Exit Function
            End If
        End If
    Next
End Function

' 1 for TRUE (or a non-zero number), 0 for FALSE (or 0), -1 if not written in the formula.
Private Function LiteralBool(ByVal arg As String) As Long
    Dim t As String
    t = UCase$(TrimWs(arg))
    If t = "TRUE" Then
        LiteralBool = 1
    ElseIf t = "FALSE" Then
        LiteralBool = 0
    ElseIf IsPlainNumber(t) Then
        LiteralBool = IIf(Val(t) <> 0, 1, 0)
    Else
        LiteralBool = -1
    End If
End Function

Private Function CumulativeProblem() As String
    CumulativeProblem = "the argument cumulative must be TRUE or FALSE written in the formula"
End Function

Private Function OnlyCumulative(ByVal convertedIsTrue As Boolean) As String
    OnlyCumulative = "only cumulative " & IIf(convertedIsTrue, "TRUE", "FALSE") & _
                     " written in the formula has an Excel 2007 equivalent"
End Function

Private Function MayReturnArrayText(ByVal expr As String) As Boolean
    Dim tt() As FToken, cnt As Long
    cnt = Tokenize(expr, tt)
    MayReturnArrayText = MayReturnArray(tt, cnt)
End Function

' ---------------------------------------------------------------------------
' Portable rules: results independent of the computer's regional settings

' SUBSTITUTE(FIXED(x,n,TRUE),"." or ",",new). FIXED without thousands separators
' only contains digits, a sign and the decimal separator, so the "." or ","
' can only mean the decimal separator, which is the local one. MID(1/2,2,1) is
' the local decimal separator on every computer.
Private Function RuleSubstitute(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim fa() As String, fn As Long, old As String, nc As String, problem As String

    If n >= 3 Then
        old = TrimWs(args(2))
        If old = """.""" Or old = """,""" Then
            fn = CallArgs(args(1), "FIXED", fa)
            If fn = 3 Then
                nc = UCase$(TrimWs(fa(3)))
                If nc = "TRUE" Or (IsPlainNumber(nc) And Val(nc) <> 0) Then args(2) = "MID(1/2,2,1)"
            End If
            If args(2) <> "MID(1/2,2,1)" Then
                ' the same intent with conversions that cannot be repaired automatically
                problem = NumberToTextIssue(TrimWs(args(1)))
                If problem <> "" Then
                    AddWarning "SUBSTITUTE(...," & old & ",...) looks like a decimal separator fix, but " & problem & _
                               "; SUBSTITUTE(FIXED(x,2,TRUE),MID(1/2,2,1),""."") works on every computer"
                End If
            End If
        End If
    End If
    RuleSubstitute = RebuildCall(name, args, n)
End Function

' Why converting a number to text this way depends on the regional settings, or "".
Private Function NumberToTextIssue(ByVal t As String) As String
    Dim fa() As String, fn As Long, fmt As String, nc As String

    If Right$(t, 3) = "&""""" Or Left$(t, 3) = """""&" Then
        NumberToTextIssue = "&"""" writes numbers with the decimal separator of each computer"
        Exit Function
    End If
    fn = CallArgs(t, "FIXED", fa)
    If fn >= 1 Then
        If fn >= 3 Then nc = UCase$(TrimWs(fa(3)))
        If Not (nc = "TRUE" Or (IsPlainNumber(nc) And Val(nc) <> 0)) Then
            NumberToTextIssue = "FIXED without TRUE as third argument also adds thousands separators, " & _
                                "which differ between computers"
        End If
        Exit Function
    End If
    fn = CallArgs(t, "TEXT", fa)
    If fn = 2 Then
        fmt = TrimWs(fa(2))
        If Left$(fmt, 1) = """" And (InStr(fmt, "0") > 0 Or InStr(fmt, "#") > 0) Then
            NumberToTextIssue = "the number format " & fmt & " in TEXT is read with the separators of each computer"
        End If
        Exit Function
    End If
    If CallArgs(t, "DOLLAR", fa) >= 1 Then
        NumberToTextIssue = "DOLLAR uses the currency and separators of each computer"
    End If
End Function

' TEXT(value,"<date/time format>") -> YEAR(value)&"-"&TEXT(MONTH(value),"00")...
' The letters of a date format depend on the language of the regional settings
' (YYYY, AAAA, JJJJ, RRRR, ...); the language is guessed from them. "0" is the
' same in all languages, so TEXT(n,"00") is safe.
Private Function RuleText(ByVal name As String, args() As String, ByVal n As Long) As String
    Dim tt() As FToken, cnt As Long, fmt As String, canon As String, problem As String
    Dim v As String, parts() As String, k As Long, out As String, piece As String, lit As String
    Dim pieces As Long, onlyNumbers As Boolean

    RuleText = RebuildCall(name, args, n)
    If n <> 2 Then Exit Function
    fmt = TrimWs(args(2))
    cnt = Tokenize(fmt, tt)
    If cnt <> 1 Or tt(1).Kind <> TK_STRING Then Exit Function   ' format from a cell: unknown
    fmt = Replace(Mid$(fmt, 2, Len(fmt) - 2), """""", """")

    canon = DateFormatMeaning(fmt, problem)
    If problem <> "" Then
        AddWarning "TEXT format """ & fmt & """: " & problem
        Exit Function
    End If
    If canon = "" Then Exit Function                            ' not a date format

    v = TrimWs(args(1))
    cnt = Tokenize(v, tt)
    For k = 1 To cnt
        If tt(k).Kind = TK_FUNC Then
            If InStr(RANDOM_FUNCS, "|" & BaseName(tt(k).Text) & "|") > 0 Then
                AddWarning "TEXT format """ & fmt & """: the value uses " & BaseName(tt(k).Text) & _
                           ", which would differ between the date parts"
                Exit Function
            End If
        End If
    Next
    ' v is only used as a function argument, so it needs no parentheses
    parts = Split(canon, "|")
    onlyNumbers = True
    For k = 0 To UBound(parts)
        If Left$(parts(k), 2) = "L:" Then
            lit = lit & Mid$(parts(k), 3)
        Else
            If lit <> "" Then
                out = out & IIf(pieces > 0, "&", "") & """" & Replace(lit, """", """""") & """"
                pieces = pieces + 1
                onlyNumbers = False
                lit = ""
            End If
            Select Case parts(k)
            Case "Y4": piece = "YEAR(" & v & ")"
            Case "Y2": piece = "TEXT(MOD(YEAR(" & v & "),100),""00"")"
            Case "M1": piece = "MONTH(" & v & ")"
            Case "M2": piece = "TEXT(MONTH(" & v & "),""00"")"
            Case "D1": piece = "DAY(" & v & ")"
            Case "D2": piece = "TEXT(DAY(" & v & "),""00"")"
            Case "H1": piece = "HOUR(" & v & ")"
            Case "H2": piece = "TEXT(HOUR(" & v & "),""00"")"
            Case "N1": piece = "MINUTE(" & v & ")"
            Case "N2": piece = "TEXT(MINUTE(" & v & "),""00"")"
            Case "S1": piece = "SECOND(" & v & ")"
            Case "S2": piece = "TEXT(SECOND(" & v & "),""00"")"
            End Select
            If Left$(piece, 5) = "TEXT(" Then onlyNumbers = False
            out = out & IIf(pieces > 0, "&", "") & piece
            pieces = pieces + 1
        End If
    Next
    If lit <> "" Then
        out = out & IIf(pieces > 0, "&", "") & """" & Replace(lit, """", """""") & """"
        pieces = pieces + 1
        onlyNumbers = False
    End If
    If onlyNumbers And pieces = 1 Then out = out & "&"""""    ' TEXT always returns text
    RuleText = out
End Function

' Meaning of a date/time format as "|"-separated parts: Y4 Y2 M1 M2 D1 D2 H1 H2
' N1 N2 (minutes) S1 S2, or L:<literal text>. Returns "" for formats that are
' not (supported) date formats; problem is set when the format is a date format
' that cannot be converted.
Private Function DateFormatMeaning(ByVal fmt As String, ByRef problem As String) As String
    Dim runs As New Collection, i As Long, ch As String, j As Long, hasCode As Boolean
    Dim locs() As String, k As Long, meaning As String, found As String, foundLocs As String
    Dim namesSeen As Boolean

    ' split into code runs ("C:<letter><count>") and literals ("L:<text>")
    i = 1
    Do While i <= Len(fmt)
        ch = Mid$(fmt, i, 1)
        If ch = """" Then
            j = InStr(i + 1, fmt, """")
            If j = 0 Then Exit Function
            runs.Add "L:" & Mid$(fmt, i + 1, j - i - 1)
            i = j + 1
        ElseIf ch = "\" Then
            runs.Add "L:" & Mid$(fmt, i + 1, 1)
            i = i + 2
        ElseIf UCase$(Mid$(fmt, i, 5)) = "AM/PM" Or UCase$(Mid$(fmt, i, 3)) = "A/P" Then
            Exit Function                                   ' 12-hour clock: not converted
        ElseIf InStr("0#?@%;[_*", ch) > 0 Then
            Exit Function                                   ' number, text or bracketed format
        ElseIf UCase$(ch) <> LCase$(ch) Then
            j = i
            Do While j <= Len(fmt)
                If LCase$(Mid$(fmt, j, 1)) <> LCase$(ch) Then Exit Do
                j = j + 1
            Loop
            runs.Add "C:" & LCase$(ch) & (j - i)
            hasCode = True
            i = j
        Else
            runs.Add "L:" & ch
            i = i + 1
        End If
    Loop
    If Not hasCode Then Exit Function

    locs = Split(DateCodes(), "|")
    For k = 0 To UBound(locs)
        meaning = ReadDateFormat(runs, Mid$(locs(k), InStr(locs(k), ":") + 1), namesSeen)
        If meaning <> "" Then
            If found = "" Then
                found = meaning
                foundLocs = Left$(locs(k), InStr(locs(k), ":") - 1)
            ElseIf meaning <> found Then
                problem = "means different dates in different languages (e.g. " & foundLocs & " and " & _
                          Left$(locs(k), InStr(locs(k), ":") - 1) & "); convert it by hand"
                Exit Function
            End If
        End If
    Next
    If found = "" Then Exit Function
    If namesSeen Then
        problem = "month or weekday names are shown in the language of each computer"
        Exit Function
    End If
    DateFormatMeaning = found
End Function

' Reads code runs with one language's letters; "" if a letter is not a code there.
Private Function ReadDateFormat(ByVal runs As Collection, ByVal codes As String, ByRef namesSeen As Boolean) As String
    Dim roles() As String, cnts() As Long, n As Long, k As Long, r As Variant, letter As String
    Dim p As Long, out As String, part As String, prevCode As Long, nextCode As Long

    ReDim roles(0 To runs.Count)       ' roles(0) = "": "no code" (VBA's And does not short-circuit)
    ReDim cnts(0 To runs.Count)
    For Each r In runs
        n = n + 1
        If Left$(r, 2) = "C:" Then
            letter = Mid$(r, 3, 1)
            cnts(n) = CLng(Mid$(r, 4))
            p = InStr("," & codes, "," & letter & "=")
            If p = 0 Then Exit Function
            roles(n) = Mid$(codes, p + 2, 1)
        End If
    Next

    n = 0
    For Each r In runs
        n = n + 1
        If roles(n) = "" Then
            part = r
        Else
            Select Case roles(n)
            Case "Y"
                part = IIf(cnts(n) <= 2, "Y2", "Y4")
            Case "M"
                ' m right after hours or right before seconds means minutes
                prevCode = 0: nextCode = 0
                For k = n - 1 To 1 Step -1
                    If roles(k) <> "" Then prevCode = k: Exit For
                Next
                For k = n + 1 To runs.Count
                    If roles(k) <> "" Then nextCode = k: Exit For
                Next
                If cnts(n) <= 2 And ((prevCode > 0 And roles(prevCode) = "H") Or _
                                     (nextCode > 0 And roles(nextCode) = "S")) Then
                    part = "N" & cnts(n)
                ElseIf cnts(n) <= 2 Then
                    part = "M" & cnts(n)
                Else
                    part = "MN": namesSeen = True
                End If
            Case "D"
                If cnts(n) <= 2 Then part = "D" & cnts(n) Else part = "DN": namesSeen = True
            Case "H", "S"
                part = roles(n) & IIf(cnts(n) >= 2, 2, 1)
            End Select
        End If
        If out <> "" Then out = out & "|"
        out = out & part
    Next
    ReadDateFormat = out
End Function

' Date/time letter codes by language of the regional settings:
' letter=role (Y year, M month or minute, D day, H hour, S second).
Private Function DateCodes() As String
    DateCodes = "English:y=Y,m=M,d=D,h=H,s=S|Czech/Slovak/Polish:r=Y,m=M,d=D,h=H,s=S|" & _
        "Swedish/Norwegian/Danish:" & ChrW(229) & "=Y,m=M,d=D,t=H,h=H,s=S|German:j=Y,m=M,t=D,h=H,s=S|" & _
        "Dutch:j=Y,m=M,d=D,u=H,s=S|French:a=Y,m=M,j=D,h=H,s=S|Spanish/Portuguese:a=Y,m=M,d=D,h=H,s=S|" & _
        "Italian:a=Y,m=M,g=D,h=H,s=S"
End Function

' If expr is exactly one call of fname, returns its argument count and the
' arguments in fa(); otherwise -1.
Private Function CallArgs(ByVal expr As String, ByVal fname As String, ByRef fa() As String) As Long
    Dim tt() As FToken, cnt As Long, j As Long, depth As Long, argStart As Long, n As Long

    CallArgs = -1
    expr = TrimWs(expr)
    cnt = Tokenize(expr, tt)
    If cnt < 3 Then Exit Function
    If tt(1).Kind <> TK_FUNC Or BaseName(tt(1).Text) <> fname Then Exit Function
    If MatchingClose(tt, 2, cnt) <> cnt Then Exit Function
    argStart = 3
    For j = 3 To cnt
        If j = cnt Or (tt(j).Kind = TK_SEP And depth = 0) Then
            n = n + 1
            ReDim Preserve fa(1 To n)
            fa(n) = JoinTokens(tt, argStart, j - 1)
            argStart = j + 1
        ElseIf tt(j).Kind = TK_OPEN Then
            depth = depth + 1
        ElseIf tt(j).Kind = TK_CLOSE Then
            depth = depth - 1
        End If
    Next
    CallArgs = n
End Function

' Checks match_mode (args(mmIdx)) and search_mode (args(mmIdx + 1)) of XLOOKUP/XMATCH.
Private Function ModeProblem(args() As String, ByVal n As Long, ByVal mmIdx As Long, _
                             ByRef wildcard As Boolean) As String
    Dim mm As String, sm As String
    If n >= mmIdx Then mm = TrimWs(args(mmIdx))
    If n >= mmIdx + 1 Then sm = TrimWs(args(mmIdx + 1))
    wildcard = False
    Select Case mm
    Case "", "0"
    Case "2"
        wildcard = True
    Case "-1", "1"
        ModeProblem = "match_mode " & mm & " (exact match or next " & IIf(mm = "1", "larger", "smaller") & _
                      " item) is not converted; MATCH would need sorted data"
    Case Else
        ModeProblem = "match_mode " & mm & " is only known when the formula runs"
    End Select
    If ModeProblem <> "" Then Exit Function
    Select Case sm
    Case "", "1"
    Case "-1"
        ModeProblem = "search_mode -1 (last match) is not converted"
    Case "2", "-2"
        ModeProblem = "search_mode " & sm & " (binary search) is not converted"
    Case Else
        ModeProblem = "search_mode " & sm & " is only known when the formula runs"
    End Select
End Function

' The lookup value as a MATCH argument. MATCH(...,0) treats *, ? and ~ as
' wildcards, XLOOKUP's exact match does not: they are escaped in text written
' in the formula. repeated = the value appears twice in the result.
Private Function LookupValue(ByVal arg As String, ByVal wildcard As Boolean, ByVal repeated As Boolean, _
                             ByRef problem As String) As String
    Dim x As String, tt() As FToken, cnt As Long, j As Long, s As String

    x = TrimWs(arg)
    If x = "" Then
        problem = "empty lookup value"
        Exit Function
    End If
    cnt = Tokenize(x, tt)
    If MayReturnArray(tt, cnt) Then
        problem = "lookup value " & x & " may contain several values; the result would spill into several cells"
        Exit Function
    End If
    If repeated Then
        For j = 1 To cnt
            If tt(j).Kind = TK_FUNC Then
                If InStr(RANDOM_FUNCS, "|" & BaseName(tt(j).Text) & "|") > 0 Then
                    problem = "lookup value uses " & BaseName(tt(j).Text) & ", which would differ between the two MATCHes"
                    Exit Function
                End If
            End If
        Next
    End If
    If Not wildcard And cnt = 1 And tt(1).Kind = TK_STRING Then
        s = Mid$(x, 2, Len(x) - 2)
        s = Replace(s, "~", "~~")
        s = Replace(s, "*", "~*")
        s = Replace(s, "?", "~?")
        x = """" & s & """"
    End If
    LookupValue = x
End Function

' Size of a plain range argument (rows/cols; -1 = unknown, for table columns).
' Returns "" or the reason why the argument cannot be used.
Private Function VectorShape(ByVal role As String, ByVal t As String, ByRef rows As Long, ByRef cols As Long) As String
    Dim tt() As FToken, cnt As Long, r As RefInfo, br As String

    If t = "" Then
        VectorShape = "empty " & role
        Exit Function
    End If
    cnt = Tokenize(t, tt)
    If cnt <> 1 Or tt(1).Kind <> TK_REF Then
        VectorShape = role & " " & t & " is calculated; only plain ranges are converted"
        Exit Function
    End If
    r = ParseRef(t)
    Select Case r.Kind
    Case REF_CELL, REF_AREA
        rows = r.Row2 - r.Row1 + 1
        cols = r.Col2 - r.Col1 + 1
    Case REF_COLS
        rows = MAX_ROWS
        cols = r.Col2 - r.Col1 + 1
    Case REF_ROWS
        rows = r.Row2 - r.Row1 + 1
        cols = MAX_COLS
    Case REF_TABLE
        br = Mid$(t, InStr(t, "["))
        If br Like "[[]*]" And InStr(2, br, "[") = 0 And Mid$(br, 2, 1) <> "#" Then
            rows = -1                      ' one column of a table
            cols = 1
        Else
            VectorShape = role & " " & t & " may span several columns; only single table columns are converted"
        End If
    Case REF_NAME
        VectorShape = role & " " & t & " is a defined name; its size is unknown"
    Case Else
        VectorShape = "unsupported " & role & " " & t
    End Select
End Function

' Expression safe to use as an operand: wrapped in parentheses unless atomic.
Private Function Operand(ByVal expr As String) As String
    Operand = TrimWs(expr)
    If Not IsAtomic(Operand) Then Operand = "(" & Operand & ")"
End Function

' ---------------------------------------------------------------------------
' Long array formulas

' Range.FormulaArray accepts at most 255 characters, counted in the formula's
' R1C1 form, which is longer than the A1 text (A1 -> R[-13]C[-2]). Formulas it
' refuses are entered as a bare placeholder name ("=xdph_1_"), which is then
' replaced (Range.Replace, plain A1 text) by the formula, split into pieces of
' at most 255 characters. Pieces are whole function arguments, so every
' intermediate formula is valid. ph(k) is replaced by rep(k), in order k = 1..n.
' Returns n, or -1 if the formula cannot be split.
Public Function PlanArrayEntry(ByVal formula As String, ByRef first As String, _
                               ByRef ph() As String, ByRef rep() As String) As Long
    Dim k As Long, body As String
    first = formula
    If InStr(1, formula, PLACEHOLDER_STEM, vbTextCompare) > 0 Or Left$(formula, 1) <> "=" Then
        PlanArrayEntry = -1
        Exit Function
    End If
    m_phCount = 1
    ReDim m_ph(1 To 16)
    ReDim m_rep(1 To 16)
    m_ph(1) = PLACEHOLDER_STEM & "1_"
    On Error GoTo CannotSplit
    body = Outline(Mid$(formula, 2), ARRAY_FORMULA_LIMIT)
    m_rep(1) = body
    first = "=" & m_ph(1)
    On Error GoTo 0
    ReDim ph(1 To m_phCount)
    ReDim rep(1 To m_phCount)
    For k = 1 To m_phCount
        ph(k) = m_ph(k)
        rep(k) = m_rep(k)
    Next
    PlanArrayEntry = m_phCount
    Exit Function
CannotSplit:
    first = formula
    PlanArrayEntry = -1
End Function

' Shortens text to maxLen by moving its longest function argument (or
' parenthesized expression) out into a placeholder, repeatedly.
Private Function Outline(ByVal text As String, ByVal maxLen As Long) As String
    Dim tt() As FToken, cnt As Long, i As Long, j As Long, closeIdx As Long, depth As Long, argStart As Long
    Dim bestA As Long, bestB As Long, bestLen As Long, L As Long, k As Long, piece As String, inner As String

    Do While Len(text) > maxLen
        cnt = Tokenize(text, tt)
        bestLen = 0
        For i = 1 To cnt
            If tt(i).Kind = TK_OPEN Then
                closeIdx = MatchingClose(tt, i, cnt)
                argStart = i + 1
                depth = 0
                For j = i + 1 To closeIdx
                    If j = closeIdx Or (tt(j).Kind = TK_SEP And depth = 0) Then
                        If j - 1 >= argStart Then
                            ' a piece must not contain an earlier placeholder: that one is
                            ' replaced first and has to be in the formula at that moment
                            piece = JoinTokens(tt, argStart, j - 1)
                            L = Len(piece)
                            If L > bestLen And InStr(1, piece, PLACEHOLDER_STEM, vbTextCompare) = 0 Then
                                bestLen = L
                                bestA = argStart
                                bestB = j - 1
                            End If
                        End If
                        argStart = j + 1
                    ElseIf tt(j).Kind = TK_OPEN Then
                        depth = depth + 1
                    ElseIf tt(j).Kind = TK_CLOSE Then
                        depth = depth - 1
                    End If
                Next
            End If
        Next
        If bestLen <= Len(PLACEHOLDER_STEM) + 4 Then
            Err.Raise ERR_PARSE, "Outline", "formula cannot be split for array entry"
        End If

        k = m_phCount + 1
        m_phCount = k
        If k > UBound(m_ph) Then
            ReDim Preserve m_ph(1 To 2 * k)
            ReDim Preserve m_rep(1 To 2 * k)
        End If
        m_ph(k) = PLACEHOLDER_STEM & k & "_"
        piece = JoinTokens(tt, bestA, bestB)
        text = JoinTokens(tt, 1, bestA - 1) & m_ph(k) & JoinTokens(tt, bestB + 1, cnt)
        inner = Outline(piece, ARRAY_FORMULA_LIMIT)    ' may add later placeholders
        m_rep(k) = inner
    Loop
    Outline = text
End Function

' Turns arguments first..n into "&"-ready pieces, expanding ranges cell by cell.
' Returns "" on success, otherwise the reason why the arguments cannot be expanded.
Private Function CollectPieces(args() As String, ByVal first As Long, ByVal n As Long, _
                               ByVal pieces As Collection) As String
    Dim k As Long, t As String, tt() As FToken, cnt As Long
    Dim problem As String, r As RefInfo, cell As Variant

    For k = first To n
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
    CollectPieces = problem
End Function

' ---------------------------------------------------------------------------
' Helpers

' A literal piece that can never be empty text (number, TRUE/FALSE, non-empty string).
Private Function IsKnownNonEmpty(ByVal piece As String) As Boolean
    Dim tt() As FToken, cnt As Long
    cnt = Tokenize(piece, tt)
    If cnt <> 1 Then Exit Function
    Select Case tt(1).Kind
    Case TK_NUMBER, TK_BOOL
        IsKnownNonEmpty = True
    Case TK_STRING
        IsKnownNonEmpty = (piece <> """""")
    End Select
End Function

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

' Adds a reason for every function in body that Excel 2016 lacks and that has
' no rule here (failed rules already explain themselves), and for spill
' references (A1#).
Private Sub ReportUnsupported(ByVal body As String)
    Dim tt() As FToken, cnt As Long, j As Long, base As String

    cnt = Tokenize(body, tt)
    For j = 1 To cnt
        If tt(j).Kind = TK_FUNC Then
            base = BaseName(tt(j).Text)
            If InStr(HANDLED, "|" & base & "|") = 0 Then
                If InStr(UNSUPPORTED, "|" & base & "|") > 0 Or HasFuturePrefix(tt(j).Text) Then
                    AddReason base & ": " & Explanation(base)
                ElseIf m_target = TARGET_2007 And Not IsHandled2007(base) Then
                    If InStr(NEW_IN_2010, "|" & base & "|") > 0 Then
                        AddReason base & ": came with Excel 2010; Excel 2007 does not have it, and there is no automatic conversion"
                    ElseIf InStr(NEW_IN_2013, "|" & base & "|") > 0 Then
                        AddReason base & ": came with Excel 2013; Excel 2007 does not have it, and there is no automatic conversion"
                    End If
                End If
            End If
        ElseIf tt(j).Kind = TK_REF Then
            If Right$(tt(j).Text, 1) = "#" Then
                AddReason tt(j).Text & ": refers to a spilled range; " & TargetExcel() & " has no spilling"
            End If
        End If
    Next
End Sub

' The target in messages: "Excel 2016" or "Excel 2007".
Private Function TargetExcel() As String
    If m_target = TARGET_2007 Then TargetExcel = "Excel 2007" Else TargetExcel = "Excel 2016"
End Function

' Why a function is not converted.
Private Function Explanation(ByVal base As String) As String
    Dim key As String
    key = "|" & base & "|"
    If InStr(SPILLERS, key) > 0 Then
        Explanation = "returns several values that spill into neighbouring cells; " & _
                      TargetExcel() & " cannot spill, so this must be rebuilt by hand"
    ElseIf base = "ANCHORARRAY" Then
        Explanation = "refers to a spilled range (A1#); " & TargetExcel() & " has no spilling"
    ElseIf base = "LET" Then
        Explanation = "names defined inside a formula are not converted yet"
    ElseIf InStr(LAMBDAS, key) > 0 Then
        Explanation = "LAMBDA functions have no equivalent in " & TargetExcel()
    ElseIf InStr(ONLINE, key) > 0 Then
        Explanation = "needs an online service or data type that " & TargetExcel() & " does not have"
    ElseIf Left$(base, 5) = "REGEX" Then
        Explanation = "regular expressions are not available in " & TargetExcel() & " formulas"
    Else
        Explanation = "not available in " & TargetExcel() & "; no automatic conversion"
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

Private Sub AddWarning(ByVal msg As String)
    Dim v As Variant
    For Each v In m_warnings
        If v = msg Then Exit Sub
    Next
    m_warnings.Add msg
End Sub

Private Function JoinReasons() As String
    Dim v As Variant, s As String
    For Each v In m_reasons
        If s <> "" Then s = s & "; "
        s = s & v
    Next
    JoinReasons = s
End Function
