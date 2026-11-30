Attribute VB_Name = "FormulaLexer"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Splits a formula (English syntax, as returned by Range.Formula, without the
' leading "=") into tokens. Joining all token texts gives back the exact input,
' so formulas can be rewritten without disturbing the parts that do not change.
'
Option Explicit

Public Const TK_NUMBER As Long = 1
Public Const TK_STRING As Long = 2
Public Const TK_BOOL As Long = 3
Public Const TK_ERROR As Long = 4
Public Const TK_REF As Long = 5      ' cell/range reference, defined name or table reference
Public Const TK_FUNC As Long = 6     ' function name; always followed by TK_OPEN
Public Const TK_OPEN As Long = 7
Public Const TK_CLOSE As Long = 8
Public Const TK_SEP As Long = 9      ' comma between arguments (or union operator)
Public Const TK_OP As Long = 10
Public Const TK_SPACE As Long = 11
Public Const TK_ARRAY As Long = 12   ' array constant {...}

Public Const ERR_PARSE As Long = vbObjectError + 1001

Public Type FToken
    Kind As Long
    Text As String
End Type

Private m_count As Long

' Tokenizes body into toks(1..n) and returns n. Raises ERR_PARSE on malformed input.
Public Function Tokenize(ByVal body As String, ByRef toks() As FToken) As Long
    Dim n As Long, i As Long, j As Long, k As Long
    Dim c As String

    n = Len(body)
    ReDim toks(1 To 16)
    m_count = 0
    i = 1
    Do While i <= n
        c = Mid$(body, i, 1)
        Select Case c
        Case " ", vbTab, vbCr, vbLf
            j = i + 1
            Do While j <= n
                If Not IsWhite(Mid$(body, j, 1)) Then Exit Do
                j = j + 1
            Loop
            AddTok toks, TK_SPACE, Mid$(body, i, j - i)
        Case """"
            j = ScanQuoted(body, i, """")
            AddTok toks, TK_STRING, Mid$(body, i, j - i)
        Case "{"
            j = ScanArray(body, i)
            AddTok toks, TK_ARRAY, Mid$(body, i, j - i)
        Case "("
            j = i + 1
            AddTok toks, TK_OPEN, c
        Case ")"
            j = i + 1
            AddTok toks, TK_CLOSE, c
        Case ","
            j = i + 1
            AddTok toks, TK_SEP, c
        Case "#"
            k = ErrorLiteralLength(body, i)
            If k = 0 Then Fail "unknown error value at position " & i
            j = i + k
            AddTok toks, TK_ERROR, Mid$(body, i, k)
        Case "+", "-", "*", "/", "^", "&", "%", "=", ":", "@"
            j = i + 1
            AddTok toks, TK_OP, c
        Case "<"
            If Mid$(body, i + 1, 1) = "=" Or Mid$(body, i + 1, 1) = ">" Then j = i + 2 Else j = i + 1
            AddTok toks, TK_OP, Mid$(body, i, j - i)
        Case ">"
            If Mid$(body, i + 1, 1) = "=" Then j = i + 2 Else j = i + 1
            AddTok toks, TK_OP, Mid$(body, i, j - i)
        Case "'"
            ' quoted sheet name, e.g. 'My, sheet'!A1
            j = ScanQuoted(body, i, "'")
            If Mid$(body, j, 1) <> "!" Then Fail "quoted sheet name without '!' at position " & i
            j = ScanWord(body, j)
            AddWord toks, Mid$(body, i, j - i), (Mid$(body, j, 1) = "(")
        Case Else
            If IsDigit(c) Or (c = "." And IsDigit(Mid$(body, i + 1, 1))) Then
                j = ScanNumber(body, i)
                If Mid$(body, j, 1) = ":" Then
                    j = ScanWord(body, j)       ' row range such as 1:3
                    AddTok toks, TK_REF, Mid$(body, i, j - i)
                Else
                    AddTok toks, TK_NUMBER, Mid$(body, i, j - i)
                End If
            Else
                j = ScanWord(body, i)
                If j = i Then Fail "unexpected character '" & c & "' at position " & i
                AddWord toks, Mid$(body, i, j - i), (Mid$(body, j, 1) = "(")
            End If
        End Select
        i = j
    Loop
    Tokenize = m_count
End Function

' Concatenates the texts of toks(a..b).
Public Function JoinTokens(toks() As FToken, ByVal a As Long, ByVal b As Long) As String
    Dim i As Long, s As String
    For i = a To b
        s = s & toks(i).Text
    Next
    JoinTokens = s
End Function

' Index of the TK_CLOSE matching the TK_OPEN at openIdx. Raises ERR_PARSE if none.
Public Function MatchingClose(toks() As FToken, ByVal openIdx As Long, ByVal lastIdx As Long) As Long
    Dim j As Long, depth As Long
    For j = openIdx To lastIdx
        If toks(j).Kind = TK_OPEN Then
            depth = depth + 1
        ElseIf toks(j).Kind = TK_CLOSE Then
            depth = depth - 1
            If depth = 0 Then
                MatchingClose = j
                Exit Function
            End If
        End If
    Next
    Fail "unbalanced parentheses"
End Function

Public Function KindName(ByVal kind As Long) As String
    Select Case kind
    Case TK_NUMBER: KindName = "NUMBER"
    Case TK_STRING: KindName = "STRING"
    Case TK_BOOL: KindName = "BOOL"
    Case TK_ERROR: KindName = "ERROR"
    Case TK_REF: KindName = "REF"
    Case TK_FUNC: KindName = "FUNC"
    Case TK_OPEN: KindName = "OPEN"
    Case TK_CLOSE: KindName = "CLOSE"
    Case TK_SEP: KindName = "SEP"
    Case TK_OP: KindName = "OP"
    Case TK_SPACE: KindName = "SPACE"
    Case TK_ARRAY: KindName = "ARRAY"
    Case Else: KindName = "?"
    End Select
End Function

' ---------------------------------------------------------------------------

Private Sub AddWord(toks() As FToken, ByVal word As String, ByVal isCall As Boolean)
    Dim k As Long
    If isCall Then
        ' "A1:INDEX(" is a range whose end is a function call: split it
        k = InStrRev(word, ":")
        If k > InStrRev(word, "!") And k > 0 Then
            AddTok toks, TK_REF, Left$(word, k - 1)
            AddTok toks, TK_OP, ":"
            AddTok toks, TK_FUNC, Mid$(word, k + 1)
        Else
            AddTok toks, TK_FUNC, word
        End If
    ElseIf UCase$(word) = "TRUE" Or UCase$(word) = "FALSE" Then
        AddTok toks, TK_BOOL, word
    Else
        AddTok toks, TK_REF, word
    End If
End Sub

Private Sub AddTok(toks() As FToken, ByVal kind As Long, ByVal text As String)
    m_count = m_count + 1
    If m_count > UBound(toks) Then ReDim Preserve toks(1 To 2 * UBound(toks))
    toks(m_count).Kind = kind
    toks(m_count).Text = text
End Sub

' Returns the index just after the closing quote. Doubled quotes are escapes.
Private Function ScanQuoted(ByVal s As String, ByVal start As Long, ByVal q As String) As Long
    Dim j As Long
    j = start + 1
    Do
        If j > Len(s) Then Fail "unterminated quote starting at position " & start
        If Mid$(s, j, 1) = q Then
            If Mid$(s, j + 1, 1) = q Then
                j = j + 2
            Else
                ScanQuoted = j + 1
                Exit Function
            End If
        Else
            j = j + 1
        End If
    Loop
End Function

Private Function ScanArray(ByVal s As String, ByVal start As Long) As Long
    Dim j As Long, ch As String
    j = start + 1
    Do
        If j > Len(s) Then Fail "unterminated array constant starting at position " & start
        ch = Mid$(s, j, 1)
        If ch = """" Then
            j = ScanQuoted(s, j, """")
        ElseIf ch = "}" Then
            ScanArray = j + 1
            Exit Function
        Else
            j = j + 1
        End If
    Loop
End Function

Private Function ScanNumber(ByVal s As String, ByVal start As Long) As Long
    Dim j As Long, k As Long
    j = start
    Do While IsDigit(Mid$(s, j, 1)) Or Mid$(s, j, 1) = "."
        j = j + 1
    Loop
    If UCase$(Mid$(s, j, 1)) = "E" Then
        k = j + 1
        If Mid$(s, k, 1) = "+" Or Mid$(s, k, 1) = "-" Then k = k + 1
        If IsDigit(Mid$(s, k, 1)) Then
            j = k
            Do While IsDigit(Mid$(s, j, 1))
                j = j + 1
            Loop
        End If
    End If
    ScanNumber = j
End Function

' Reads a reference, name or function name. [...] blocks (table references,
' external workbook names) are read as a whole, so commas and spaces inside are kept.
Private Function ScanWord(ByVal s As String, ByVal start As Long) As Long
    Dim j As Long, ch As String
    j = start
    Do While j <= Len(s)
        ch = Mid$(s, j, 1)
        If ch = "[" Then
            j = ScanBracket(s, j)
        ElseIf IsDelimiter(ch) Then
            Exit Do
        Else
            j = j + 1
        End If
    Loop
    ScanWord = j
End Function

Private Function ScanBracket(ByVal s As String, ByVal start As Long) As Long
    Dim j As Long, depth As Long, ch As String
    j = start
    Do
        If j > Len(s) Then Fail "unterminated '[' starting at position " & start
        ch = Mid$(s, j, 1)
        If ch = "'" Then
            j = j + 2                    ' escaped character in a table column name
        ElseIf ch = "[" Then
            depth = depth + 1
            j = j + 1
        ElseIf ch = "]" Then
            depth = depth - 1
            j = j + 1
            If depth = 0 Then
                ScanBracket = j
                Exit Function
            End If
        Else
            j = j + 1
        End If
    Loop
End Function

Private Function ErrorLiteralLength(ByVal s As String, ByVal i As Long) As Long
    Dim lits As Variant, e As Variant
    lits = Array("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", _
                 "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", _
                 "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#PYTHON!")
    For Each e In lits
        If UCase$(Mid$(s, i, Len(e))) = e Then
            ErrorLiteralLength = Len(e)
            Exit Function
        End If
    Next
End Function

Private Function IsDelimiter(ByVal ch As String) As Boolean
    Select Case ch
    Case " ", vbTab, vbCr, vbLf, "+", "-", "*", "/", "^", "&", "%", "=", "<", ">", _
         "(", ")", ",", ";", "{", "}", """", "@"
        IsDelimiter = True
    End Select
End Function

Private Function IsWhite(ByVal ch As String) As Boolean
    IsWhite = (ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf)
End Function

Public Function IsDigit(ByVal ch As String) As Boolean
    If Len(ch) = 1 Then IsDigit = (ch >= "0" And ch <= "9")
End Function

Private Sub Fail(ByVal msg As String)
    Err.Raise ERR_PARSE, "FormulaLexer", msg
End Sub
