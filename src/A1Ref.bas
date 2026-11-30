Attribute VB_Name = "A1Ref"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Parsing and expansion of A1-style references such as 'My sheet'!$A$1:B3.
'
Option Explicit

Public Const REF_CELL As Long = 1    ' A1
Public Const REF_AREA As Long = 2    ' A1:B3
Public Const REF_COLS As Long = 3    ' A:C
Public Const REF_ROWS As Long = 4    ' 1:3
Public Const REF_NAME As Long = 5    ' defined name (anything that is not a valid address)
Public Const REF_TABLE As Long = 6   ' Table1[Col]
Public Const REF_3D As Long = 7      ' Sheet1:Sheet3!A1
Public Const REF_OTHER As Long = 8   ' spill references (A1#), #REF!, ...

Public Const MAX_ROWS As Long = 1048576
Public Const MAX_COLS As Long = 16384

Public Type RefInfo
    Kind As Long
    Prefix As String     ' sheet part including the "!", or ""
    Row1 As Long
    Col1 As Long
    Row2 As Long
    Col2 As Long
    RowAbs As Boolean    ' taken from the first corner
    ColAbs As Boolean
End Type

Public Function ParseRef(ByVal t As String) As RefInfo
    Dim r As RefInfo, k As Long, addr As String, sheetPart As String
    Dim parts() As String, k1 As Long, k2 As Long
    Dim c1 As Long, r1 As Long, c2 As Long, r2 As Long
    Dim ca1 As Boolean, ra1 As Boolean, ca2 As Boolean, ra2 As Boolean

    k = LastBang(t)
    r.Prefix = Left$(t, k)
    addr = Mid$(t, k + 1)

    If InStr(addr, "[") > 0 Then
        r.Kind = REF_TABLE
    ElseIf IsThreeD(r.Prefix) Then
        r.Kind = REF_3D
    ElseIf addr = "" Or InStr(addr, "#") > 0 Then
        r.Kind = REF_OTHER
    Else
        parts = Split(addr, ":")
        Select Case UBound(parts)
        Case 0
            If ParsePart(parts(0), c1, r1, ca1, ra1) = 1 Then
                r.Kind = REF_CELL
                r.Col1 = c1: r.Row1 = r1: r.Col2 = c1: r.Row2 = r1
                r.ColAbs = ca1: r.RowAbs = ra1
            Else
                r.Kind = REF_NAME
            End If
        Case 1
            k1 = ParsePart(parts(0), c1, r1, ca1, ra1)
            k2 = ParsePart(parts(1), c2, r2, ca2, ra2)
            If k1 = 1 And k2 = 1 Then
                r.Kind = REF_AREA
            ElseIf k1 = 2 And k2 = 2 Then
                r.Kind = REF_COLS
            ElseIf k1 = 3 And k2 = 3 Then
                r.Kind = REF_ROWS
            Else
                r.Kind = REF_OTHER
            End If
            r.Col1 = Min2(c1, c2): r.Col2 = Max2(c1, c2)
            r.Row1 = Min2(r1, r2): r.Row2 = Max2(r1, r2)
            r.ColAbs = ca1: r.RowAbs = ra1
        Case Else
            r.Kind = REF_OTHER
        End Select
    End If
    ParseRef = r
End Function

Public Function CellCount(ByRef r As RefInfo) As Double
    CellCount = CDbl(r.Row2 - r.Row1 + 1) * CDbl(r.Col2 - r.Col1 + 1)
End Function

' All cells of an area as separate references, row by row (the order CONCAT uses).
Public Function AreaCells(ByRef r As RefInfo) As Collection
    Dim res As New Collection, row As Long, col As Long, colPart As String
    For row = r.Row1 To r.Row2
        For col = r.Col1 To r.Col2
            colPart = ColumnLetters(col)
            If r.ColAbs Then colPart = "$" & colPart
            If r.RowAbs Then
                res.Add r.Prefix & colPart & "$" & row
            Else
                res.Add r.Prefix & colPart & row
            End If
        Next
    Next
    Set AreaCells = res
End Function

Public Function ColumnLetters(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        n = n - 1
        s = Chr$(65 + (n Mod 26)) & s
        n = n \ 26
    Loop
    ColumnLetters = s
End Function

Public Function ColumnNumber(ByVal letters As String) As Long
    Dim i As Long, v As Long
    For i = 1 To Len(letters)
        v = v * 26 + (Asc(UCase$(Mid$(letters, i, 1))) - 64)
    Next
    ColumnNumber = v
End Function

' ---------------------------------------------------------------------------

' Parses "A1", "$A$1", "A", "$A", "1", "$1".
' Returns 1 = cell, 2 = column only, 3 = row only, 0 = not an address.
Private Function ParsePart(ByVal p As String, ByRef col As Long, ByRef row As Long, _
                           ByRef colAbs As Boolean, ByRef rowAbs As Boolean) As Long
    Dim pos As Long, n As Long, letters As String, digits As String
    Dim abs1 As Boolean, abs2 As Boolean

    n = Len(p): pos = 1: col = 0: row = 0: colAbs = False: rowAbs = False
    If Mid$(p, pos, 1) = "$" Then abs1 = True: pos = pos + 1
    Do While pos <= n
        If Not (Mid$(p, pos, 1) Like "[A-Za-z]") Then Exit Do
        letters = letters & Mid$(p, pos, 1)
        pos = pos + 1
    Loop
    If Mid$(p, pos, 1) = "$" Then abs2 = True: pos = pos + 1
    Do While pos <= n
        If Not IsDigit(Mid$(p, pos, 1)) Then Exit Do
        digits = digits & Mid$(p, pos, 1)
        pos = pos + 1
    Loop
    If pos <= n Then Exit Function
    If Len(letters) > 3 Or Len(digits) > 7 Then Exit Function
    If letters <> "" Then
        col = ColumnNumber(letters)
        If col > MAX_COLS Then Exit Function
    End If
    If digits <> "" Then
        row = CLng(digits)
        If row < 1 Or row > MAX_ROWS Then Exit Function
    End If

    If letters <> "" And digits <> "" Then
        colAbs = abs1: rowAbs = abs2
        ParsePart = 1
    ElseIf letters <> "" Then
        If abs2 Then Exit Function
        colAbs = abs1
        ParsePart = 2
    ElseIf digits <> "" Then
        If abs1 And abs2 Then Exit Function
        rowAbs = abs1 Or abs2
        ParsePart = 3
    End If
End Function

' Position of the "!" separating sheet and address (outside quotes and brackets).
Private Function LastBang(ByVal t As String) As Long
    Dim i As Long, ch As String, inQ As Boolean, depth As Long
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "'" Then
            inQ = Not inQ
        ElseIf Not inQ Then
            If ch = "[" Then
                depth = depth + 1
            ElseIf ch = "]" Then
                depth = depth - 1
            ElseIf ch = "!" And depth = 0 Then
                LastBang = i
            End If
        End If
    Next
End Function

' Sheet names cannot contain ":", so a ":" in the sheet part (after any
' "[Book.xlsx]" or drive path) means a range of sheets.
Private Function IsThreeD(ByVal prefix As String) As Boolean
    Dim s As String
    If prefix = "" Then Exit Function
    s = Left$(prefix, Len(prefix) - 1)
    If InStr(s, "]") > 0 Then s = Mid$(s, InStrRev(s, "]") + 1)
    IsThreeD = (InStr(s, ":") > 0)
End Function

Private Function Min2(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then Min2 = a Else Min2 = b
End Function

Private Function Max2(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then Max2 = a Else Max2 = b
End Function
