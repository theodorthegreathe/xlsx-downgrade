Attribute VB_Name = "Tests"
'
' xlsx-downgrade - https://github.com/theodorthegreathe/xlsx-downgrade
' MIT License
'
' Unit tests for the formula rewriter. Run RunAllTestsAndShow (Alt+F8), or
' build\build.ps1 -Test from the command line.
'
Option Explicit

Private m_pass As Long
Private m_fail As Long
Private m_log As String

Public Sub RunAllTestsAndShow()
    MsgBox RunAllTests(), vbInformation, "xlsx-downgrade tests"
End Sub

Public Function RunAllTests() As String
    m_pass = 0: m_fail = 0: m_log = ""
    On Error GoTo Crashed                ' never stop with an error dialog (runs in a hidden Excel)
    TestLexer
    TestIfs
    TestConcat
    TestSwitch
    TestTextJoin
    TestMaxMinIfs
    TestArrayEntry
    TestLookup
    TestSingle
    TestPortable
    TestOther
    TestReadmeExamples
    Test2007
    Test2007Values
    RunAllTests = m_pass & " passed, " & m_fail & " failed" & m_log
    Debug.Print RunAllTests
    Exit Function
Crashed:
    RunAllTests = m_pass & " passed, " & (m_fail + 1) & " failed" & m_log & vbCrLf & _
                  "CRASH: " & Err.Description
End Function

' ---------------------------------------------------------------------------

Private Sub TestLexer()
    RoundTrip "SUM(A1:B2,'My, sheet'!C3,""a,b"")"
    RoundTrip "Table1[[#This Row],[My, col]]+1"
    RoundTrip "IF(A1<>"""",1E+3,-.5%)"
    RoundTrip "SUM(A1:INDEX(B:B,3))"
    RoundTrip "'C:\path\[Book 1.xlsx]Sheet 1'!$A$1*{1,2;3,""x""}"
    RoundTrip "SUM(1:3) + #N/A"
    RoundTrip "'It''s'!A1&""say """"hi"""""""
    Kinds "'My, sheet'!A1:B2", "REF"
    Kinds "A1:INDEX(B:B,3)", "REF OP FUNC OPEN REF SEP NUMBER CLOSE"
    Kinds "_xlfn.IFS(TRUE,1)", "FUNC OPEN BOOL SEP NUMBER CLOSE"
    Kinds "SUM(1:3)", "FUNC OPEN REF CLOSE"
    Kinds "A1 >= -2.5E-3", "REF SPACE OP SPACE OP NUMBER"
    Kinds "Table1[[#This Row],[a, b]]", "REF"
    Kinds "#DIV/0!", "ERROR"
End Sub

Private Sub TestIfs()
    Converted "=IFS(A1>1,""a"",A1>0,""b"")", "=IF(A1>1,""a"",IF(A1>0,""b"",NA()))"
    Converted "=_xlfn.IFS(A1>1,""a"",TRUE,""b"")", "=IF(A1>1,""a"",""b"")"
    Converted "=ifs(A1>1,""a"",true,""b"")", "=IF(A1>1,""a"",""b"")"
    Converted "=IFS(TRUE,5)", "=5"
    Converted "=1+IFS(TRUE,B1&C1)", "=1+(B1&C1)"
    Converted "=1+_xlfn.IFS(A1,B1&C1,TRUE,0)", "=1+IF(A1,B1&C1,0)"
    Converted "=IFS(A1=""x,y"",""a,b"",TRUE,"""")", "=IF(A1=""x,y"",""a,b"","""")"
    Converted "=IFS('My, sheet'!A1>0,1,TRUE,2)", "=IF('My, sheet'!A1>0,1,2)"
    Converted "=IFS(A1,IFS(B1,1,TRUE,2),TRUE,3)", "=IF(A1,IF(B1,1,2),3)"
    Converted "=IFS(A1>1, ""a"", TRUE, ""b"")", "=IF(A1>1, ""a"",""b"")"
    Converted "=SUM(_xlfn.IFS(A1:A3>1,1,TRUE,0))", "=SUM(IF(A1:A3>1,1,0))"
    Converted "=IFS(Table1[@Qty]>0,""yes"",TRUE,""no"")", "=IF(Table1[@Qty]>0,""yes"",""no"")"
    Deferred "=IFS(A1,1,B1)", "IFS: needs"
End Sub

Private Sub TestConcat()
    Converted "=CONCAT(A1,""-"",B1)", "=A1&""-""&B1"
    Converted "=_xlfn.CONCAT(A1:B2)", "=A1&B1&A2&B2"
    Converted "=CONCAT('Data 1'!$A$1:$A$3)", "='Data 1'!$A$1&'Data 1'!$A$2&'Data 1'!$A$3"
    Converted "=CONCAT(A1)", "=A1&"""""
    Converted "=CONCAT(""x"")", "=""x"""
    Converted "=CONCAT(A1=B1,""x"")", "=(A1=B1)&""x"""
    Converted "=LEN(CONCAT(A1,B1))", "=LEN(A1&B1)"
    Converted "=CONCAT(A1,B1)+1", "=(A1&B1)+1"
    Converted "=CONCAT(SUM(A1:A3),""x"")", "=SUM(A1:A3)&""x"""
    Converted "=CONCAT(A1,,B1)", "=A1&B1"
    Converted "=CONCAT(IFS(A1>0,""p"",TRUE,""n""),B1)", "=IF(A1>0,""p"",""n"")&B1"
    Converted "=CONCAT(A1:A1)", "=A1&"""""
    Deferred "=CONCAT(A:A)", "whole column"
    Deferred "=CONCAT(IF(A1:A3>0,B1:B3,""""))", "several values"
    Deferred "=CONCAT(Table1[Col])", "table reference"
    Deferred "=CONCAT(myName)", "defined name"
    Deferred "=CONCAT(A1:Z100)", "cells (limit"
    Deferred "=CONCAT(Sheet1:Sheet3!A1)", "3-D"
End Sub

Private Sub TestSwitch()
    Converted "=SWITCH(A1,1,""one"",2,""two"")", "=IF(A1=1,""one"",IF(A1=2,""two"",NA()))"
    Converted "=_xlfn.SWITCH(A1,1,""one"",""other"")", "=IF(A1=1,""one"",""other"")"
    Converted "=SWITCH(A1+B1,1,""x"",""y"")", "=IF((A1+B1)=1,""x"",""y"")"
    Converted "=SWITCH(A1,B1>2,1,0)", "=IF(A1=(B1>2),1,0)"
    Converted "=SWITCH(WEEKDAY(A1),1,""Sun"",7,""Sat"",""work"")", _
              "=IF(WEEKDAY(A1)=1,""Sun"",IF(WEEKDAY(A1)=7,""Sat"",""work""))"
    Converted "=1+SWITCH(A1,1,10,20)", "=1+IF(A1=1,10,20)"
    Deferred "=SWITCH(RAND(),1,2)", "RAND"
    Deferred "=SWITCH(A1,1)", "SWITCH: needs"
End Sub

Private Sub TestTextJoin()
    Converted "=TEXTJOIN("","",FALSE,A1:A3)", "=A1&"",""&A2&"",""&A3"
    Converted "=TEXTJOIN(""-"",,A1,B1)", "=A1&""-""&B1"
    Converted "=_xlfn.TEXTJOIN("", "",TRUE,A1:A2,""x"")", _
              "=MID(IF(A1="""","""","", ""&A1)&IF(A2="""","""","", ""&A2)&"", ""&""x"",3,32767)"
    Converted "=TEXTJOIN(C1,TRUE,A1,B1)", _
              "=MID(IF(A1="""","""",C1&A1)&IF(B1="""","""",C1&B1),LEN(C1)+1,32767)"
    Converted "=TEXTJOIN("","",TRUE,A1)", "=A1&"""""
    Converted "=TEXTJOIN("","",TRUE,"""",A1)", "=A1&"""""
    Converted "=TEXTJOIN("""",TRUE,A1,B1)", "=A1&B1"
    Converted "=TEXTJOIN("""""""",1,A1,B1)", "=MID(IF(A1="""","""",""""""""&A1)&IF(B1="""","""",""""""""&B1),2,32767)"
    Deferred "=TEXTJOIN("","",D1,A1:A2)", "ignore_empty"
    Deferred "=TEXTJOIN(A1:A2,TRUE,B1:B3)", "delimiter"
    Deferred "=TEXTJOIN("","",TRUE,A:A)", "whole column"
End Sub

Private Sub TestMaxMinIfs()
    Converted "=MAXIFS(A1:A9,B1:B9,""Prague"")", _
              "=IFERROR(AGGREGATE(14,6,A1:A9/(ISNUMBER(A1:A9)*(B1:B9=""Prague"")),1),0)"
    Converted "=_xlfn.MINIFS(A1:A9,B1:B9,"">5"",C1:C9,""<>x"")", _
              "=IFERROR(AGGREGATE(15,6,A1:A9/(ISNUMBER(A1:A9)*ISNUMBER(B1:B9)*(B1:B9>5)*(C1:C9<>""x"")),1),0)"
    Converted "=MAXIFS(A:A,B:B,2024)", "=IFERROR(AGGREGATE(14,6,A:A/(ISNUMBER(A:A)*(B:B=2024)),1),0)"
    Converted "=MAXIFS(A1:A9,B1:B9,""="")", "=IFERROR(AGGREGATE(14,6,A1:A9/(ISNUMBER(A1:A9)*(B1:B9="""")),1),0)"
    Converted "=MAXIFS(A1:A9,B1:B9,""<=-1.5"")", _
              "=IFERROR(AGGREGATE(14,6,A1:A9/(ISNUMBER(A1:A9)*ISNUMBER(B1:B9)*(B1:B9<=-1.5)),1),0)"
    Converted "=MAXIFS(A1:A9,B1:B9,TRUE)", "=IFERROR(AGGREGATE(14,6,A1:A9/(ISNUMBER(A1:A9)*(B1:B9=TRUE)),1),0)"
    Converted "=MAXIFS(Table1[Price],Table1[City],""Brno"")", _
              "=IFERROR(AGGREGATE(14,6,Table1[Price]/(ISNUMBER(Table1[Price])*(Table1[City]=""Brno"")),1),0)"
    Deferred "=MAXIFS(A1:A9,B1:B9,D1)", "comes from D1"
    Deferred "=MAXIFS(A1:A9,B1:B9,"">""&D1)", "is calculated"
    Deferred "=MAXIFS(A1:A9,B1:B9,""Pra*"")", "wildcards"
    Deferred "=MAXIFS(A1:A9,B1:B9,""1/1/2024"")", "date"
    Deferred "=MAXIFS(A1:A9,B1:B9,"">b"")", "only numeric"
    Deferred "=MAXIFS(A1:A9,B1:B5,""x"")", "different sizes"
    Deferred "=MAXIFS(A1:A9,B1:B9)", "MAXIFS: needs"
End Sub

Private Sub TestArrayEntry()
    Dim f As String, k As Long
    f = "=SUM(IF(A1:A3>1,1,0))"
    PlanCheck f
    f = "=SUM("
    For k = 1 To 30
        f = f & "IF(Sheet1!A1:A3>" & k & ","
    Next
    f = f & "0"
    For k = 1 To 30
        f = f & "," & k & ")"
    Next
    f = f & ")"
    PlanCheck f
    PlanCheck "=SUM(LEN(""" & String(300, "x") & """))", True
End Sub

' Replaying the plan must give back the formula, with every step within limits.
Private Sub PlanCheck(ByVal f As String, Optional ByVal expectImpossible As Boolean = False)
    Dim first As String, ph() As String, rep() As String, n As Long, k As Long, s As String, ok As Boolean
    n = PlanArrayEntry(f, first, ph, rep)
    If expectImpossible Then
        Check "array entry impossible (" & Len(f) & " chars)", (n = -1), "got n=" & n
        Exit Sub
    End If
    ok = (n >= 1) And Len(first) <= 20
    s = first
    For k = 1 To n
        If Len(rep(k)) > 255 Or InStr(s, ph(k)) = 0 Then ok = False
        s = Replace(s, ph(k), rep(k))
    Next
    Check "array entry plan (" & Len(f) & " chars, " & n & " steps)", ok And (s = f), _
          "first=" & first & " result=" & s
End Sub

Private Sub TestLookup()
    Converted "=_xlfn.XLOOKUP(A1,B:B,C:C)", "=INDEX(C:C,MATCH(A1,B:B,0))"
    Converted "=_xlfn.XLOOKUP(A1,B2:B9,'My, sheet'!$C$2:$C$9,""none"")", _
              "=IF(ISNA(MATCH(A1,B2:B9,0)),""none"",INDEX('My, sheet'!$C$2:$C$9,MATCH(A1,B2:B9,0)))"
    Converted "=_xlfn.XLOOKUP(A1,B1:F1,B3:F3,,0,1)", "=INDEX(B3:F3,MATCH(A1,B1:F1,0))"
    Converted "=_xlfn.XLOOKUP(""a*?~"",B1:B9,C1:C9)", "=INDEX(C1:C9,MATCH(""a~*~?~~"",B1:B9,0))"
    Converted "=_xlfn.XLOOKUP(""a*"",B1:B9,C1:C9,0,2)", "=IF(ISNA(MATCH(""a*"",B1:B9,0)),0,INDEX(C1:C9,MATCH(""a*"",B1:B9,0)))"
    Converted "=_xlfn.XLOOKUP(A1&""x"",Table1[Key],Table1[Price])", "=INDEX(Table1[Price],MATCH(A1&""x"",Table1[Key],0))"
    Converted "=1+_xlfn.XLOOKUP(A1,B:B,C:C)*2", "=1+INDEX(C:C,MATCH(A1,B:B,0))*2"
    Converted "=_xlfn.IFS(A1>0,_xlfn.XLOOKUP(A1,B:B,C:C),TRUE,0)", "=IF(A1>0,INDEX(C:C,MATCH(A1,B:B,0)),0)"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C:D)", "several columns"
    Deferred "=_xlfn.XLOOKUP(A1,B1:B9,C1:C8)", "different sizes"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C1:C9)", "different sizes"
    Deferred "=_xlfn.XLOOKUP(A1,B1:C9,D1:D9)", "not a single row or column"
    Deferred "=_xlfn.XLOOKUP(A1:A3,B:B,C:C)", "several values"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C:C,,-1)", "match_mode -1"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C:C,,0,-1)", "search_mode -1"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C:C,,0,2)", "binary search"
    Deferred "=_xlfn.XLOOKUP(A1,B:B,C:C,,D1)", "only known when the formula runs"
    Deferred "=_xlfn.XLOOKUP(A1,Prices,C:C)", "defined name"
    Deferred "=_xlfn.XLOOKUP(A1,B:B*1,C:C)", "is calculated"
    Deferred "=_xlfn.XLOOKUP(RAND(),B:B,C:C,0)", "RAND"
    Deferred "=_xlfn.XLOOKUP(A1,B:B)", "needs 3 to 6"
    Converted "=_xlfn.XMATCH(A1,B2:B9)", "=MATCH(A1,B2:B9,0)"
    Converted "=_xlfn.XMATCH(""x?"",B2:G2,2)", "=MATCH(""x?"",B2:G2,0)"
    Converted "=_xlfn.XMATCH(""x?"",B2:G2)", "=MATCH(""x~?"",B2:G2,0)"
    Deferred "=_xlfn.XMATCH(A1,B2:B9,1)", "sorted"
    Deferred "=_xlfn.XMATCH(A1,B2:C9)", "not a single row or column"
End Sub

Private Sub TestSingle()
    Converted "=_xlfn.SINGLE(A1:A9)", "=A1:A9"
    Converted "=_xlfn.SINGLE(A1:A9)*2", "=A1:A9*2"
    Converted "=SUM(_xlfn.SINGLE(A1),B1)", "=SUM(A1,B1)"
    Converted "=SUM(_xlfn.SINGLE(Table1[[#This Row],[Price]]))", "=SUM(Table1[[#This Row],[Price]])"
    Deferred "=SUM(_xlfn.SINGLE(A1:A9))", "Excel 2016 would use all values"
    Deferred "=_xlfn.SINGLE(MyUdf())+SUM(_xlfn.SINGLE(B:B))", "@B:B"
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula("=_xlfn.SINGLE(A1:A9)", nf, note, True)
    Check "SINGLE in array formula is deferred", (st = DG_DEFERRED), "status " & st & ", got: " & nf
End Sub

Private Sub TestPortable()
    Dim aa As String
    aa = String(4, ChrW(197))     ' Swedish year code, AAAA with a ring
    ConvertedP "=TEXT(F127,""" & aa & "MMDD"")", "=YEAR(F127)&TEXT(MONTH(F127),""00"")&TEXT(DAY(F127),""00"")"
    ConvertedP "=""x""&TEXT(A1,""YYYY-MM-DD"")", _
               "=""x""&(YEAR(A1)&""-""&TEXT(MONTH(A1),""00"")&""-""&TEXT(DAY(A1),""00""))"
    ConvertedP "=TEXT(A1,""dd.mm.rrrr"")", "=TEXT(DAY(A1),""00"")&"".""&TEXT(MONTH(A1),""00"")&"".""&YEAR(A1)"
    ConvertedP "=TEXT(A1,""JJJJ-MM-TT"")", "=YEAR(A1)&""-""&TEXT(MONTH(A1),""00"")&""-""&TEXT(DAY(A1),""00"")"
    ConvertedP "=TEXT(A1,""jj/mm/aaaa"")", "=TEXT(DAY(A1),""00"")&""/""&TEXT(MONTH(A1),""00"")&""/""&YEAR(A1)"
    ConvertedP "=TEXT(A1+B1,""yy"")", "=TEXT(MOD(YEAR(A1+B1),100),""00"")"
    ConvertedP "=TEXT(A1,""yyyy"")", "=YEAR(A1)&"""""
    ConvertedP "=TEXT(A1,""hh:mm:ss"")", _
               "=TEXT(HOUR(A1),""00"")&"":""&TEXT(MINUTE(A1),""00"")&"":""&TEXT(SECOND(A1),""00"")"
    ConvertedP "=TEXT(A1,""d. m. yyyy"")", "=DAY(A1)&"". ""&MONTH(A1)&"". ""&YEAR(A1)"
    ConvertedP "=TEXT(A1,""""""Q:""""yyyy"")", "=""Q:""&YEAR(A1)"
    ConvertedP "=""*AM:""&SUBSTITUTE(FIXED(D139,2,TRUE),""."",""."")&""*""", _
               "=""*AM:""&SUBSTITUTE(FIXED(D139,2,TRUE),MID(1/2,2,1),""."")&""*"""
    ConvertedP "=_xlfn.IFS(A1,TEXT(A1,""dddd""),TRUE,1)", "=IF(A1,TEXT(A1,""dddd""),1)"
    DeferredP "=SUBSTITUTE(FIXED(D1,2),""."",""."")", "thousands separators"
    DeferredP "=""AM:""&SUBSTITUTE(D1&"""","","",""."")", "decimal separator of each computer"
    DeferredP "=SUBSTITUTE(TEXT(D1,""0,00""),"","",""."")", "number format"
    ConvertedP "=_xlfn.IFS(A1,SUBSTITUTE(D1&"""","","","".""),TRUE,1)", _
               "=IF(A1,SUBSTITUTE(D1&"""","","","".""),1)"
    UnchangedP "=SUBSTITUTE(A1,""."","","")"
    UnchangedP "=SUBSTITUTE(A1&""x"",""."","","")"
    Check "MightNeedWork SUBSTITUTE (portable)", FormulaMightNeedWork("=SUBSTITUTE(A1&"""","","",""."")", True)
    UnchangedP "=TEXT(A1,""0.00"")"
    UnchangedP "=TEXT(A1,B1)"
    UnchangedP "=TEXT(A1,""General"")"
    UnchangedP "=TEXT(A1,""h:mm AM/PM"")"
    DeferredP "=TEXT(A1,""dddd"")", "names are shown in the language"
    DeferredP "=TEXT(A1,""tt:mm"")", "different dates in different languages"
    DeferredP "=TEXT(RAND(),""yyyy"")", "RAND"
    Unchanged "=TEXT(A1,""YYYY-MM-DD"")"                 ' option off
    Unchanged "=SUBSTITUTE(FIXED(D1,2,TRUE),""."",""."")"
    Check "MightNeedWork TEXT (portable)", FormulaMightNeedWork("=TEXT(A1,""yyyy"")", True)
    Check "MightNeedWork TEXT (not portable)", Not FormulaMightNeedWork("=TEXT(A1,""yyyy"")")
End Sub

Private Sub ConvertedP(ByVal f As String, ByVal expected As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, True)
    Check f, (st = DG_CONVERTED And nf = expected), "status " & st & ", got: " & nf & "  " & note
End Sub

Private Sub DeferredP(ByVal f As String, ByVal noteFragment As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, True)
    Check f, (st = DG_DEFERRED And nf = f And InStr(note, noteFragment) > 0), _
          "status " & st & ", got: " & nf & "  note: " & note
End Sub

Private Sub UnchangedP(ByVal f As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, True)
    Check f, (st = DG_UNCHANGED And nf = f), "status " & st & ", got: " & nf & "  " & note
End Sub

' Every example in README.md, exactly as printed there.
Private Sub TestReadmeExamples()
    Converted "=IFS(A1>1,""a"",A1>0,""b"")", "=IF(A1>1,""a"",IF(A1>0,""b"",NA()))"
    Converted "=IFS(A1>1,""a"",TRUE,""b"")", "=IF(A1>1,""a"",""b"")"
    Converted "=SWITCH(B1,""x"",1,""y"",2,0)", "=IF(B1=""x"",1,IF(B1=""y"",2,0))"
    Converted "=CONCAT(""n: "",A1:B2)", "=""n: ""&A1&B1&A2&B2"
    Converted "=TEXTJOIN(""-"",FALSE,A1:A3)", "=A1&""-""&A2&""-""&A3"
    Converted "=TEXTJOIN(""-"",TRUE,A1:A3)", _
              "=MID(IF(A1="""","""",""-""&A1)&IF(A2="""","""",""-""&A2)&IF(A3="""","""",""-""&A3),2,32767)"
    Converted "=MAXIFS(C:C,B:B,""Prague"")", "=IFERROR(AGGREGATE(14,6,C:C/(ISNUMBER(C:C)*(B:B=""Prague"")),1),0)"
    Converted "=MINIFS(C:C,B:B,"">5"")", "=IFERROR(AGGREGATE(15,6,C:C/(ISNUMBER(C:C)*ISNUMBER(B:B)*(B:B>5)),1),0)"
    Converted "=XLOOKUP(A1,B:B,C:C)", "=INDEX(C:C,MATCH(A1,B:B,0))"
    Converted "=XLOOKUP(A1,B:B,C:C,""none"")", "=IF(ISNA(MATCH(A1,B:B,0)),""none"",INDEX(C:C,MATCH(A1,B:B,0)))"
    Converted "=XMATCH(A1,B:B)", "=MATCH(A1,B:B,0)"
    Converted "=_xlfn.SINGLE(A1:A9)", "=A1:A9"
    Deferred "=_xlfn._xlws.FILTER(A1:A9,B1:B9>0)", _
             "FILTER: returns several values that spill into neighbouring cells; Excel 2016 cannot spill, so this must be rebuilt by hand"
    ConvertedP "=TEXT(F127,""" & String(4, ChrW(197)) & "MMDD"")", _
               "=YEAR(F127)&TEXT(MONTH(F127),""00"")&TEXT(DAY(F127),""00"")"
    ConvertedP "=SUBSTITUTE(FIXED(D139,2,TRUE),""."",""."")", "=SUBSTITUTE(FIXED(D139,2,TRUE),MID(1/2,2,1),""."")"
    DeferredP "=SUBSTITUTE(D139&"""","","",""."")", "decimal separator"
    DeferredP "=SUBSTITUTE(TEXT(D139,""0,00""),"","",""."")", "decimal separator"
    DeferredP "=SUBSTITUTE(FIXED(D139,2),"","",""."")", "thousands separators"
    DeferredP "=TEXT(A1,""tt:mm"")", "different dates in different languages"
    ' Converting for Excel 2007
    Converted07 "=STDEV.S(A1:A9)", "=STDEV(A1:A9)"
    Converted07 "=PERCENTILE.INC(A1:A9,0.9)", "=PERCENTILE(A1:A9,0.9)"
    Converted07 "=NORM.S.DIST(A1,TRUE)", "=NORMSDIST(A1)"
    Converted07 "=T.DIST.2T(A1,8)", "=TDIST(A1,8,2)"
    Converted07 "=RANK.AVG(A1,A1:A9)", "=RANK(A1,A1:A9)+(COUNTIF(A1:A9,A1)-1)/2"
    Converted07 "=IFNA(MATCH(A1,B:B,0),0)", "=IF(ISNA(MATCH(A1,B:B,0)),0,MATCH(A1,B:B,0))"
    Converted07 "=DAYS(B1,A1)", "=INT(B1)-INT(A1)"
    Converted07 "=CEILING.MATH(A1,0.5)", "=-INT(-A1/0.5)*0.5"
    Converted07 "=MAXIFS(C:C,B:B,""Prague"")", "=MAX(IF(ISNUMBER(C:C)*(B:B=""Prague""),C:C))"
    Check "README: MAXIFS for Excel 2007 is entered as an array formula", NeedsArrayEntry()
    Deferred07 "=AGGREGATE(14,6,A1:A9,1)", "came with Excel 2010"
    Deferred07 "=PERCENTILE.EXC(A1:A9,0.9)", "came with Excel 2010"
    Deferred07 "=SHEET()", "came with Excel 2013"
    Deferred07 "=FORMULATEXT(A1)", "came with Excel 2013"
    Deferred07 "=LOGNORM.DIST(A1,0,1,FALSE)", "cumulative"
End Sub

Private Sub TestOther()
    Unchanged "=SUM(A1:A3)"
    Unchanged "=CONCATENATE(A1,""IFS("")"
    Unchanged "=A1&""CONCAT(x)"""
    Deferred "=_xlfn._xlws.FILTER(A1:A9,B1:B9>0)", "FILTER: returns several values"
    Deferred "=IFS(A1,_xlfn.LET(_xlpm.x,1,_xlpm.x),TRUE,1)", "LET: names defined"
    Deferred "=SUM(_xlfn.ANCHORARRAY(A1))", "ANCHORARRAY: refers to a spilled range"
    Deferred "=_xlfn.REGEXTEST(A1,""x"")", "regular expressions"
    Deferred "=_xlfn.SOMEFUTUREFUNC(1)", "SOMEFUTUREFUNC: not available"
    Deferred "=SUM(A1", "could not parse"
    Check "MightNeedWork _xlfn", FormulaMightNeedWork("=_xlfn.IFS(A1,1)")
    Check "MightNeedWork lower case", FormulaMightNeedWork("=ifs(A1,1)")
    Check "MightNeedWork plain", Not FormulaMightNeedWork("=SUM(A1)")
End Sub

' ---------------------------------------------------------------------------

Private Sub RoundTrip(ByVal body As String)
    Dim toks() As FToken, cnt As Long, s As String
    On Error GoTo Bad
    cnt = Tokenize(body, toks)
    s = JoinTokens(toks, 1, cnt)
    Check "round trip: " & body, (s = body), "got: " & s
    Exit Sub
Bad:
    Check "round trip: " & body, False, "error: " & Err.Description
End Sub

Private Sub Kinds(ByVal body As String, ByVal expected As String)
    Dim toks() As FToken, cnt As Long, i As Long, s As String
    On Error GoTo Bad
    cnt = Tokenize(body, toks)
    For i = 1 To cnt
        If i > 1 Then s = s & " "
        s = s & KindName(toks(i).Kind)
    Next
    Check "kinds: " & body, (s = expected), "got: " & s
    Exit Sub
Bad:
    Check "kinds: " & body, False, "error: " & Err.Description
End Sub

Private Sub Converted(ByVal f As String, ByVal expected As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note)
    Check f, (st = DG_CONVERTED And nf = expected), "status " & st & ", got: " & nf & "  " & note
End Sub

Private Sub Deferred(ByVal f As String, ByVal noteFragment As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note)
    Check f, (st = DG_DEFERRED And nf = f And InStr(note, noteFragment) > 0), _
          "status " & st & ", got: " & nf & "  note: " & note
End Sub

Private Sub Unchanged(ByVal f As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note)
    Check f, (st = DG_UNCHANGED And nf = f), "status " & st & ", got: " & nf & "  " & note
End Sub

Private Sub Check(ByVal name As String, ByVal ok As Boolean, Optional ByVal detail As String = "")
    If ok Then
        m_pass = m_pass + 1
    Else
        m_fail = m_fail + 1
        m_log = m_log & vbCrLf & "FAIL " & name & vbCrLf & "     " & detail
    End If
End Sub

' ---------------------------------------------------------------------------
' Excel 2007 target

Private Sub Test2007()
    Converted07 "=STDEV.S(A1:A9)", "=STDEV(A1:A9)"
    Converted07 "=_xlfn.PERCENTILE.INC(A1:A9,0.3)+VAR.P(B1:B9)", "=PERCENTILE(A1:A9,0.3)+VARP(B1:B9)"
    Converted07 "=NORM.S.DIST(A1,TRUE)", "=NORMSDIST(A1)"
    Converted07 "=IFNA(MATCH(A1,B:B,0),0)", "=IF(ISNA(MATCH(A1,B:B,0)),0,MATCH(A1,B:B,0))"
    Converted07 "=1+DAYS(B1,A1)", "=1+(INT(B1)-INT(A1))"
    Converted07 "=XOR(A1>0,B1)", "=MOD((N(A1>0)<>0)+(N(B1)<>0),2)=1"
    Converted07 "=NETWORKDAYS.INTL(A1,B1,1,C1:C5)", "=NETWORKDAYS(A1,B1,C1:C5)"
    Converted07 "=CEILING.MATH(A1,-0.5)", "=-INT(-A1/0.5)*0.5"
    Converted07 "=_xlfn.IFS(A1>1,""a"",TRUE,""b"")", "=IF(A1>1,""a"",""b"")"
    Converted07 "=XLOOKUP(A1,B:B,C:C)", "=INDEX(C:C,MATCH(A1,B:B,0))"
    Deferred07 "=NORM.S.DIST(A1,B1)", "cumulative must be TRUE or FALSE"
    Deferred07 "=LOGNORM.DIST(A1,0,1,FALSE)", "only cumulative TRUE"
    Deferred07 "=AGGREGATE(14,6,A1:A9,1)", "AGGREGATE: came with Excel 2010"
    Deferred07 "=SHEETS()", "SHEETS: came with Excel 2013"
    Deferred07 "=NETWORKDAYS.INTL(A1,B1,11)", "weekend 11"
    Deferred07 "=CEILING.MATH(A1,B1)", "significance B1"
    Deferred07 "=XOR(A1:A3)", "several values"
    Deferred07 "=IFNA(RAND(),0)", "RAND"
    Converted07 "=MAXIFS(A1:A9,B1:B9,""x"")", "=MAX(IF(ISNUMBER(A1:A9)*(B1:B9=""x""),A1:A9))"
    Check "2007: MAXIFS needs array entry", NeedsArrayEntry()
    Converted07 "=1+_xlfn.MINIFS(A1:A9,B1:B9,"">2"")*SUM(C1:C9)", _
                "=1+MIN(IF(ISNUMBER(A1:A9)*ISNUMBER(B1:B9)*(B1:B9>2),A1:A9))*SUM(C1:C9)"
    Converted07 "=STDEV.S(A1:A9)", "=STDEV(A1:A9)"
    Check "2007: other functions need no array entry", Not NeedsArrayEntry()
    Deferred07 "=MAXIFS(A1:A9,B1:B9,""x"")+C1:C9", "array formula"
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula("=MAXIFS(A1:A9,B1:B9,""x"")", nf, note, True, False, TARGET_2007)
    Check "2007: MAXIFS in a name or rule needs no array entry", (st = DG_CONVERTED And Not NeedsArrayEntry())
    Deferred07 "=_xlfn._xlws.FILTER(A1:A9,B1:B9>0)", "Excel 2007 cannot spill"
    Unchanged07 "=STDEV(A1:A9)+IFERROR(A1,0)+SUMIFS(A1:A9,B1:B9,1)"
    Unchanged "=STDEV.S(A1:A9)"                         ' Excel 2010-2016 target: nothing to do
    Check "MightNeedWork STDEV.S (2007)", FormulaMightNeedWork("=STDEV.S(A1:A9)", False, TARGET_2007)
    Check "MightNeedWork STDEV.S (2010)", Not FormulaMightNeedWork("=STDEV.S(A1:A9)")
End Sub

' Excel 2016 knows the Excel 2010 and 2013 functions, so each conversion for Excel
' 2007 is checked against the original's value on sample data.
Private Sub Test2007Values()
    Dim wb As Workbook, ws As Worksheet, f As Variant, d As Long, bad As Long, firstBad As String
    Dim nf As String, note As String, st As Long

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1:A10").Value = Application.Transpose(Array(3, -1.5, 7, 2, 2, 9.25, 4, -6, 0.5, 11))
    ws.Range("B1:B10").Value = Application.Transpose(Array(2.5, 1, 6, 3, 2.2, 8, 5, 1.5, 0.7, 9))
    ws.Range("D1:D10").Value = Application.Transpose(Array(4, 2, 4, 7, 2, 4, 9, 1, 2, 4))

    For Each f In Array("STDEV.S(A1:A10)", "STDEV.P(A1:A10)", "VAR.S(A1:A10)", "VAR.P(A1:A10)", _
        "MODE.SNGL(D1:D10)", "PERCENTILE.INC(A1:A10,0.3)", "QUARTILE.INC(A1:A10,1)", _
        "PERCENTRANK.INC(A1:A10,A3)", "RANK.EQ(A3,A1:A10)", "RANK.AVG(D2,D1:D10)", "RANK.AVG(D2,D1:D10,1)", _
        "NORM.DIST(1.2,0,1,TRUE)", "NORM.DIST(1.2,0,1,FALSE)", "NORM.INV(0.3,1,2)", _
        "NORM.S.DIST(0.7,TRUE)", "NORM.S.DIST(-0.7,FALSE)", "NORM.S.INV(0.2)", _
        "LOGNORM.DIST(2,0.5,1,TRUE)", "LOGNORM.INV(0.4,0.5,1)", "BINOM.DIST(3,10,0.4,TRUE)", _
        "BINOM.INV(10,0.4,0.5)", "EXPON.DIST(1,2,TRUE)", "GAMMA.DIST(2,3,1,TRUE)", "GAMMA.INV(0.5,3,1)", _
        "POISSON.DIST(2,3,FALSE)", "WEIBULL.DIST(1,2,3,TRUE)", "CONFIDENCE.NORM(0.05,2,30)", _
        "CONFIDENCE.T(0.05,2,30)", "COVARIANCE.P(A1:A10,B1:B10)", "CHISQ.DIST.RT(3,4)", _
        "CHISQ.DIST(3,4,TRUE)", "CHISQ.INV.RT(0.2,4)", "CHISQ.INV(0.2,4)", "CHISQ.TEST(B1:B5,D1:D5)", _
        "F.DIST.RT(1.5,3,8)", "F.DIST(1.5,3,8,TRUE)", "F.INV.RT(0.1,3,8)", "F.INV(0.1,3,8)", _
        "T.DIST.2T(1.5,8)", "T.DIST.RT(1.5,8)", "T.DIST.RT(-1.5,8)", "T.DIST(-1.5,8,TRUE)", _
        "T.DIST(1.5,8,TRUE)", "T.INV(0.2,8)", "T.INV(0.8,8)", "T.INV.2T(0.2,8)", _
        "T.TEST(A1:A10,B1:B10,2,1)", "F.TEST(A1:A10,B1:B10)", "Z.TEST(A1:A10,1)", _
        "GAMMALN.PRECISE(4.5)", "ERF.PRECISE(0.5)", "ERFC.PRECISE(0.5)", "BETA.DIST(0.4,2,3,TRUE)", _
        "BETA.INV(0.5,2,3)", "HYPGEOM.DIST(1,4,8,20,FALSE)", "NEGBINOM.DIST(3,5,0.4,FALSE)")
        Equivalent07 ws, CStr(f)
    Next
    For Each f In Array("NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,3,1))", _
        "NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,3,1),1,DATE(2026,2,2))", _
        "WORKDAY.INTL(DATE(2026,1,1),30)", "WORKDAY.INTL(DATE(2026,1,1),30,""0000011"")", _
        "CEILING.PRECISE(4.3)", "CEILING.PRECISE(-4.3,2)", "CEILING.MATH(-4.3,2)", "CEILING.MATH(7.1,-3)", _
        "ISO.CEILING(4.3,0.5)", "FLOOR.PRECISE(-4.3,2)", "FLOOR.MATH(-4.3)", "FLOOR.MATH(7.9,2)", _
        "CEILING.MATH(4.3,0)", "IFNA(MATCH(99,A1:A10,0),-1)", "IFNA(MATCH(A3,A1:A10,0),-1)", _
        "XOR(A1>0,B1>0)", "XOR(TRUE,FALSE,TRUE)", "XOR(FALSE,0)", "DAYS(DATE(2026,3,1)+0.7,DATE(2026,1,1)+0.2)", _
        "DAYS(DATE(2026,1,1)+0.2,DATE(2026,3,1)+0.7)", "COT(0.7)", "CSC(0.7)", "SEC(0.7)", "COTH(0.7)", _
        "CSCH(0.7)", "SECH(0.7)", "ACOT(-2)", "ACOTH(3)", "GAUSS(0.8)", "PHI(0.8)", _
        "PDURATION(0.05,100,200)", "RRI(10,100,200)", "PERMUTATIONA(3.7,2)")
        Equivalent07 ws, CStr(f)
    Next

    ' MAXIFS/MINIFS: Excel 2016 here has no MAXIFS, so the Excel 2007 form is
    ' compared with the Excel 2010 form (AGGREGATE); text, an error and no match included
    ws.Range("E1:E10").Value = Application.Transpose(Array("a", "b", "a", "c", "a", "b", "a", "c", "a", "b"))
    ws.Range("A12").Value = "text"
    ws.Range("A13").Formula = "=1/0"
    ws.Range("E12:E13").Value = "a"
    For Each f In Array("MAXIFS(A1:A13,E1:E13,""a"")", "MINIFS(A1:A13,E1:E13,""a"")", _
        "MAXIFS(A1:A10,B1:B10,"">2"")", "MINIFS(A1:A10,B1:B10,""<=2.5"",E1:E10,""<>c"")", _
        "MAXIFS(A1:A10,E1:E10,""zzz"")", "MINIFS(A1:A10,D1:D10,4)")
        Dim n07 As String, n10 As String, a As Variant, b As Variant
        DowngradeFormula "=" & f, n07, note, False, False, TARGET_2007
        DowngradeFormula "=" & f, n10, note, False, False, TARGET_2010
        a = ws.Evaluate(Mid$(n10, 2))
        b = ws.Evaluate(Mid$(n07, 2))
        Check "value for Excel 2007: " & f, (Not IsError(a) And Not IsError(b)) And a = b, _
              "Excel 2010 form " & CStr(a) & ", Excel 2007 form " & CStr(b) & "  (" & n07 & ")"
    Next

    ' ISOWEEKNUM: every day from late 2020 to early 2027 (several year boundaries)
    For d = CLng(DateSerial(2020, 12, 20)) To CLng(DateSerial(2027, 1, 10))
        st = DowngradeFormula("=ISOWEEKNUM(" & d & ")", nf, note, False, False, TARGET_2007)
        If st <> DG_CONVERTED Or ws.Evaluate(Mid$(nf, 2)) <> ws.Evaluate("ISOWEEKNUM(" & d & ")") Then
            bad = bad + 1
            If firstBad = "" Then firstBad = Format$(CDate(d), "yyyy-mm-dd")
        End If
    Next
    Check "ISOWEEKNUM for every day 2020-12-20 to 2027-01-10", (bad = 0), bad & " wrong, first " & firstBad
    wb.Close SaveChanges:=False
End Sub

Private Sub Equivalent07(ByVal ws As Worksheet, ByVal f As String)
    Dim nf As String, note As String, st As Long, a As Variant, b As Variant, ok As Boolean
    st = DowngradeFormula("=" & f, nf, note, False, False, TARGET_2007)
    If st <> DG_CONVERTED Then
        Check "value for Excel 2007: " & f, False, "status " & st & "  " & note
        Exit Sub
    End If
    a = ws.Evaluate(f)
    b = ws.Evaluate(Mid$(nf, 2))
    If IsError(a) Or IsError(b) Then
        ok = (IsError(a) And IsError(b))
        If ok Then ok = (CStr(a) = CStr(b))
    ElseIf VarType(a) = vbBoolean Or VarType(b) = vbBoolean Then
        ok = (VarType(a) = VarType(b) And a = b)
    Else
        ok = (Abs(a - b) <= 0.000000001 * Application.Max(1, Abs(a)))
    End If
    Check "value for Excel 2007: " & f, ok, "original " & CStr(a) & ", converted " & CStr(b) & "  (" & nf & ")"
End Sub

Private Sub Converted07(ByVal f As String, ByVal expected As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, False, TARGET_2007)
    Check "2007: " & f, (st = DG_CONVERTED And nf = expected), "status " & st & ", got: " & nf & "  " & note
End Sub

Private Sub Deferred07(ByVal f As String, ByVal noteFragment As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, False, TARGET_2007)
    Check "2007: " & f, (st = DG_DEFERRED And nf = f And InStr(note, noteFragment) > 0), _
          "status " & st & ", got: " & nf & "  note: " & note
End Sub

Private Sub Unchanged07(ByVal f As String)
    Dim nf As String, note As String, st As Long
    st = DowngradeFormula(f, nf, note, False, False, TARGET_2007)
    Check "2007: " & f, (st = DG_UNCHANGED And nf = f), "status " & st & ", got: " & nf & "  " & note
End Sub
