Attribute VB_Name = "TextRead"
Option Explicit
' Text as numbers (CDbl, CSng, CInt, CLng, CBool, Val, and a String where a number is wanted): VB6 and UBE
' compile this same file, and their outputs are compared (vb6-lang/measure/m96-text-read holds VB6's). A
' result is the bits of a Double or the number of an error. VB6 reads text by the PC's settings, "," as the
' decimal character where it was run, so L swaps "," and "." for it; Val always reads ".".

Private Type TwoLongs
    Lo As Long
    Hi As Long
End Type
Private Type OneDouble
    V As Double
End Type

Private S1 As Long
Private S2 As Long

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function L(ByVal T As String) As String
#If UBE Then
    L = T
#Else
    L = Replace(Replace(Replace(T, ".", "~"), ",", "."), "~", ",")
#End If
End Function

Private Function DB(ByVal D As Double) As String
    Dim x As OneDouble, y As TwoLongs
    x.V = D
    LSet y = x
    DB = y.Hi & "," & y.Lo
End Function

Private Function Dbl(ByVal T As String) As String
    On Error GoTo Failed
    Dbl = DB(CDbl(L(T)))
    Exit Function
Failed:
    Dbl = "e" & Err.Number
End Function

Private Function Sng(ByVal T As String) As String
    Dim s As Single
    On Error GoTo Failed
    s = L(T)
    Sng = DB(s)
    Exit Function
Failed:
    Sng = "e" & Err.Number
End Function

Private Function Vl(ByVal T As String) As String
    On Error GoTo Failed
    Vl = DB(Val(T))
    Exit Function
Failed:
    Vl = "e" & Err.Number
End Function

Private Function Bol(ByVal T As String) As String
    On Error GoTo Failed
    Bol = CStr(CBool(L(T)))
    Exit Function
Failed:
    Bol = "e" & Err.Number
End Function

Private Function Whole(ByVal T As String) As String
    On Error GoTo Failed
    Whole = CStr(CLng(L(T)))
    Exit Function
Failed:
    Whole = "e" & Err.Number
End Function

Private Sub Show(ByVal T As String)
    W "[" & T & "] " & Dbl(T) & " " & Sng(T) & " " & Vl(T) & " " & Bol(T) & " " & Whole(T)
End Sub

' One operator: a String with a number, or two Strings.
Private Function Op(ByVal Which As Long, ByVal S As String, ByVal D As Double, ByVal T As String) As String
    Dim b As Boolean, i As Integer, r As Double, n As Long
    On Error GoTo Failed
    i = 3: b = True
    Select Case Which
    Case 1: r = S + D
    Case 2: r = D + S
    Case 3: r = S - D
    Case 4: r = S * D
    Case 5: r = S / D
    Case 6: r = S \ 2
    Case 7: r = S Mod 3
    Case 8: r = S - T
    Case 9: r = S * T
    Case 10: r = S / T
    Case 11: r = S \ T
    Case 12: r = -S
    Case 13: r = Not S
    Case 14: r = S And 6
    Case 15: r = S Or T
    Case 16: r = S Xor i
    Case 17: r = (S = D)
    Case 18: r = (D < S)
    Case 19: r = (S >= i)
    Case 20: r = (S = b)
    Case 21: If S Then r = 1
    Case 22: b = S: r = b
    Case 23: r = b And S
    Case 24: For n = S To T: r = r + n: Next
    Case 25: i = S: r = i
    Case 26: r = (b = S)
    Case 27: r = S + i
    Case 28: r = i / S
    End Select
    Op = DB(r)
    Exit Function
Failed:
    Op = "e" & Err.Number
End Function

Private Sub Ops(ByVal S As String, ByVal D As Double, ByVal T As String)
    Dim i As Long, r As String
    For i = 1 To 28
        r = r & " " & Op(i, L(S), D, L(T))
    Next
    W "ops " & S & "/" & T & ":" & r
End Sub

Private Function Rand(ByVal N As Long) As Long
    S1 = (S1 * 171) Mod 30269
    S2 = (S2 * 172) Mod 30307
    Rand = (S1 + S2) Mod N
End Function

Private Sub Randoms()
    Dim i As Long, j As Long, n As Long, t As String, p As Long
    S1 = 77: S2 = 1999
    For i = 1 To 900
        n = Rand(20) + 1
        If i Mod 9 = 0 Then n = n + 20
        p = Rand(n + 1)
        t = ""
        For j = 1 To n
            If j - 1 = p And p > 0 Then t = t & "."
            t = t & Chr$(48 + Rand(10))
        Next
        If i Mod 3 = 0 Then t = t & "E" & (Rand(80) - 40)
        If i Mod 10 = 0 Then t = t & "E" & (Rand(600) - 300)
        W t & " " & Dbl(t) & " " & Sng(t) & " " & Vl(t)
    Next
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Show "": Show " ": Show "0": Show "-0": Show "0.0": Show "-0.0": Show "1": Show "2.5": Show "-2.5": Show "2.5-": Show "(2.5)"
    Show ".5": Show "5.": Show ".": Show "-": Show "+": Show "+1": Show "1+": Show "--1": Show "-(1)": Show "(-1)": Show "(1": Show "1)"
    Show " 1.5 ": Show "- 1.5": Show "1.5 -": Show "1 2 3": Show vbTab & "7" & vbTab: Show "7" & vbCrLf
    Show "1,234.5": Show "1,2,3": Show "1,": Show "1.5,": Show "1,,2": Show "1.,5": Show "1.2,3,4": Show "1,e3": Show "1.5,e3": Show "1, 5": Show ",5": Show "1.2,3": Show "1.2.3": Show "12abc": Show "abc": Show "1e3": Show "1E+3": Show "1E-3"
    Show "1d3": Show "1D-2": Show "1E": Show "1E+": Show "E5": Show "1E5.5": Show "1E400": Show "1E-400": Show "-1E400": Show "1E39": Show "1E-46"
    Show "1.7976931348623157E308": Show "1.7976931348623158E308": Show "1.7976931348623159E308": Show "4.9E-324": Show "2.4E-324": Show "2.5E-324"
    Show "2.2250738585072011E-308": Show "3.4028235E38": Show "3.4028236E38": Show "3.40282356779733E38": Show "1E99999999999"
    Show "0E99999999999": Show "9007199254740993": Show "9007199254740992.99999": Show "9007199254740993.00001": Show "16777217": Show "0.0001645554"
    Show "1.00000005960464477539062": Show "1.00000005960464477539063": Show "1.00000005960464477539061"
    Show "&HFF": Show "&hff": Show "&HFFFF": Show "&H8000": Show "&H10000": Show "&HFFFFFFFF": Show "&H80000000": Show "&H7FFFFFFF": Show "&H": Show "&"
    Show "&HG": Show "&H1G": Show "&O17": Show "&17": Show "&O8": Show "&18": Show "&O177777": Show "&HFFFF&": Show "&HFFFF%": Show "&O17&"
    Show "-&HFF": Show "&H-1": Show " &H1F ": Show "&H 1F": Show "&H1 F": Show "&HFF.5": Show "&H1E+2"
    Show "5%": Show "5&": Show "5!": Show "5#": Show "5@": Show "1.5%": Show "1.5&": Show "1.5!": Show "0.1!": Show "1.5#": Show "1.5@": Show "1.23456@"
    Show "1.23450@": Show "40000%": Show "3000000000&": Show "1E39!": Show "1E15@": Show "1E3%": Show "1.5E1%": Show "1E-1%": Show "5^": Show "5% 3": Show "5%x"
    Show "0.12345678901234567@": Show "-32768%": Show "-32769%": Show "5!!": Show "5 %": Show "-5%"
    Show "True": Show "False": Show "true": Show "FALSE": Show "#TRUE#": Show "#FALSE#": Show "#True#": Show "Tru": Show "Yes"
    Show "5" & Chr$(0) & "6": Show "INF": Show "NaN": Show "1.#INF": Show "$5": Show "0x10": Show "1/2": Show "1:30": Show "5 5": Show "1 E3": Show "1E 3": Show "1E3 -"
    Show "123456789012345678901234567890": Show "00000000000000000000000000000001": Show "0.00000000000000000000000000000000000000000000000000000001"
    Ops "5", 2, "3": Ops "2.5", 5, "4": Ops "-7.5", 1.5, "2": Ops "0", 0, "1": Ops "abc", 1, "2": Ops "3", 3, "abc": Ops "True", -1, "1": Ops "False", 0, "True"
    Ops "", 1, "1": Ops "5000000000", 2, "3": Ops "1E300", 1E+300, "1E300": Ops " 4 ", 4, "&H10"
    Randoms
End Sub
