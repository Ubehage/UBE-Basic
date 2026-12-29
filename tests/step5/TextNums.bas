Attribute VB_Name = "TextNums"
Option Explicit
' Single and Double as text (CStr, & and Str$): VB6 and UBE compile this same file, and their outputs are
' compared (vb6-lang/measure/m95-number-text holds VB6's). A line is the bits of a Double, its text, Str$
' of it, and the text of it as a Single when it is one. VB6 writes the PC's decimal character, "," where it
' was run; it is written as "." here.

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

Private Sub Show(ByVal D As Double)
    Dim x As OneDouble, y As TwoLongs, t As String, s As Single
    x.V = D
    LSet y = x
    t = y.Hi & "," & y.Lo & " " & Replace(CStr(D), ",", ".") & " " & Str$(D)
    If Abs2(D) < 1E+38 And Abs2(D) > 1E-37 Then
        s = D
        t = t & " " & Replace("" & s, ",", ".") & " " & Str$(s)
    End If
    W t
End Sub

Private Function Abs2(ByVal D As Double) As Double
    If D < 0 Then Abs2 = -D Else Abs2 = D
End Function

' 0 to 65535
Private Function Rand16() As Long
    S1 = (S1 * 171) Mod 30269
    S2 = (S2 * 172) Mod 30307
    Rand16 = ((S1 Mod 256) * 256) Or (S2 Mod 256)
End Function

Private Function Bits(ByVal Hi As Long, ByVal Lo As Long) As Double
    Dim x As OneDouble, y As TwoLongs
    y.Hi = Hi: y.Lo = Lo
    LSet x = y
    Bits = x.V
End Function

Sub Main(): Console.Show
    Dim i As Long, d As Double, hi As Long
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Show 0: Show 0.5: Show -0.5: Show 1.5: Show 0.1: Show 100: Show 123456.789: Show -1E+15
    Show 999999999999999#: Show 1E+15: Show 1E+16: Show 123456789012345#: Show 1234567890123445#
    Show 9999999: Show 1E+7: Show 12345678: Show 0.99999999999999989: Show 0.9999999: Show 0.99999999
    Show 1 / 3: Show 1 / 30: Show 1 / 300: Show 2 / 3: Show 1E+100: Show 1.5E+300: Show 1E-100: Show -1.5E-300
    Show 1.7976931348623157E+308: Show 2.2250738585072014E-308: Show 4.9406564584124654E-324
    Show 10000000000001449984#: Show 10000000000004349952#: Show 0.000015: Show 0.0000015: Show 1.5E-7
    d = 1
    For i = 1 To 20: d = d / 10: Show d: Next
    d = 1
    For i = 1 To 20: d = d * 10: Show d: Show d + 1: Next
    d = 12345
    For i = 1 To 25: d = d / 10: Show d: Next
    ' halves of the last digit
    For i = 1 To 20: Show 100000000000000.5 + i: Show 1000000000000005# + 10 * i: Show 1000000.5 + i: Next
    ' any bits
    S1 = 1234: S2 = 4321
    For i = 1 To 700
        hi = Rand16() - 32768
        If (hi And 32752) <> 32752 Then Show Bits(hi * 65536 + Rand16(), (Rand16() - 32768) * 65536 + Rand16())
    Next
    ' ordinary sizes
    For i = 1 To 700
        ' (in two steps: VB6 calls the right one of two functions in a Double expression first)
        d = Rand16() * 65536#
        d = d + Rand16()
        hi = Rand16() Mod 4
        If hi = 1 Then d = d / 1000 Else If hi = 2 Then d = d / 7 Else If hi = 3 Then d = d / 100000000
        Show d
    Next
End Sub
