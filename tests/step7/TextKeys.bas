Attribute VB_Name = "TextKeys"
' StrComp in every order of text against Windows' own sort keys (LCMapStringEx), with random texts. On Linux it prints the same
' sums, to be compared with Windows' output.
Option Explicit
#If Win32 Then
Private Declare Function LCMapStringW Lib "kernel32" (ByVal Lcid As Long, ByVal Flags As Long, ByVal Src As LongPtr, ByVal N As Long, _
    ByVal Dst As LongPtr, ByVal Room As Long) As Long
#End If
Private mSeed As Long

Private Function Rn(ByVal N As Long) As Long
    mSeed = (mSeed * 214013^ + 2531011^) And &H7FFFFFFF
    Rn = (mSeed \ 65536) Mod N
End Function

Private Function Unit(ByVal Kind As Long, ByVal Block As Long) As Long
    Dim z As Long
    z = Kind
    If z = 5 Then z = Rn(5)
    Select Case z
    Case 0: Unit = AscW(Mid$("aAbBcChHdDzZsSlLgGyYnNjJtToOuUeEiI'-", Rn(36) + 1, 1))
    Case 1: Unit = &HC0 + Rn(400)
    Case 2: If Rn(3) = 0 Then Unit = &H300 + Rn(40) Else Unit = 97 + Rn(26)
    Case 3: Unit = Block * 256 + Rn(256)
    Case Else: Unit = Rn(2) * 32768 + Rn(32768)
    End Select
    ' what Windows orders without a rule: old Korean letters, characters for private use
    If (Unit >= &H1100& And Unit < &H1200&) Or (Unit >= &HA960& And Unit < &HA980&) Or (Unit >= &HD7B0& And Unit < &HF900&) Then Unit = 120
End Function

Private Function Text(ByVal Kind As Long) As String
    Dim k As Long, b As Long
    b = Rn(256)
    For k = 1 To Rn(9) + 1
        Text = Text & ChrW$(Unit(Kind, b))
    Next
End Function

#If Win32 Then
Private Function KeyOf(S As String, ByVal Lcid As Long, B() As Byte) As Long
    KeyOf = LCMapStringW(Lcid, &H30401, StrPtr(S), Len(S), VarPtr(B(0)), 1000)
End Function

Private Function ByWindows(A As String, B As String, ByVal Lcid As Long) As Long
    Static x(0 To 999) As Byte, y(0 To 999) As Byte
    Dim n As Long, m As Long, k As Long
    n = KeyOf(A, Lcid, x)
    m = KeyOf(B, Lcid, y)
    For k = 0 To IIf(n < m, n, m) - 1
        If x(k) <> y(k) Then ByWindows = Sgn(CLng(x(k)) - y(k)): Exit Function
    Next
    ByWindows = Sgn(n - m)
End Function
#End If

Private Function Codes(S As String) As String
    Dim k As Long
    For k = 1 To Len(S): Codes = Codes & " " & Hex$(AscW(Mid$(S, k, 1))): Next
End Function

Public Sub Main(): Console.Show
    Dim L As Variant, id As Variant, k As Long, a As String, b As String, r As Long, sum As Long, bad As Long, total As Long, n As Long
    L = Array(&H3&, &H4&, &H5&, &H6&, &HA&, &HB&, &HC&, &HE&, &HF&, &H11&, &H12&, &H14&, &H15&, &H17&, _
        &H18&, &H19&, &H1A&, &H1B&, &H1C&, &H1E&, &H1F&, &H20&, &H22&, &H24&, &H25&, &H26&, &H27&, &H29&, _
        &H2A&, &H2C&, &H2E&, &H2F&, &H39&, &H3A&, &H3B&, &H3F&, &H42&, &H44&, &H4D&, &H51&, &H52&, &H53&, _
        &H54&, &H59&, &H5A&, &H5F&, &H61&, &H62&, &H63&, &H65&, &H6D&, &H73&, &H75&, &H7A&, &H7C&, &H7E&, _
        &H80&, &H81&, &H83&, &H85&, &H404&, &H40A&, &H83B&, &H1007F&, &H10407&, &H1040E&, &H10437&, &H20804&, &H30404&, &H40404&, _
        &H40411&, &H50804&)
    n = 3000
    If Trim$(Command$) <> "" Then n = CLng(Command$)
    For Each id In L
        mSeed = 1: sum = 0: bad = 0
        For k = 1 To n
            a = Text(k Mod 6)
            If k Mod 3 = 0 Then
                ' the same text with one other unit
                b = a: Mid$(b, Rn(Len(b)) + 1, 1) = ChrW$(Unit(k Mod 6, 0))
            Else
                b = Text(k Mod 6)
            End If
            r = StrComp(a, b, id)
            sum = (sum * 31^ + r + 1) And &HFFFFFF
#If Win32 Then
            If r <> ByWindows(a, b, id) Then
                bad = bad + 1
                If bad <= 3 Then Console.WriteLine "  " & Hex$(id) & ":" & Codes(a) & " |" & Codes(b) & " | " & r
            End If
#End If
        Next
        total = total + bad
        Console.WriteLine Hex$(id) & " " & Hex$(sum) & IIf(bad = 0, "", " wrong " & bad)
    Next
    Console.WriteLine "wrong: " & total
End Sub
