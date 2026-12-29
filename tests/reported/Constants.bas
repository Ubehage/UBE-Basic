Option Console
Option Explicit
Const L1 = Len("abc"), L2 = LenB("abc") + 1, A1 = Abs(-5), A2 = Abs(-5.5), I1 = Int(-5.5), I2 = Fix(-5.5), I3 = Int(5.7), I4 = Fix(5.2)
Const S1 = Sgn(-3), S2 = Sgn(0), S3 = Sgn(0.1), C1 = CLng(2.5), C2 = CByte("7"), C3 = CStr(5.5), C4 = CCur(1.23456), C5 = Int(CCur(-1.5)), C6 = CDbl("1.5")
Const D1 = Int(1E+20), D2 = Int(-0.5), D3 = Fix(-0.5), D4 = Abs(#1/2/1890#), B1 = CBool(3), Q = Int(-7), M1 = Fix(CCur(-1.5))
Enum E
    e1 = Len("abcd")
    e2
End Enum
Sub A(Optional ByVal n As Long = Len("abc"), Optional ByVal s As String = "x")
    Console.WriteLine n & s
End Sub
Sub Main()
    Dim v(Len("abc")) As Long, w(Abs(-2) To CInt(4.6)) As Byte
    Console.Show
    Console.WriteLine L1 & " " & L2 & " " & A1 & " " & A2 & " " & I1 & " " & I2 & " " & I3 & " " & I4
    Console.WriteLine S1 & " " & S2 & " " & S3 & " " & C1 & " " & C2 & " " & C3 & " " & C4 & " " & C5 & " " & C6
    Console.WriteLine D1 & " " & D2 & " " & D3 & " " & D4 & " " & B1 & " " & Q & " " & M1
    Console.WriteLine e1 & " " & e2 & " " & UBound(v) & " " & LBound(w) & " " & UBound(w)
    A: A 5: A , "y"
    Const lc = Abs(-L1)
    Console.WriteLine lc & " " & TypeName(A1) & " " & TypeName(I1) & " " & TypeName(L1)
End Sub
