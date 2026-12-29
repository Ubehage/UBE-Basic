Option Explicit

Private Type Holder
  V As Variant
  Items(2) As Variant
End Type

Function Make(ByVal Text As String) As Variant
  Make = CDec(Text)
End Function

Function Main() As Long
  Dim V As Variant, W As Variant, X As Variant, A() As Variant, B() As Variant, I As Long, S As String, D As Double, L As Long, R As Holder, R2 As Holder, T(1) As Holder
  ReDim A(3)
  For I = 1 To 200000
    V = CDec("-0.0000000000000000000000000001")
    W = V
    A(I Mod 4) = W
    R.V = A((I + 1) Mod 4)
    R.Items(I Mod 3) = CDec("79228162514264337593543950335")
    V = CDec("79228162514264337593543950335")
    R2 = R
    X = Make("-12345678901234567890.123456789")
    W = "t" & I
    T(I Mod 2).Items(0) = X
    B = A
    ReDim Preserve B(5)
    X = Array(V, X, CDec(I))
    S = CStr(X(1)) & CStr(X(0))
    D = CDbl(X(1))
    L = CLng(CDec(I & ".5"))
    If (X(0) > X(1)) Then L = (L + 1)
    W = CDec(CCur(I) / 4)
    W = (((X(1) * CDec("3.5")) + CDec(I)) / 7) - X(1)
    W = -W
    S = Format(X(1), "0.00") & CStr(Round(X(1), 3)) & CStr(Int(W)) & CStr(Fix(X(1))) & CStr(Abs(X(1))) & CStr(Sgn(X(1)))
    W = (CDec(I) \ 7) + (CDec(I) Mod 7) + (CDec("1.5") ^ 2)
    V = Empty
  Next I
  If (CStr(A(0)) = "-0.0000000000000000000000000001") Then Main = (Main + 1)
  If (CStr(T(0).Items(0)) = "-12345678901234567890.123456789") Then Main = (Main + 2)
  If (CStr(X(2)) = "200000") Then Main = (Main + 4)
End Function
