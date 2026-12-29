Option Explicit

Private Type Holder
  V As Variant
  Items(2) As Variant
  Name As String
End Type

Private Kept As Variant

Function Make(ByVal Text As String) As Variant
  Make = CDec(Text)
End Function

Sub Twice(V As Variant)
  V = CDec(CStr(V) & "1")
End Sub

Function Seen(ByVal V As Variant) As String
  V = CDec("-9")
  Seen = TypeName(V)
End Function

Function Listed(ParamArray Items() As Variant) As String
  Dim I As Long
  For I = 0 To UBound(Items)
    Listed = Listed & " " & TypeName(Items(I)) & ":" & Items(I)
  Next I
End Function

Sub Main()
  Dim V As Variant, W As Variant, A() As Variant, B() As Variant, X As Variant, I As Long, R As Holder, R2 As Holder, T(1) As Holder
  Console.Show
  On Error Resume Next
  V = CDec("-0.0000000000000000000000000001")
  V = 5
  Console.WriteLine "overwritten " & TypeName(V) & " " & V
  V = CDec("79228162514264337593543950335")
  V = "text"
  V = CDec("-1.5")
  W = V
  V = CDec(2)
  Console.WriteLine "copy " & W & " " & V & " " & TypeName(W)
  ReDim A(3)
  A(1) = CDec("1.25"): A(2) = W
  ReDim Preserve A(5)
  B = A
  A(1) = CDec("-7.75")
  Console.WriteLine "array " & A(1) & " " & B(1) & " " & B(2) & " " & TypeName(B(2)) & " " & UBound(B)
  Erase A
  Console.WriteLine "erased " & B(1)
  X = B
  B(2) = Empty
  Console.WriteLine "held " & X(2) & " " & TypeName(X(1))
  R.V = CDec("3.5"): R.Items(1) = CDec("-0.25"): R.Name = "r"
  R2 = R
  R.V = "gone": R.Items(1) = 1
  T(1) = R2
  Console.WriteLine "record " & R2.V & " " & R2.Items(1) & " " & T(1).V & " " & TypeName(T(1).Items(1))
  V = CDec("12.5")
  Twice V
  Console.WriteLine "byref " & V & " " & Seen(V) & " " & V
  Console.WriteLine "function " & Make("0.5") & " " & TypeName(Make("1")) & " " & Len(Make("12.25"))
  Console.WriteLine "paramarray" & Listed(CDec("1.5"), V, Make("-2"))
  X = Array(CDec(1), CDec("2.5"), "x")
  Console.WriteLine "array function " & X(1) & " " & TypeName(X(0))
  Kept = CDec("99.99")
  Kept = Kept
  Console.WriteLine "module " & Kept
  V = CDec("1.25")
  Mid(V, 1, 1) = "9"
  Console.WriteLine "mid " & TypeName(V) & " " & V
  ReDim A(3)
  For I = 1 To 200000
    V = CDec("-0.0000000000000000000000000001")
    W = V
    A(I Mod 4) = W
    R.V = A((I + 1) Mod 4)
    V = CDec("79228162514264337593543950335")
    R2 = R
    X = Make("-12345678901234567890.123456789")
    W = "t" & I
    T(I Mod 2).Items(0) = X
  Next I
  Console.WriteLine "rounds " & A(0) & " " & W & " " & T(0).Items(0) & " " & R2.V
End Sub
