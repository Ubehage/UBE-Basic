Attribute VB_Name = "Module2"
Option Explicit
Public Function Sum(ParamArray A()) As Long
  On Error Resume Next
  Dim I As Long
  For I = 0 To UBound(A)
    Sum = Sum + A(I)
  Next I
End Function
Public Sub List(ByVal Title As String, ParamArray Items() As Variant)
  On Error Resume Next
  Console.WriteLine Title & " " & (UBound(Items) + 1) & " " & VarType(Items(0)) & " " & IsMissing(Items(1))
End Sub
