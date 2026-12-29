Attribute VB_Name = "Module1"
Option Explicit

Private Type Holder
  Name As String
  Values() As Long
End Type

Private Property Get Values() As Long()
  ReDim Values(1 To 3)
End Property

Private Static Function Growing() As Long()
  Dim N As Long
  N = N + 1
  ReDim Growing(1 To N)
End Function

Private Sub TakeInto(A() As Long)
  A = Module2.Squares(2)
End Sub

Private Sub Touch(ByRef X As Long, A() As Long)
  A = Squares(4)
End Sub

Sub Main()
  Dim A() As Long
  Dim S() As String
  Dim F(1 To 3) As Long
  Dim H As Holder
  Dim T(1 To 2) As Holder
  Dim M As Maker

  Console.Show
  A = Values
  Console.WriteLine "property " & CStr(UBound(A))
  A = Module2.Squares(3)
  Console.WriteLine "other module " & CStr(A(3))
  A = Squares(4)
  Console.WriteLine "without module " & CStr(A(4))
  Set M = New Maker
  M.Prefix = "n"
  S = M.Names(2)
  Console.WriteLine "class " & S(1) & " " & S(2)
  A = M.Sizes
  Console.WriteLine "class property " & CStr(UBound(A))
  H.Values = Squares(2)
  Console.WriteLine "member " & CStr(H.Values(2))
  T(2).Values = Squares(3)
  Console.WriteLine "element member " & CStr(T(2).Values(3))
  A = Growing()
  A = Growing()
  Console.WriteLine "static " & CStr(UBound(A))
  ReDim A(1 To 2)
  TakeInto A
  Console.WriteLine "parameter " & CStr(UBound(A)) & " " & CStr(A(2))
  On Error Resume Next
  Touch A(1), A
  Console.WriteLine "locked " & CStr(Err.Number) & " " & CStr(UBound(A))
  Err.Clear
  TakeInto F
  Console.WriteLine "fixed " & CStr(Err.Number) & " " & CStr(UBound(F))
  Err.Clear
End Sub
