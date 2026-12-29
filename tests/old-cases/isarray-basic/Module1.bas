Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  A As Long
  B As String
  V(2) As Long
End Type

Private Fixed(3) As Long
Private Calls As Long

Private Function Count(ParamArray Args() As Variant) As String
  Count = CStr(IsArray(Args)) & " " & CStr(IsArray(Args(0)))
End Function

Private Function Make() As Long()
  Dim R() As Long
  Calls = Calls + 1
  ReDim R(1)
  Make = R
End Function

Sub Main()
  Dim D() As Long
  Dim S(2) As String
  Dim P(1) As Pair
  Dim One As Pair
  Dim V As Variant
  Dim O As Object
  Dim L As Long
  Console.Show
  Console.WriteLine "fixed " & CStr(IsArray(Fixed))
  Console.WriteLine "dynamic unallocated " & CStr(IsArray(D))
  ReDim D(4)
  Console.WriteLine "dynamic " & CStr(IsArray(D))
  Console.WriteLine "strings " & CStr(IsArray(S))
  Console.WriteLine "element " & CStr(IsArray(D(1))) & " " & CStr(IsArray(S(0)))
  Console.WriteLine "long " & CStr(IsArray(L))
  Console.WriteLine "string " & CStr(IsArray("abc"))
  Console.WriteLine "number " & CStr(IsArray(5))
  Console.WriteLine "empty " & CStr(IsArray(V))
  V = Null
  Console.WriteLine "null " & CStr(IsArray(V))
  V = 5
  Console.WriteLine "variant number " & CStr(IsArray(V))
  V = "x"
  Console.WriteLine "variant string " & CStr(IsArray(V))
  Console.WriteLine "nothing " & CStr(IsArray(O))
  Console.WriteLine "paramarray " & Count(1, 2)
  Console.WriteLine "split " & CStr(IsArray(Split("a b")))
  Console.WriteLine "function " & CStr(IsArray(Make())) & " " & CStr(Calls)
  Console.WriteLine "named " & CStr(IsArray(VarName:=D))
  Console.WriteLine "type " & TypeName(IsArray(D))
  Console.WriteLine "record member " & CStr(IsArray(One.V)) & " " & CStr(IsArray(P(1).V))
  Console.WriteLine "no parentheses " & CStr(IsArray(Make)) & " " & CStr(Calls)
  IsArray D
  Call IsArray(D)
  IsArray Make()
  IsArray V
  Console.WriteLine "statements " & CStr(Calls)
  If IsArray(D) Then Console.WriteLine "in an If"
  Console.WriteLine "not " & CStr(Not IsArray(D)) & " " & CStr(IsArray(D) And IsArray(L))
End Sub
