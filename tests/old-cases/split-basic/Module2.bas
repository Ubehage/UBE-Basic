Attribute VB_Name = "Module2"
Option Explicit
Option Base 1

Public Sub BaseOne()
  Dim A() As String
  A = Split("a,b,c", ",")
  Console.WriteLine "5b " & CStr(LBound(A)) & " " & CStr(UBound(A)) & " " & A(0)
  A = Split("")
  Console.WriteLine "5d " & CStr(LBound(A)) & " " & CStr(UBound(A))
End Sub
