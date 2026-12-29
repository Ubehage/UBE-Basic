Attribute VB_Name = "Module1"
Option Explicit

Private Calls As String

Private Function Part(ByVal Name As String, ByVal Value As Long) As Long
  Calls = Calls & Name
  Part = Value
End Function

Private Function Fails() As Long
  Calls = Calls & "F"
  Err.Raise 11
End Function

Private Sub Try(ByVal Title As String, C As Variant)
  Dim R As Variant
  On Error Resume Next
  R = IIf(C, "yes", "no")
  If (Err.Number <> 0) Then
    Console.WriteLine Title & " err " & CStr(Err.Number)
  Else
    Console.WriteLine Title & " " & R
  End If
End Sub

Sub Main()
  Dim R As Variant
  Dim L As Long
  Dim S As String
  Dim O As Class1
  Dim P As Class1
  Dim X As Object

  Console.Show
  R = IIf(True, 1, 2.5)
  Console.WriteLine "types " & CStr(R) & " " & CStr(VarType(R)) & " " & CStr(VarType(IIf(False, 1, 2.5))) & " " & CStr(VarType(IIf(1 > 2, "a", 3&)))
  Calls = ""
  L = IIf(Part("c", 1) = 1, Part("t", 10), Part("f", 20))
  Console.WriteLine "both " & CStr(L) & " " & Calls
  Calls = ""
  On Error Resume Next
  L = 7
  L = IIf(True, 5, Fails())
  Console.WriteLine "fails " & CStr(L) & " " & CStr(Err.Number) & " " & Calls
  Err.Clear
  On Error GoTo 0
  Try "true", True
  Try "false", False
  Try "five", 5
  Try "zero", 0
  Try "half", 0.4
  Try "strtrue", "True"
  Try "strfalse", "false"
  Try "strnum", "3"
  Try "strbad", "abc"
  Try "empty", Empty
  Try "null", Null
  Try "minus", -1
  R = IIf(True, Null, 1)
  Console.WriteLine "nullpart " & IsNull(R)
  R = IIf(False, 1, Empty)
  Console.WriteLine "emptypart " & IsEmpty(R)
  S = IIf(True, "text", 1)
  L = IIf(False, "text", "42")
  Console.WriteLine "stores " & S & " " & CStr(L)
  On Error Resume Next
  L = 3
  L = IIf(True, "abc", 1)
  Console.WriteLine "badstore " & CStr(L) & " " & CStr(Err.Number)
  Err.Clear
  L = 3
  L = IIf("abc", 1, 2)
  Console.WriteLine "iifbad " & CStr(L) & " " & CStr(Err.Number)
  Err.Clear
  On Error GoTo 0
  Set O = New Class1
  O.Name = "first"
  Set P = New Class1
  P.Name = "second"
  Set X = IIf(False, O, P)
  Console.WriteLine "object " & X.Name
  Set X = IIf(True, O, Nothing)
  Console.WriteLine "object2 " & X.Name
  Console.WriteLine "nested " & IIf(True, IIf(False, "a", "b"), "c")
  Console.WriteLine "concat " & IIf(1 < 2, "less", "more") & "!"
End Sub
