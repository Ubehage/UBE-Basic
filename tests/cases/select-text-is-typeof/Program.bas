Attribute VB_Name = "Program"
Option Explicit

'Is and TypeOf give a Boolean, as a Boolean function does: a String Case "True" matches, and a Variant holds 11.
Sub Main()
  Dim O As Object, V As Variant, S As String
  Console.Show
  On Error Resume Next
  S = "x"
  Select Case (O Is Nothing)
    Case "True": Console.WriteLine "is true"
    Case Else: Console.WriteLine "is else"
  End Select
  Set O = New Thing
  Select Case (TypeOf O Is Thing)
    Case "True": Console.WriteLine "typeof true"
    Case Else: Console.WriteLine "typeof else"
  End Select
  Select Case (Not IsNumeric(S))
    Case "True": Console.WriteLine "not isnumeric true"
    Case Else: Console.WriteLine "not isnumeric else"
  End Select
  Select Case (IsEmpty(S) Or (S = "x"))
    Case "True": Console.WriteLine "or call true"
    Case Else: Console.WriteLine "or call else"
  End Select
  V = (O Is Nothing)
  Console.WriteLine "vartype is " & VarType(V) & " " & VarType(O Is Nothing)
  V = (TypeOf O Is Thing)
  Console.WriteLine "vartype typeof " & VarType(V)
  Console.WriteLine "err " & Err.Number
End Sub
