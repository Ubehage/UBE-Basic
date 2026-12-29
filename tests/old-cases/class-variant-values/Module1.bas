Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Private Sub Report(ByVal Where As String)
  Console.WriteLine "  " & Where & " " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim V As Variant
  Dim N As Long
  Dim S As String
  Dim B As Boolean
  On Error Resume Next
  Set V = New Class2
  B = IsNumeric(V)
  Report "IsNumeric " & B
  N = Len(V)
  Report "Len " & N
  Select Case V
    Case 1
      Console.WriteLine "  case 1"
    Case Else
      Console.WriteLine "  case else"
  End Select
  Report "Select"
  B = IsEmpty(V)
  Report "IsEmpty " & B
  B = IsNull(V)
  Report "IsNull " & B
  B = IsDate(V)
  Report "IsDate " & B
  S = CStr(V)
  Report "CStr"
  If V Then Console.WriteLine "  if true"
  Report "If"
  S = Left$(V, 1)
  Report "Left$"
  Set V = Nothing
  B = IsNumeric(V)
  Report "IsNumeric Nothing " & B
  N = Len(V)
  Report "Len Nothing " & N
  Dim W As Variant
  W = V
  Report "W = V Nothing " & VarType(W)
  N = V
  Report "N = V Nothing"
  S = "a" & V
  Report "a & V Nothing"
  N = V + 1
  Report "V + 1 Nothing"
  Console.WriteLine "  " & (V = V)
  Report "V = V Nothing"
  Console.WriteLine "end"
End Sub
