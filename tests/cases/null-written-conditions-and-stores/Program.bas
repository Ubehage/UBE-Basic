Attribute VB_Name = "Program"
Option Explicit
Sub Show(ByVal T As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine T & ": err " & Err.Number
  ElseIf IsNull(V) Then
    Console.WriteLine T & ": " & VarType(V) & " Null"
  Else
    Console.WriteLine T & ": " & VarType(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Dim L As Long
  Dim S As String
  Console.Show
  On Error Resume Next
  L = 5: L = -Null: Console.WriteLine "L = -Null: err " & Err.Number & " L " & L: Err.Clear
  L = 5: L = Null + 1: Console.WriteLine "L = Null + 1: err " & Err.Number & " L " & L: Err.Clear
  S = "k": S = Null & "x": Console.WriteLine "S = Null & x: err " & Err.Number & " S " & S: Err.Clear
  L = 0: If Null Then L = 1 Else L = 2
  Console.WriteLine "If Null: err " & Err.Number & " L " & L: Err.Clear
  L = 0: If -Null Then L = 1 Else L = 2
  Console.WriteLine "If -Null: err " & Err.Number & " L " & L: Err.Clear
  L = 0: If Not Null Then L = 1 Else L = 2
  Console.WriteLine "If Not Null: err " & Err.Number & " L " & L: Err.Clear
  L = 0: If Null = 1 Then L = 1 Else L = 2
  Console.WriteLine "If Null = 1: err " & Err.Number & " L " & L: Err.Clear
  L = 0
  Select Case Null
  Case 1
    L = 1
  Case Else
    L = 2
  End Select
  Console.WriteLine "Select Null: err " & Err.Number & " L " & L: Err.Clear
  L = 0
  Select Case -Null
  Case 1
    L = 1
  Case Else
    L = 2
  End Select
  Console.WriteLine "Select -Null: err " & Err.Number & " L " & L: Err.Clear
  L = 0
  Do While Null
    L = L + 1
    If L > 3 Then Exit Do
  Loop
  Console.WriteLine "Do While Null: err " & Err.Number & " L " & L: Err.Clear
  Console.WriteLine "WriteLine Null & x: " & (Null & "x")
  Console.WriteLine "end"
End Sub
