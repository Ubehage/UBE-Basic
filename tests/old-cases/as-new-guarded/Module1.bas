Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Mode As Long
Public A() As New Kid
Public G As Holder

Sub Main()
  Console.Show
  On Error Resume Next
  ReDim A(1 To 2)
  Mode = 1
  Console.WriteLine "element " & A(1).Name & " " & Err.Number & " " & UBound(A)
  Err.Clear
  Mode = 3
  Console.WriteLine "erase " & A(2).Name & " " & Err.Number & " " & UBound(A)
  Err.Clear
  Mode = 2
  Set G = New Holder
  Console.WriteLine "field " & G.Inner.Name & " " & Err.Number
  Console.WriteLine "after " & (G Is Nothing)
  Mode = 0
  Erase A
  Console.WriteLine "end of main"
End Sub
