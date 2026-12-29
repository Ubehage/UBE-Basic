Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Keep As Kid
Public Kept(1 To 2) As Kid
Public Holder As Kid
Public Failing As Boolean

Sub Main()
  Dim K As Kid
  Dim I As Long

  Console.Show
  Set Holder = New Kid
  Failing = True
  On Error Resume Next
  For I = 1 To 4
    Err.Clear
    Set K = New Kid
    Console.WriteLine "error " & CStr(Err.Number) & ", nothing " & (K Is Nothing)
  Next I
  On Error GoTo 0
  Failing = False
  Console.WriteLine "kept " & Keep.Name & " " & Kept(1).Name & " " & Holder.Other.Name
  Set Keep = Nothing
  Console.WriteLine "keep let go"
  Set Kept(1) = Nothing
  Console.WriteLine "kept let go"
  Set Holder.Other = Nothing
  Console.WriteLine "holder let go"
  Console.WriteLine "end of Main"
End Sub
