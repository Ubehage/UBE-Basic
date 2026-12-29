Attribute VB_Name = "Module1"
Option Explicit

Private Trail As String

Private Function T(ByVal Tag As String, ByVal Value As Variant) As Variant
  Trail = Trail & Tag
  T = Value
End Function

Private Function TS(ByVal Tag As String, ByVal Value As String) As String
  Trail = Trail & Tag
  TS = Value
End Function

Private Sub RaiseNamed()
  Err.Raise Description:=TS("a", "named text"), Number:=T("b", 1000)
End Sub

Private Sub RaiseNumberOnly()
  Err.Raise Number:=1001
End Sub

Private Sub RaiseMixed()
  Err.Raise 1002, Description:="mixed"
End Sub

Private Sub RaiseOverflow()
  Err.Raise Description:=TS("a", "over"), Number:=T("b", 99999999999#)
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  RaiseNamed
  Console.WriteLine "named " & Trail & " " & CStr(Err.Number) & " " & Err.Description
  Trail = "": Err.Clear
  RaiseNumberOnly
  Console.WriteLine "number " & CStr(Err.Number) & " " & Err.Description
  Err.Clear
  RaiseMixed
  Console.WriteLine "mixed " & CStr(Err.Number) & " " & Err.Description
  Err.Clear
  RaiseOverflow
  Console.WriteLine "overflow " & Trail & " " & CStr(Err.Number)
End Sub
