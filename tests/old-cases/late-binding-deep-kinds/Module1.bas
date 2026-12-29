Attribute VB_Name = "Module1"
'A member that calls itself through late binding without end runs out of stack, for several kinds of
'parameters: error 28 (VB6: Out of stack space) always reaches the caller, also when the stack runs out in the
'part that passes the arguments, and the program goes on.
Option Explicit

'Calls the member Down of O through late binding with the arguments of its Kind, and writes Err.Number.
Private Sub Deep(ByVal Name As String, ByVal Kind As String, ByVal O As Object)
  Dim L As Long

  On Error Resume Next
  Select Case Kind
    Case "double"
      L = O.Down(0#, O)
    Case "byref"
      L = O.Down(0&, O)
    Case "variant"
      L = O.Down(0&, O)
    Case Else
      L = O.Down(0&, O, "a", 1)
  End Select
  Console.WriteLine Name & ": err " & CStr(Err.Number) & " " & CStr(L)
End Sub

Sub Main()
  Console.Show
  Deep "double", "double", New KidDouble
  Deep "byref", "byref", New KidByRef
  Deep "variant", "variant", New KidVariant
  Deep "more", "more", New KidMore
  Deep "double again", "double", New KidDouble
End Sub
