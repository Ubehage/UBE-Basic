Attribute VB_Name = "Module1"
'Every way an error is raised (Err.Raise, also in a handler and in a Function in an expression, a
'missing DLL, a Class_Initialize that raises, a late call of a missing member), under a layer that raises
'nothing itself: the error goes up through the layer (and MiddleValue) to Main's Resume Next, as in VB6 (0.0.300;
'before: the layer's statement failed and it went on); and straight to a handler.
Option Explicit

Private Declare Function NoSuchCall Lib "ube-no-such-library.dll" (ByVal X As Long) As Long
Private Steps As String

Private Sub Note(ByVal Text As String)
  Steps = Steps & Text
End Sub

Private Sub LeafRaise()
  Note "a"
  Err.Raise 5
  Note "b"
End Sub

Private Sub LeafHandlerRaise()
  On Error GoTo Failed
  Note "a"
  Err.Raise 6
  Note "b"
  Exit Sub
Failed:
  Note "h"
  Err.Raise 7, , "from the handler"
  Note "c"
End Sub

Private Function LeafValue() As Long
  Note "a"
  Err.Raise 9
  LeafValue = 3
End Function

Private Sub LeafLibrary()
  Note "a"
  Call NoSuchCall(1)
  Note "b"
End Sub

Private Sub Middle(ByVal Kind As Long)
  Dim V As Long
  Dim O As Object
  Dim K As Kid
  Note "m"
  Select Case Kind
    Case 1
      Call LeafRaise
    Case 2
      Call LeafHandlerRaise
    Case 3
      V = LeafValue() + 1
    Case 4
      Call LeafLibrary
    Case 5
      Set K = New Kid
    Case 6
      Set O = New Pal
      V = O.Missing(1)
  End Select
  Note "n"
End Sub

Private Function MiddleValue(ByVal Kind As Long) As Long
  Call Middle(Kind)
  MiddleValue = Len(Steps)
End Function

Private Sub Direct(ByVal Kind As Long)
  On Error GoTo Caught
  Select Case Kind
    Case 1
      Call LeafRaise
    Case 3
      Note CStr(LeafValue())
    Case 4
      Call LeafLibrary
  End Select
  Note "d"
  Exit Sub
Caught:
  Note "c" & CStr(Err.Number)
End Sub

Sub Main()
  On Error Resume Next
  Dim Kind As Long
  Dim L As Long
  Console.Show
  For Kind = 1 To 6
    Steps = ""
    Err.Clear
    Call Middle(Kind)
    Note "z"
    Console.WriteLine CStr(Kind) & " " & Steps & " " & CStr(Err.Number)
    Steps = ""
    Err.Clear
    L = -1
    L = MiddleValue(Kind) * 10
    Note "z"
    Console.WriteLine CStr(Kind) & " value " & Steps & " " & CStr(L) & " " & CStr(Err.Number)
  Next Kind
  For Kind = 1 To 4
    Steps = ""
    Err.Clear
    Call Direct(Kind)
    Console.WriteLine CStr(Kind) & " direct " & Steps & " " & CStr(Err.Number)
  Next Kind
End Sub
