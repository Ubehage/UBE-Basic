Attribute VB_Name = "Module1"
Option Explicit

'LastError's description is never copied and never leaks: 100,000 rounds that replace it, give it Err's text,
'let Err set a new one (LastError keeps the old one as its own) and run a Class_Terminate whose text
'LastError keeps. Each round's texts are 400 bytes or more, so a leak would pass 64 MB. Main gives 2 when
'LastError ends as it should.

Private Sub RaiseText(ByVal Turn As Long)
  Err.Raise 1000, , (String$(200, "r") & CStr(Turn))
End Sub

Function Main() As Long
  On Error Resume Next
  Dim Turn As Long
  Dim Z As Long
  Dim X As Long
  Dim K As Kid

  For Turn = 1 To 100000
    RaiseText Turn
    Err.Description = String$(200, "d")
    Err.Clear
    X = (1 \ Z)
    RaiseText Turn
    Set K = New Kid
    Set K = Nothing
  Next Turn
  If ((LastError.Number = 1001) And (LastError.Description = String$(200, "t"))) Then Main = 1
  RaiseText 7
  If (LastError.Description = (String$(200, "r") & "7")) Then Main = (Main + 1)
End Function
