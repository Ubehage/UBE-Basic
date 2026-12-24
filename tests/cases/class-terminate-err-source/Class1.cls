VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

'Class_Terminate changes Err's source and help in four ways (Mode).
Public Mode As Long

Private Sub Class_Terminate()
  Console.WriteLine "  in terminate: [" & Err.Source & "] [" & Err.HelpFile & "] [" & Err.HelpContext & "]"
  If (Mode = 1) Then GoTo Raising
  If (Mode = 2) Then
    Err.Source = String$(1000, "s")
    Err.HelpFile = String$(1000, "h")
    Err.HelpContext = 77
  End If
  If (Mode = 3) Then Err.Clear
  Exit Sub
Raising:
  'Its own handler takes the error: one that left Class_Terminate would end the program (VB6, 0.0.300).
  On Error GoTo Caught
  Err.Raise 1000, "inside", , "in.hlp", 5
Caught:
End Sub
