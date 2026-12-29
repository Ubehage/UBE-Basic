Attribute VB_Name = "TLog"
Option Explicit
Private mText As String
Public Sub Note(ByVal s As String)
    mText = mText & s & "|"
End Sub
Public Function TakeLog() As String
    TakeLog = mText
    mText = ""
End Function
