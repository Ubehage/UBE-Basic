Attribute VB_Name = "Desktop"
Option Explicit

' (MsgBox of one system)
Public Function MsgBox(Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional Title As Variant, _
    Optional HelpFile As Variant, Optional Context As Variant) As VbMsgBoxResult
    Console.WriteLine "a box for " & AppTitle() & ": " & Prompt
    MsgBox = vbOK
End Function
