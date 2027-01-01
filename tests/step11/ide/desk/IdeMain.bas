Attribute VB_Name = "IdeMain"
' In the place of the IDE's start.
Option Explicit

Public Const IDE_NAME As String = "UBE"
Public Work As Session
Public OptTrap As Long
Public OptFace As String
Public OptPoints As Single

' No box is ever shown.
Public Function MsgBox(ByVal Text As String, Optional ByVal Buttons As Long, Optional ByVal Title As String) As Long
    Console.WriteLine "BOX: " & Text
    MsgBox = vbOK
End Function
