VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UdtObj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' An object kept in user-defined types: Terminate shows when the last one lets it go.
Public Name As String
Private Sub Class_Terminate()
    ObjsGone = ObjsGone + 1
    If Not Quiet Then Console.WriteLine "bye " & Name
End Sub
