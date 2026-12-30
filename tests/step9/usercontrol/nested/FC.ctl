VERSION 5.00
Begin VB.UserControl FC
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ControlContainer=   -1  'True
   ScaleHeight     =   900
   ScaleWidth      =   1500
End
Attribute VB_Name = "FC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mName As String

Private Sub UserControl_InitProperties()
    mName = Ambient.DisplayName
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mName = Ambient.DisplayName
    Tell mName & " read"
End Sub

Private Sub UserControl_Show()
    Tell mName & " show"
End Sub

Private Sub UserControl_Hide()
    Tell mName & " hide"
End Sub

Private Sub UserControl_Terminate()
    Dim s As String
    On Error Resume Next
    Tell mName & " terminate"
    s = s & " contained " & ContainedControls.Count: Note s, "ContainedControls"
    s = s & " hwnd " & (UserControl.hWnd <> 0): Note s, "hWnd"
    Tell "   " & s
End Sub
