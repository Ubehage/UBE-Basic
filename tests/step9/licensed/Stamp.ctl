VERSION 5.00
Begin VB.UserControl Stamp
   BackColor       =   &H0080FF80&
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   60
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
End
Attribute VB_Name = "Stamp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Sub UserControl_Paint()
    Line (3, 3)-(ScaleWidth - 4, ScaleHeight - 4), vbBlack, B
    CurrentX = 12: CurrentY = 20
    Print "licensed: " & Ambient.DisplayName
End Sub

Public Property Get Word() As String
    Word = "stamp"
End Property
