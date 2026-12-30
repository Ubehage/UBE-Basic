VERSION 5.00
Begin VB.UserControl Disc
   BackColor       =   &H000000FF&
   BackStyle       =   0  'Transparent
   Windowless      =   -1  'True
   ForeColor       =   &H00FFFFFF&
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
End
Attribute VB_Name = "Disc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' Round, by its mask, with a hole in it.
Public Event Click()

Private Sub UserControl_Initialize()
    AutoRedraw = True
    BackColor = vbMagenta: Cls
    FillStyle = 0
    FillColor = vbBlack
    Circle (50, 50), 45, vbBlack
    FillColor = vbMagenta
    Circle (50, 70), 12, vbMagenta
    MaskColor = vbMagenta
    Set MaskPicture = Image
    BackColor = vbRed: Cls
    AutoRedraw = False
End Sub

Private Sub UserControl_Paint()
    CurrentX = 0: CurrentY = 30
    Print "a line of text that is wide"
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub

Public Property Get Color() As Long
    Color = BackColor
End Property

Public Property Let Color(ByVal NewColor As Long)
    BackColor = NewColor
End Property

Public Property Get Handle() As Long
    Handle = CLng(hWnd)
End Property
