VERSION 5.00
Begin VB.UserControl Dial 
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   855
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3015
   ScaleHeight     =   855
   ScaleWidth      =   3015
End
Attribute VB_Name = "Dial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mValue As Long

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    mValue = NewValue
    Refresh
End Property

Private Sub UserControl_Paint()
    CurrentX = 120: CurrentY = 240
    Print Shown(mValue)
End Sub
