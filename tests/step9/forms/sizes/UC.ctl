VERSION 5.00
Begin VB.UserControl UC
   ClientHeight = 900
   ClientLeft = 0
   ClientTop = 0
   ClientWidth = 1500
   ScaleHeight = 900
   ScaleWidth = 1500
End
Attribute VB_Name = "UC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Function OwnWidth(ByVal V As Single) As String
    On Error Resume Next
    UserControl.Width = V
    OwnWidth = " " & Err.Number
End Function
Public Function OwnSize(ByVal V As Single) As String
    On Error Resume Next
    UserControl.Size V, UserControl.Height
    OwnSize = " " & Err.Number
End Function
