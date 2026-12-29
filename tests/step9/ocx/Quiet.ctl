VERSION 5.00
Begin VB.UserControl Quiet
   BackColor       =   &H00C0FFC0&
   CanGetFocus     =   0   'False
   ClientHeight    =   480
   ClientWidth     =   480
   InvisibleAtRuntime=   -1  'True
   ScaleHeight     =   480
   ScaleWidth      =   480
   ToolboxBitmap   =   "Quiet.ctx":0000
End
Attribute VB_Name = "Quiet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public Function Twice(ByVal N As Long) As Long
    Twice = 2 * N
End Function
