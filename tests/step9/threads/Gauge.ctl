VERSION 5.00
Begin VB.UserControl Gauge 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   600
   ScaleWidth      =   1500
End
Attribute VB_Name = "Gauge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mAlive As Long
Private mValue As Long

Private Sub UserControl_Initialize()
    mAlive = 4711
    Made = AtomicAdd(MInner.Begun, 1)
End Sub

Private Sub UserControl_Terminate()
    mAlive = 0
    Made = AtomicAdd(MInner.Ended, 1)
End Sub

Public Property Get Value() As Long
    See
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    See
    mValue = NewValue
End Property

' It is used after its end.
Private Sub See()
    If mAlive <> 4711 Then Made = AtomicAdd(MInner.Dead, 1)
End Sub
