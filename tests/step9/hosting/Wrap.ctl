VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeKnobs.ocx"
Begin VB.UserControl Wrap 
   ClientHeight    =   1800
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   ScaleHeight     =   1800
   ScaleWidth      =   3600
   Begin UbeKnobs.Knob Inner 
      Height          =   1500
      Left            =   300
      TabIndex        =   0
      Top             =   150
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   2646
      Value           =   60
      Caption         =   "inside"
   End
End
Attribute VB_Name = "Wrap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Told(ByVal Value As Long)

Public Property Get Value() As Long
    Value = Inner.Value
End Property

Public Property Let Value(ByVal NewValue As Long)
    Inner.Value = NewValue
End Property

Public Property Get Around() As String
    Around = Inner.Around
End Property

Private Sub Inner_Changed(ByVal OldValue As Long, NewValue As Long)
    RaiseEvent Told(NewValue)
End Sub
