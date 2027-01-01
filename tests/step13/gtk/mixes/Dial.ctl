VERSION 5.00
Begin VB.UserControl Dial 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   ScaleHeight     =   600
   ScaleWidth      =   1800
   Begin VB.TextBox Inner 
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "Dial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Turned(ByVal Value As String)

Public Property Get Value() As String
    Value = Inner.Text
End Property

Public Property Let Value(ByVal NewValue As String)
    Inner.Text = NewValue
End Property

Private Sub Inner_Change()
    RaiseEvent Turned(Inner.Text)
End Sub
