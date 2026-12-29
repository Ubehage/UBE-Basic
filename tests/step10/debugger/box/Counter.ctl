VERSION 5.00
Begin VB.UserControl Counter 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   ScaleHeight     =   600
   ScaleWidth      =   2400
   Begin VB.CommandButton More 
      Caption         =   "0"
      Height          =   495
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   2175
   End
End
Attribute VB_Name = "Counter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' A control made with -debug.
Option Explicit

Public Event Counted(ByVal Total As Long)
Private mTotal As Long

Private Sub More_Click()
    Count 1
End Sub

Public Sub Count(ByVal By As Long)
    mTotal = mTotal + By
    More.Caption = CStr(mTotal)
    RaiseEvent Counted(mTotal)
End Sub

Public Property Get Total() As Long
    Total = mTotal
End Property
