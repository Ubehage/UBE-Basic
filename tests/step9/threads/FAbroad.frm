VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeMany.ocx"
Begin VB.Form FAbroad 
   Caption         =   "Abroad"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   Begin UbeMany.Many Many1 
      Height          =   600
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   1200
   End
End
Attribute VB_Name = "FAbroad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents mBell As Token

Private Sub Form_Load()
    Set mBell = Many1.Bell
End Sub

' Both want the lock that who causes them holds.
Private Sub Many1_Changed(ByVal NewValue As Long)
    TakeLock NewValue
End Sub

Private Sub mBell_Rang(ByVal Number As Long)
    TakeLock Number
End Sub
