VERSION 5.00
Begin VB.Form FBack 
   Caption         =   "UBE back"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   1800
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2175
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   2520
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.Timer Timer1 
      Interval        =   250
      Left            =   240
      Top             =   1080
   End
End
Attribute VB_Name = "FBack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLast As String

Private Sub Form_Activate()
    Console.WriteLine "Activate"
End Sub

Private Sub Text2_GotFocus()
    Console.WriteLine "Text2 got the focus"
End Sub

Private Sub Text2_LostFocus()
    Console.WriteLine "Text2 lost it"
End Sub

Private Sub Timer1_Timer()
    Dim s As String
    s = "state " & WindowState & ", active form " & IIf(Screen.ActiveForm Is Nothing, "none", "FBack") & ", text " & Text1.Text & "/" & Text2.Text
    If s <> mLast Then Console.WriteLine s: mLast = s
End Sub
