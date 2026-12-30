VERSION 5.00
Begin VB.Form FCover 
   BackColor       =   &H0000C000&
   Caption         =   "Cover"
   ClientHeight    =   2500
   ClientLeft      =   0
   ClientTop       =   1800
   ClientWidth     =   2500
   LinkTopic       =   "Form1"
   ScaleHeight     =   2500
   ScaleWidth      =   2500
   Begin VB.Timer Timer1 
      Interval        =   20
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "FCover"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Another program's window that goes over the form of FormThreads hold, and ends.
Option Explicit

Private Sub Timer1_Timer()
    Left = Left + 100
    If Left > 9000 Then Unload Me
End Sub
