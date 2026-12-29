VERSION 5.00
Begin VB.Form Panel 
   Caption         =   "A form of the DLL"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4200
   LinkTopic       =   "Panel"
   ScaleHeight     =   1800
   ScaleWidth      =   4200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Closer 
      Enabled         =   0   'False
      Interval        =   700
      Left            =   3600
      Top             =   1200
   End
   Begin VB.Timer Clock 
      Interval        =   100
      Left            =   3600
      Top             =   720
   End
   Begin VB.CommandButton Press 
      Caption         =   "Press"
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   1815
   End
   Begin VB.TextBox Answer 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Text            =   "typed"
      Top             =   360
      Width           =   3615
   End
   Begin VB.Label Note 
      Caption         =   "shown by UbeParts.dll"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   960
      Width           =   3615
   End
End
Attribute VB_Name = "Panel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If Linux Then
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Flags As Long) As Long
#End If

Public Result As String
Public Ticks As Long, Clicks As Long

Private Sub Form_Load()
    #If Linux Then
    #Else
    SetWindowPos Me.hWnd, -1, 0, 0, 0, 0, 3           ' (in front of the console, so that it can be seen)
    #End If
End Sub

Private Sub Clock_Timer()
    Ticks = Ticks + 1
End Sub

Private Sub Press_Click()
    Clicks = Clicks + 1
End Sub

Private Sub Closer_Timer()
    Result = Answer.Text & " " & Me.Visible
    Unload Me
End Sub
