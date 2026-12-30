VERSION 5.00
Begin VB.Form HelpForm
   Caption         =   "Help of a page"
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin HelpPages.Dial Dial1
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2775
      Caption         =   "first"
      Value           =   7
   End
   Begin VB.Timer Opener
      Enabled         =   0   'False
      Interval        =   10
      Left            =   240
      Top             =   3000
   End
   Begin VB.Timer Driver
      Interval        =   2500
      Left            =   840
      Top             =   3000
   End
End
Attribute VB_Name = "HelpForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mStep As Long
Private mClosed As Boolean

Private Sub Opener_Timer()
    Opener.Enabled = False
    mClosed = False
    Dial1.ShowPropertyPages
    mClosed = True
End Sub

' The help comes up in a window of its own: look at the screen. It is opened twice, by the button and by F1.
Private Sub Driver_Timer()
    mStep = mStep + 1
    Select Case mStep
    Case 1: Opener.Enabled = True
    Case 2
        AppActivate "Property Pages"
        SendKeys "+{TAB}", True                 ' from the page to the tabs,
    Case 3
        SendKeys "+{TAB}", True                 ' and to the button Help
    Case 4
        Say "the button"
        SendKeys " ", True
    Case 5
        AppActivate "Property Pages"
        SendKeys "%c", True
        Say "F1"
        SendKeys "{F1}", True
    Case 7
        ' the page Font has no help
        AppActivate "Property Pages"
        SendKeys "%c^{TAB}", True
    Case 9
        AppActivate "Property Pages"
        SendKeys "{ESC}", True
    Case 10
        Say "closed: " & mClosed
        Unload Me
    End Select
End Sub
