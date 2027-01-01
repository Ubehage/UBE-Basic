VERSION 5.00
Begin VB.GtkForm LGtk
   Caption         =   "Loops, a form of GTK"
   ClientHeight    =   3000
   ClientLeft      =   7200
   ClientTop       =   1500
   ClientWidth     =   6000
   Begin VB.GtkTextBox Text1
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   5400
   End
   Begin VB.GtkLabel Label1
      Caption         =   "a label"
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   1000
      Width           =   5400
   End
   Begin VB.GtkTimer Works
      Enabled         =   0   'False
      Interval        =   10
      Left            =   0
      Top             =   0
   End
   Begin VB.GtkTimer Later
      Enabled         =   0   'False
      Interval        =   500
      Left            =   0
      Top             =   0
   End
   Begin VB.GtkTimer Ends
      Enabled         =   0   'False
      Interval        =   2500
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "LGtk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mFrom As Double
Private mStarted As Boolean

Private Sub Works_Timer()
    Static n As Long
    n = n + 1
    Label1.Caption = "set by a timer " & n
End Sub

Private Sub Later_Timer()
    Later.Enabled = False
    SendKeys "{TAB}{ENTER}", False
End Sub

' (The first tick: it has been shown and drawn.)
Public Sub EndsSoon()
    mStarted = False
    Ends.Enabled = True
End Sub

Private Sub Ends_Timer()
    If Not mStarted Then mStarted = True: mFrom = Cpu(): Exit Sub
    Ends.Enabled = False
    Rest "a modal form of GTK", Cpu() - mFrom, 2500
    Unload Me
End Sub
