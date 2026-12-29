VERSION 5.00
Begin VB.Form PagesForm
   Caption         =   "Pages"
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin Pages.Dial Dial1
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2775
      Caption         =   "first"
      Value           =   7
   End
   Begin Pages.Bare Bare1
      Height          =   600
      Left            =   3600
      TabIndex        =   1
      Top             =   240
      Width           =   600
   End
   Begin VB.Timer Opener
      Enabled         =   0   'False
      Interval        =   10
      Left            =   240
      Top             =   3000
   End
   Begin VB.Timer Finder
      Enabled         =   0   'False
      Interval        =   1500
      Left            =   1440
      Top             =   3000
   End
   Begin VB.Timer Driver
      Interval        =   700
      Left            =   840
      Top             =   3000
   End
End
Attribute VB_Name = "PagesForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mStep As Long
Private mClosed As Boolean

' The dialog is modal: this timer opens it, and the other one goes on meanwhile, a step at a time.
Private Sub Opener_Timer()
    Opener.Enabled = False
    mClosed = False
    Dial1.ShowPropertyPages
    mClosed = True
End Sub

Private Sub Press(ByVal Keys As String)
    SendKeys Keys, True
    Settle 0.2
End Sub

Private Sub Driver_Timer()
    Dim s As String
    mStep = mStep + 1
    If Command$ = "slow" Then Driver.Interval = 2000
    Select Case mStep
    Case 1
        s = Dial1.Notes
        Opener.Enabled = True
    Case 2
        AppActivate "Property Pages"
        Check "it opens", Dial1.Notes & " " & mClosed, "Initialize Selection1 False"
    Case 3
        Press "%c{HOME}+{END}changed"
        Check "nothing applied yet", Dial1.Caption, "first"
        Press "%a"
        Check "Apply", Dial1.Notes & " " & Dial1.Caption & " " & mClosed, "Apply:True changed False"
    Case 4
        Press "%v{HOME}+{END}12"
        Press "{ENTER}"
    Case 5
        Check "OK", Dial1.Notes & " " & Dial1.Value & " " & mClosed, "Apply:True Terminate 12 True"
        Opener.Enabled = True
    Case 6
        Press "%v{HOME}+{END}13"
        Press "{ESC}"
    Case 7
        Check "Cancel", Dial1.Notes & " " & Dial1.Value & " " & mClosed, "Initialize Selection1 Terminate 12 True"
        Opener.Enabled = True
    Case 8
        Press "%v{HOME}+{END}14"
        Press "^{TAB}"
    Case 9
        Press "%s"
        Press "{HOME}+{END}24"
        Press "%u"
        Check "another tab applies, the font waits", Dial1.Notes & " " & Dial1.Value & " " & (Dial1.Font.Size = 24) & "," & Dial1.Font.Underline, "Initialize Selection1 Apply:True 14 False,False"
    Case 10
        Press "^{TAB}"
        Press "%r{HOME}+{END}255"
        Press "%g{HOME}+{END}128"
        Press "%b{HOME}+{END}0"
    Case 11
        Press "%a"
        Check "Apply on all pages", Dial1.Value & "," & CLng(Dial1.Font.Size) & "," & Dial1.Font.Underline & "," & Hex$(Dial1.BackColor), "14,24,True,80FF"
    Case 12
        Press "%p{DOWN}"
        Press "%s{DOWN}"
        Press "{TAB}{HOME}{DOWN}{DOWN}"
    Case 13
        Press "^{TAB}"
        Finder.Enabled = True
        Press "%b"
    Case 14
        Press "{ENTER}"
    Case 15
        Check "OK on all pages", Hex$(Dial1.ForeColor) & "," & Dial1.Picture.Type & "," & mClosed, "80000002,1,True"
        On Error Resume Next
        Bare1.ShowPropertyPages
        Check "a control without pages", CStr(Err.Number), "438"
        On Error GoTo 0
        Say Good & " good, " & Wrong & " wrong"
    Case 16
        Unload Me
    End Select
End Sub

' The dialog that asks for a file is up.
Private Sub Finder_Timer()
    Finder.Enabled = False
    Press App.Path & "/Dial.bmp"
    Settle 1
    Press "{ENTER}"
End Sub
