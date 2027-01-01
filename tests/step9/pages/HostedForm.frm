VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeDials.ocx"
Begin VB.Form HostedForm
   Caption         =   "Hosted"
   ClientHeight    =   2700
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3300
   ScaleHeight     =   2700
   ScaleWidth      =   3300
   Begin UbeDials.Dial Dial1
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2775
      Caption         =   "hosted"
      Value           =   7
   End
   Begin VB.CommandButton Button
      Caption         =   "0"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Timer Opener
      Enabled         =   0   'False
      Interval        =   10
      Left            =   1800
      Top             =   1800
   End
   Begin VB.Timer Driver
      Interval        =   900
      Left            =   2400
      Top             =   1800
   End
End
Attribute VB_Name = "HostedForm"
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

Private Sub Button_Click()
    Button.Caption = Val(Button.Caption) + 1
End Sub

' The keys go to the dialog, whose own loop has to see them: nothing here handles messages meanwhile, and the next step looks.
Private Sub Press(ByVal Keys As String)
    SendKeys Keys, False
End Sub

' A click in the dialog: on Windows it is in the corner, over this form; on Linux, where it knows nothing of this form's place, in the
' middle of the screen.
Private Sub InDialog(ByVal X As Long, ByVal Y As Long)
#If Linux Then
    X = X + (Screen.Width / Screen.TwipsPerPixelX - 398) \ 2 - 8
    Y = Y + (Screen.Height / Screen.TwipsPerPixelY - 304) \ 2
#End If
    MouseAt X, Y, True
End Sub

Private Sub Driver_Timer()
    Dim s As String
    mStep = mStep + 1
    If Command$ = "slow" Then Driver.Interval = 2000
    Select Case mStep
    Case 1
        s = Dial1.Notes
#If Not Linux Then
        MouseAt 540, 15, True                  ' (only the program in front may put the dialog in front, and the keys go there)
#End If
        Opener.Enabled = True
    Case 2
        Check "it opens", Dial1.Notes & " " & mClosed, "Initialize Selection1 False"
        AppActivate "Property Pages"
        Press "%c{HOME}+{END}far"
    Case 3
        Press "%v{HOME}+{END}8"
    Case 4
        ' the tab Color
        InDialog 93, 49
        Check "a click on another tab applies", Dial1.Notes & " " & Dial1.Caption & " " & Dial1.Value, "Apply:True far 8"
    Case 5
        ' the red square
        InDialog 149, 158
        Press "%a"
    Case 6
        Check "a click on a color", Hex$(Dial1.BackColor), "FF"
        ' the button of the form that waits: below the dialog, or beside it
        Me.Move 420 * Screen.TwipsPerPixelX, 0
        Settle 0.3
        MouseAt 420 + 50, 165, True
        Check "the form behind it waits", Button.Caption, "0"
        AppActivate "Property Pages"
    Case 7
        Press "{ESC}"
    Case 8
        Check "Cancel", mClosed & " " & Dial1.Notes, "True Apply:False Terminate"
        MouseAt 420 + 50, 165, True
        Check "the form can be used again", Button.Caption, "1"
        Say Good & " good, " & Wrong & " wrong"
    Case 9
        Unload Me
    End Select
End Sub
