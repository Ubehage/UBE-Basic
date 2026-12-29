VERSION 5.00
Object = "{6BF52A50-394A-11D3-B153-00C04F79FAA6}#1.0#0"; "wmp.dll"
Begin VB.Form FarForm
   Caption         =   "Far"
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin WMPLibCtl.WindowsMediaPlayer Player
      Height          =   2175
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4575
   End
   Begin VB.Timer Opener
      Enabled         =   0   'False
      Interval        =   10
      Left            =   1800
      Top             =   3000
   End
   Begin VB.Timer Driver
      Interval        =   3000
      Left            =   2400
      Top             =   3000
   End
End
Attribute VB_Name = "FarForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal Text As LongPtr, ByVal Count As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As LongPtr) As Long
Private mStep As Long
Private mClosed As Boolean

Private Sub Opener_Timer()
    Opener.Enabled = False
    Player.ShowPropertyPages
    mClosed = True
End Sub

Private Sub Driver_Timer()
    Dim s As String
    mStep = mStep + 1
    Select Case mStep
    Case 1
        AppActivate Caption
        Opener.Enabled = True
    Case 2
        s = String$(100, 0)
        s = Left$(s, GetWindowTextW(GetForegroundWindow(), StrPtr(s), 100))
        Say "      the dialog: " & s
        Check "it is another window, and this one waits", (GetForegroundWindow() <> hWnd) & "," & IsWindowEnabled(hWnd) & "," & mClosed, "True,0,False"
        SendKeys "{ESC}", False          ' not waiting: the key is for the dialog's own loop, not for this program's DoEvents
    Case 3
        Check "Esc closes it", mClosed & "," & IsWindowEnabled(hWnd), "True,1"
        Say Good & " good, " & Wrong & " wrong"
        Unload Me
    End Select
End Sub
