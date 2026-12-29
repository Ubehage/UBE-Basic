VERSION 5.00
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.Form WaitForm 
   Caption         =   "Waiting"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   Begin VB.Label Told 
      Caption         =   ""
      Height          =   2700
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4200
   End
   Begin SysInfoLib.SysInfo One 
      Left            =   600
      Tag             =   "first"
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo Many 
      Index           =   0
      Left            =   600
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo Many 
      Index           =   3
      Left            =   1800
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
End
Attribute VB_Name = "WaitForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' A program that only waits in its message loop: the events must wake it (waiting.sh).
Private mAsked As Long
Private Sub Say(ByVal Text As String)
    Console.WriteLine Format$(Now, "hh:nn:ss") & " " & Text
    Told.Caption = Told.Caption & Text & vbCrLf
End Sub
Private Sub Form_Load()
    Console.Show
    Say "Load, " & Many.Count & " in the array, " & One.Tag
End Sub
Private Sub One_TimeChanged()
    Say "One_TimeChanged"
End Sub
Private Sub Many_TimeChanged(Index As Integer)
    Say "Many_TimeChanged " & Index
End Sub
Private Sub Many_SessionEnding(Index As Integer, ByVal Reason As Integer, Cancel As Boolean)
    mAsked = mAsked + 1
    Say "Many_SessionEnding " & Index & ", reason " & Reason
    If mAsked <= 2 And Index = 3 Then Cancel = True
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Say "QueryUnload " & UnloadMode
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Say "Unload"
End Sub
