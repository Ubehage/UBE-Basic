VERSION 5.00
Begin VB.Form FBreak 
   Caption         =   "Breaks"
   ClientHeight    =   3600
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   6000
   Begin BreaksIt.Meter Meter1 
      Height          =   500
      Left            =   200
      TabIndex        =   5
      Top             =   2800
      Width           =   2500
   End
   Begin VB.OptionButton Many 
      Caption         =   "0"
      Height          =   300
      Index           =   0
      Left            =   200
      TabIndex        =   2
      Top             =   1300
      Width           =   1200
   End
   Begin VB.OptionButton Many 
      Caption         =   "1"
      Height          =   300
      Index           =   1
      Left            =   200
      TabIndex        =   3
      Top             =   1700
      Width           =   1200
   End
   Begin VB.OptionButton Many 
      Caption         =   "2"
      Height          =   300
      Index           =   2
      Left            =   200
      TabIndex        =   4
      Top             =   2100
      Width           =   1200
   End
   Begin VB.ListBox List1 
      Height          =   2400
      Left            =   3000
      TabIndex        =   1
      Top             =   200
      Width           =   2700
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   200
      TabIndex        =   0
      Top             =   200
      Width           =   2500
   End
   Begin VB.Label Label1 
      Caption         =   "label"
      Height          =   300
      Left            =   200
      Top             =   800
      Width           =   2500
   End
End
Attribute VB_Name = "FBreak"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Text1_Change()
    Select Case What
    Case "quiet"
        On Error Resume Next
        Err.Raise 11
        What = "handled " & Err.Number
    Case "event": Say "End in an event": End
    Case "unload": What = "": Unload Me
    Case "error": What = "": Err.Raise 1000, , "from the event"
    End Select
End Sub

Private Sub Meter1_Changed(ByRef Value As Long)
    If Value = 7 Then Value = 70
End Sub

' The program's own procedures, with arguments of all kinds.
Friend Sub Fill(A() As Long, S As Spot, V As Variant)
    A(1) = A(1) + 1
    ReDim Preserve A(0 To 4)
    S.Name = S.Name & "!": S.X = 4: S.Many(1) = 7
    V = Array("one", "two")
    Label1.Caption = S.Name
End Sub
