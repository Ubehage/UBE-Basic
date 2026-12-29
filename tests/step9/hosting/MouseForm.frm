VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeKnobs.ocx"
Begin VB.Form MouseForm 
   BorderStyle     =   0  'None
   Caption         =   "Mouse"
   ClientHeight    =   4500
   ClientLeft      =   3000
   ClientTop       =   2250
   ClientWidth     =   7500
   StartUpPosition =   0  'Manual
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "form"
      Top             =   120
      Width           =   1500
   End
   Begin UbeKnobs.Knob Knob1 
      Height          =   1500
      Left            =   150
      TabIndex        =   1
      Top             =   600
      Width           =   3000
      Caption         =   "free"
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   2055
      Left            =   3600
      TabIndex        =   2
      Top             =   600
      Width           =   3300
      Begin UbeKnobs.Knob Knob2 
         Height          =   1500
         Left            =   150
         TabIndex        =   3
         Top             =   300
         Width           =   3000
         Caption         =   "framed"
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   2400
      Top             =   3600
   End
End
Attribute VB_Name = "MouseForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mNotes As String

' X, Y: pixels in the form.
Private Sub At(ByVal X As Long, ByVal Y As Long, Optional ByVal Clicks As Boolean = True)
    MouseAt Left / Screen.TwipsPerPixelX + X, Top / Screen.TwipsPerPixelY + Y, Clicks
End Sub

Private Function Notes() As String
    Notes = mNotes
    mNotes = ""
End Function

Private Sub Timer1_Timer()
    Dim s As String
    Timer1.Enabled = False
    ' (the text box of a Knob is at 8,64 in it, its button at 105,64)
    At 40, 115
    Check "a click into its text", ActiveControl.Name, "Knob1"
    SendKeys "{HOME}q", True
    Settle 0.3
    Check "and typing there", Left$(Knob1.Text, 1) & Left$(Text1.Text, 1), "qf"
    s = Notes
    At 140, 115
    Check "a click on its button", Knob1.Value & Notes, "1"
    At 100, 50
    Check "a click on its own area", Notes, "Knob1 clicked "
    At 40, 18
    Check "back to the form", ActiveControl.Name & "," & Notes, "Text1,"
    SendKeys "{HOME}w", True
    Settle 0.3
    Check "and typing there", Left$(Knob1.Text, 1) & Left$(Text1.Text, 1), "qw"
    At 390, 137
    Check "in a frame", ActiveControl.Name & Knob2.Value, "Knob21"
    Text1.SetFocus
    Frame1.Enabled = False
    At 390, 137
    Check "in a disabled frame", ActiveControl.Name & Knob2.Value, "Text11"
    Frame1.Enabled = True
    At 390, 137
    Check "enabled again", ActiveControl.Name & Knob2.Value, "Knob22"
    BackColor = &HC0E0FF
    Frame1.Visible = False
    Settle 0.2
    At 390, 137
    Check "in a hidden frame", CStr(Knob2.Value), "2"
    Frame1.Visible = True
    Settle 0.2
    At 390, 137
    Check "shown again", CStr(Knob2.Value), "3"
    Say Good & " good, " & Wrong & " wrong"
    Text1.Width = 3000
    Text1.Text = Good & " good, " & Wrong & " wrong"
    Settle 4
    Unload Me
End Sub

Private Sub Knob1_Click()
    mNotes = mNotes & "Knob1 clicked "
End Sub
