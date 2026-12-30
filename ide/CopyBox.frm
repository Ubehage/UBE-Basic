VERSION 5.00
Begin VB.Form CopyBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Change the Standard Library"
   ClientHeight    =   4110
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6900
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4110
   ScaleWidth      =   6900
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label About
      Height          =   480
      Left            =   180
      TabIndex        =   0
      Top             =   180
      UseMnemonic     =   0   'False
      Width           =   6540
   End
   Begin VB.OptionButton Way
      Caption         =   "&Copy the procedure into the project, and change it there"
      Height          =   300
      Index           =   0
      Left            =   180
      TabIndex        =   1
      Top             =   780
      Width           =   6540
   End
   Begin VB.Label More
      Height          =   960
      Index           =   0
      Left            =   465
      TabIndex        =   2
      Top             =   1095
      UseMnemonic     =   0   'False
      Width           =   6255
   End
   Begin VB.OptionButton Way
      Caption         =   "Make a copy of the whole &library for this project"
      Height          =   300
      Index           =   1
      Left            =   180
      TabIndex        =   3
      Top             =   2130
      Width           =   6540
   End
   Begin VB.Label More
      Height          =   480
      Index           =   1
      Left            =   465
      TabIndex        =   4
      Top             =   2445
      UseMnemonic     =   0   'False
      Width           =   6255
   End
   Begin VB.TextBox Place
      Height          =   315
      Left            =   465
      TabIndex        =   5
      Top             =   2970
      Width           =   6255
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   3870
      TabIndex        =   6
      Top             =   3540
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5340
      TabIndex        =   7
      Top             =   3540
      Width           =   1380
   End
End
Attribute VB_Name = "CopyBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The user begins to change the library from a project: where shall the change go?
Option Explicit

Private mAnswer As Long

' 1: the procedure is copied, 2: the library, into Folder; 0: cancelled. Name: the procedure, "": none; Why: why it cannot be copied; Needs: what comes
' with it. Own: the folder of the project's own library, "" when it has none: 2 opens that.
Public Function Ask(ByVal Name As String, ByVal Why As String, ByVal Needs As String, ByVal Own As String, ByRef Folder As String) As Long
    mAnswer = 0                               ' (a form keeps its variables when it is unloaded)
    Dress Me
    About.Caption = "The standard library is the same for all projects, so it is not changed from here."
    If Name <> "" Then Way(0).Caption = "&Copy " & Name & " into the project, and change it there"
    If Why <> "" Then
        More(0).Caption = Why
        Way(0).Enabled = False
    Else
        More(0).Caption = "The code of this project uses the copy. The library itself and other projects keep the original." & IIf(Needs = "", "", vbCrLf & "It needs these, which are copied with it: " & Needs & ".")
    End If
    If Own <> "" Then
        Way(1).Caption = "Open this project's own &library, and change it there"
        More(1).Caption = "The change counts for everything that uses " & Own & ", also for the library itself."
        Place.Visible = False
    Else
        More(1).Caption = "The project uses that copy from now on (Library= in its file), and everything in it can be changed. The copy is made in:"
        Place.Text = Folder
    End If
    Way(IIf(Why = "", 0, 1)).Value = True
    Place.Enabled = Way(1).Value
    Show vbModal, MainWindow
    Folder = Trim$(Place.Text)
    Ask = mAnswer
End Function

Private Sub Way_Click(Index As Integer)
    On Error GoTo Fault
    Place.Enabled = Way(1).Value
    Exit Sub
Fault:
    Oops "Way_Click"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    If Way(1).Value And Place.Visible And Trim$(Place.Text) = "" Then Place.SetFocus: Exit Sub
    mAnswer = IIf(Way(0).Value, 1, 2)
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
