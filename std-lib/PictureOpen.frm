VERSION 5.00
Begin VB.Form PictureOpen 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Load Picture"
   ClientHeight    =   3750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label lblName 
      Height          =   210
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   1200
      Caption         =   "File &name:"
   End
   Begin VB.TextBox txtName 
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   315
      Width           =   4350
   End
   Begin VB.Label lblDirs 
      Height          =   210
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   1200
      Caption         =   "&Folders:"
   End
   Begin VB.DirListBox dirAll 
      Height          =   2265
      Left            =   120
      TabIndex        =   3
      Top             =   945
      Width           =   2100
   End
   Begin VB.DriveListBox drvAll 
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   3300
      Width           =   2100
   End
   Begin VB.Label lblFiles 
      Height          =   210
      Left            =   2370
      TabIndex        =   5
      Top             =   720
      Width           =   1200
      Caption         =   "F&iles:"
   End
   Begin VB.FileListBox filAll 
      Height          =   2670
      Left            =   2370
      TabIndex        =   6
      Top             =   945
      Width           =   2100
      Pattern         =   "*.bmp;*.gif;*.jpg;*.jpeg;*.ico;*.cur;*.wmf;*.emf;*.dib;*.png"
   End
   Begin VB.CommandButton cmdOpen 
      Height          =   345
      Left            =   4680
      TabIndex        =   7
      Top             =   315
      Width           =   1200
      Caption         =   "&Open"
      Default         =   -1  'True
   End
   Begin VB.CommandButton cmdCancel 
      Height          =   345
      Left            =   4680
      TabIndex        =   8
      Top             =   750
      Width           =   1200
      Cancel          =   -1  'True
      Caption         =   "Cancel"
   End
End
Attribute VB_Name = "PictureOpen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Asks for the file of a picture (PicturePage).
Option Explicit

Private mAnswer As String

Private Sub Form_Load()
    StyleFonts Me
    DressPage Me
End Sub

' The file, "" for none.
Friend Function Ask() As String
    Me.Show vbModal
    Ask = mAnswer
End Function

Private Sub drvAll_Change()
    On Error GoTo Failed
    dirAll.Path = drvAll.Drive
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, Me.Caption
End Sub

Private Sub dirAll_Change()
    filAll.Path = dirAll.Path
End Sub

Private Sub filAll_Click()
    txtName.Text = filAll.FileName
End Sub

Private Sub filAll_DblClick()
    cmdOpen_Click
End Sub

Private Sub cmdOpen_Click()
    Dim s As String, k As Long
    s = Trim$(txtName.Text)
    If s = "" Then Exit Sub
    If InStr(s, ":") = 0 And Left$(s, 1) <> "/" And Left$(s, 1) <> "\" Then
        s = filAll.Path & IIf(Right$(filAll.Path, 1) = "\" Or Right$(filAll.Path, 1) = "/", "", "/") & s
    End If
    On Error GoTo Failed
    k = GetAttr(s)
    On Error GoTo 0
    If (k And vbDirectory) <> 0 Then dirAll.Path = s: txtName.Text = "": Exit Sub
    mAnswer = s
    Unload Me
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, Me.Caption
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
