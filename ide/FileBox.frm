VERSION 5.00
Begin VB.Form FileBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Open"
   ClientHeight    =   6390
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6390
   ScaleWidth      =   8400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label2
      Caption         =   "File &name:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   4875
      Width           =   960
   End
   Begin VB.TextBox NameText
      Height          =   345
      Left            =   1440
      TabIndex        =   1
      Top             =   4830
      Width           =   6780
   End
   Begin VB.Label Label1
      Caption         =   "&Folder:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   225
      Width           =   900
   End
   Begin VB.TextBox FolderText
      Height          =   345
      Left            =   1440
      TabIndex        =   3
      Top             =   180
      Width           =   5700
   End
   Begin VB.CommandButton UpIt
      Caption         =   "&Up"
      Height          =   375
      Left            =   7260
      TabIndex        =   4
      Top             =   165
      Width           =   960
   End
   Begin VB.ListBox Items
      Height          =   4020
      Left            =   180
      TabIndex        =   5
      Top             =   660
      Width           =   8040
   End
   Begin VB.Label Label3
      Caption         =   "Files of &type:"
      Height          =   240
      Left            =   180
      TabIndex        =   6
      Top             =   5355
      Width           =   1200
   End
   Begin VB.ComboBox FilterList
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   5295
      Width           =   6780
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "Open"
      Default         =   -1  'True
      Height          =   390
      Left            =   5370
      TabIndex        =   8
      Top             =   5820
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   6840
      TabIndex        =   9
      Top             =   5820
      Width           =   1380
   End
End
Attribute VB_Name = "FileBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Asks for a file where the system has no dialog of its own for that (Linux).
Option Explicit

Private mFolder As String, mSaving As Boolean, mAnswer As String, mPatterns() As String

Public Function Ask(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal InFolder As String, ByVal Name As String) As String
    Dim w() As String, k As Long
    mAnswer = ""                              ' (a form keeps its variables when it is unloaded)
    Dress Me
    Caption = Title
    mSaving = Saving
    TakeIt.Caption = IIf(Saving, "Save", "Open")
    w = Split(Filter, "|")
    ReDim mPatterns(0 To UBound(w) \ 2)
    For k = 0 To UBound(w) - 1 Step 2
        FilterList.AddItem w(k) & " (" & w(k + 1) & ")"
        mPatterns(k \ 2) = w(k + 1)
    Next
    If FolderExists(InFolder) Then mFolder = InFolder Else mFolder = CurDir$
    FilterList.ListIndex = 0
    NameText.Text = Name
    NameText.SelLength = Len(Name)
    Show vbModal, MainWindow
    Ask = mAnswer
End Function

Private Sub Fill()
    Dim f As String, names() As String, n As Long, k As Long, p As Variant, j As Long, isFolder As Boolean, fits As Boolean
    ReDim names(0 To 63)
    On Error GoTo Failed
    f = Dir$(JoinPath(mFolder, "*"), vbDirectory)
    Do While f <> ""
        If Left$(f, 1) <> "." Then
            isFolder = FolderExists(JoinPath(mFolder, f))
            fits = isFolder
            If Not fits Then
                For Each p In Split(mPatterns(FilterList.ListIndex), ";")
                    If p = "*.*" Then fits = True Else If LCase$(f) Like LCase$(p) Then fits = True
                Next
            End If
            If fits Then
                If n > UBound(names) Then ReDim Preserve names(0 To 2 * n)
                f = IIf(isFolder, " " & f & "/", f)
                j = n
                Do While j > 0
                    If LCase$(names(j - 1)) <= LCase$(f) Then Exit Do
                    names(j) = names(j - 1)
                    j = j - 1
                Loop
                names(j) = f
                n = n + 1
            End If
        End If
        f = Dir$()
    Loop
Failed:
    Items.Clear
    For k = 0 To n - 1
        Items.AddItem Trim$(names(k))
    Next
    FolderText.Text = mFolder
End Sub

Private Sub FilterList_Click()
    On Error GoTo Fault
    Fill
    Exit Sub
Fault:
    Oops "FilterList_Click"
End Sub

Private Sub UpIt_Click()
    On Error GoTo Fault
    mFolder = FolderPart(mFolder)
    If mFolder = "" Then mFolder = "/"
    Fill
    Exit Sub
Fault:
    Oops "UpIt_Click"
End Sub

Private Sub Items_Click()
    On Error GoTo Fault
    If Items.ListIndex >= 0 Then If Right$(Items.Text, 1) <> "/" Then NameText.Text = Items.Text
    Exit Sub
Fault:
    Oops "Items_Click"
End Sub

Private Sub Items_DblClick()
    On Error GoTo Fault
    If Items.ListIndex < 0 Then Exit Sub
    If Right$(Items.Text, 1) = "/" Then GoInto Left$(Items.Text, Len(Items.Text) - 1) Else NameText.Text = Items.Text: TakeIt_Click
    Exit Sub
Fault:
    Oops "Items_DblClick"
End Sub

Private Sub GoInto(ByVal Name As String)
    mFolder = JoinPath(mFolder, Name)
    Fill
End Sub

Private Sub TakeIt_Click()
    Dim f As String, e As String
    On Error GoTo Fault
    If ActiveControl Is FolderText Then
        If FolderExists(FolderText.Text) Then mFolder = FolderText.Text: Fill Else MsgBox FolderText.Text & " was not found.", vbExclamation, IDE_NAME
        Exit Sub
    End If
    If ActiveControl Is Items Then If Right$(Items.Text, 1) = "/" Then Items_DblClick: Exit Sub
    f = Trim$(NameText.Text)
    If f = "" Then Exit Sub
    If Left$(f, 1) = "~" Then f = Environ$("HOME") & Mid$(f, 2)
    f = FullPath(mFolder, f)
    If FolderExists(f) Then mFolder = f: NameText.Text = "": Fill: Exit Sub
    e = Mid$(Split(mPatterns(FilterList.ListIndex) & ";", ";")(0), 3)
    If mSaving Then
        If Extension(f) = "" And e <> "*" Then f = f & "." & e
        If Not FolderExists(FolderPart(f)) Then If Not MadeFolder(FolderPart(f)) Then Exit Sub
        If FileExists(f) Then If MsgBox(FilePart(f) & " exists already. Replace it?", vbQuestion + vbYesNo, IDE_NAME) <> vbYes Then Exit Sub
    Else
        If Not FileExists(f) And e <> "*" And Extension(f) = "" Then f = f & "." & e
        If Not FileExists(f) Then MsgBox f & " was not found.", vbExclamation, IDE_NAME: Exit Sub
    End If
    mAnswer = f
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Function MadeFolder(ByVal Path As String) As Boolean
    If MsgBox("The folder " & Path & " does not exist. Make it?", vbQuestion + vbYesNo, IDE_NAME) <> vbYes Then Exit Function
    On Error GoTo Failed
    MkDir Path
    MadeFolder = True
    Exit Function
Failed:
    MsgBox Path & ": " & Err.Description, vbExclamation, IDE_NAME
End Function

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
