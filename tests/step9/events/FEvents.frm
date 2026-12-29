VERSION 5.00
Begin VB.Form FEvents
   Caption         =   "Events"
   ClientHeight    =   4500
   ClientLeft      =   3000
   ClientTop       =   2500
   ClientWidth     =   6000
   Begin VB.PictureBox Picture1
      Height          =   1050
      Left            =   150
      ScaleHeight     =   990
      ScaleWidth      =   2640
      TabIndex        =   1
      Top             =   600
      Width           =   2700
      Begin VB.Label Label2
         BackColor       =   &H0080FFFF&
         Caption         =   "Label2"
         Height          =   300
         Left            =   1350
         TabIndex        =   2
         Top             =   600
         Width           =   900
      End
   End
   Begin VB.PictureBox Picture2
      Height          =   450
      Left            =   150
      ScaleHeight     =   390
      ScaleWidth      =   2640
      TabIndex        =   3
      Top             =   1700
      Width           =   2700
   End
   Begin VB.CommandButton Command1
      Caption         =   "Command1"
      Height          =   450
      Left            =   300
      TabIndex        =   4
      Top             =   2500
      Width           =   1500
   End
   Begin VB.TextBox Text1
      Height          =   1500
      HelpContextID   =   7
      Left            =   3000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   300
      Width           =   2700
   End
   Begin VB.ComboBox Combo1
      Height          =   315
      Left            =   3000
      TabIndex        =   5
      Text            =   "Combo1"
      Top             =   2400
      Width           =   2700
   End
   Begin VB.Timer Timer1
      Interval        =   50
      Left            =   5400
      Top             =   3900
   End
   Begin VB.Label Label1
      BackColor       =   &H00FFFF80&
      Caption         =   "Label1"
      Height          =   300
      Left            =   300
      TabIndex        =   6
      Top             =   150
      Width           =   900
   End
   Begin VB.Menu mnuFile
      Caption         =   "&File"
      Begin VB.Menu mnuOpen
         Caption         =   "&Open"
      End
      Begin VB.Menu mnuMore
         Caption         =   "&More"
         Begin VB.Menu mnuDeep
            Caption         =   "&Deep"
         End
      End
      Begin VB.Menu mnuGray
         Caption         =   "&Gray"
         Enabled         =   0   'False
      End
   End
End
Attribute VB_Name = "FEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
    Dim i As Long, s As String
    For i = 1 To 30: s = s & "Line " & i & vbCrLf: Next
    Text1.Text = s
End Sub

' What the other thread wants done here.
Private Sub Timer1_Timer()
    Select Case Tag
    Case "tell": WhereIs
    Case "size": Ev "width " & Width
    Case "code": Left = Left + 300: Top = Top + 300
    End Select
    Tag = ""
End Sub

Private Sub Form_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Form.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Form.Down " & Button
    If Button = 4 Then FAsk.Show vbModal
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Form.Up " & Button
End Sub

Private Sub Form_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Form.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Form_Help(Cancel As Boolean)
    Ev "Form.Help"
    Cancel = Refuse
End Sub

Private Sub Picture1_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Picture1.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Picture1.Down " & Button
End Sub

Private Sub Picture1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Picture1.Up " & Button
End Sub

Private Sub Picture1_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Picture1.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Picture1_Help(Cancel As Boolean)
    Ev "Picture1.Help"
    Cancel = Refuse
End Sub

Private Sub Label2_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label2.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Label2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label2.Down " & Button
End Sub

Private Sub Label2_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label2.Up " & Button
End Sub

Private Sub Label2_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Label2.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Label1_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label1.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Label1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label1.Down " & Button
End Sub

Private Sub Label1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label1.Up " & Button
End Sub

Private Sub Label1_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Label1.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Text1_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Text1.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Text1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Text1.Down " & Button
End Sub

Private Sub Text1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Text1.Up " & Button
End Sub

Private Sub Text1_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Text1.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Text1_Help(Cancel As Boolean)
    Ev "Text1.Help"
    Cancel = Refuse
End Sub

Private Sub Command1_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Command1.Hover " & Button & " " & X & "," & Y
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Command1.Down " & Button
End Sub

Private Sub Command1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Command1.Up " & Button
End Sub

Private Sub Command1_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Command1.Context " & X & "," & Y
    Cancel = Refuse
End Sub

Private Sub Command1_Help(Cancel As Boolean)
    Ev "Command1.Help"
    Cancel = Refuse
End Sub

Private Sub Text1_Cut(Cancel As Boolean)
    Ev "Text1.Cut"
    Cancel = Refuse
End Sub

Private Sub Text1_Copy(Cancel As Boolean)
    Ev "Text1.Copy"
    Cancel = Refuse
End Sub

Private Sub Text1_Paste(Cancel As Boolean)
    Ev "Text1.Paste"
    Cancel = Refuse
End Sub

Private Sub Text1_Undo(Cancel As Boolean)
    Ev "Text1.Undo"
    Cancel = Refuse
End Sub

Private Sub Combo1_Cut(Cancel As Boolean)
    Ev "Combo1.Cut"
    Cancel = Refuse
End Sub

Private Sub Combo1_Copy(Cancel As Boolean)
    Ev "Combo1.Copy"
    Cancel = Refuse
End Sub

Private Sub Combo1_Paste(Cancel As Boolean)
    Ev "Combo1.Paste"
    Cancel = Refuse
End Sub

Private Sub Combo1_Undo(Cancel As Boolean)
    Ev "Combo1.Undo"
    Cancel = Refuse
End Sub

Private Sub mnuFile_Highlight()
    Ev "mnuFile.Highlight"
End Sub

Private Sub mnuOpen_Highlight()
    Ev "mnuOpen.Highlight"
End Sub

Private Sub mnuMore_Highlight()
    Ev "mnuMore.Highlight"
End Sub

Private Sub mnuDeep_Highlight()
    Ev "mnuDeep.Highlight"
End Sub

Private Sub mnuGray_Highlight()
    Ev "mnuGray.Highlight"
End Sub

Private Sub Text1_Change()
    Ev "Text1.Change"
End Sub

Private Sub Text1_Scroll()
    Ev "Text1.Scroll"
End Sub

Private Sub Text1_WindowMessage(Msg As Long, W As LongPtr, L As LongPtr, Result As LongPtr, Handled As Boolean)
    If StopKeys And Msg = 258 Then Ev "Text1.WM_CHAR " & W: If W = 81 Or W = 113 Then Handled = True
End Sub

Private Sub Picture2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Picture2.Down"
    FAsk.Show vbModal
    Ev "dialog over"
End Sub

Private Sub Picture2_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Picture2.Up"
End Sub

Private Sub Picture2_MouseCancel()
    Ev "Picture2.Cancel"
End Sub

Private Sub Form_MouseCancel()
    Ev "Form.Cancel"
End Sub

Private Sub Form_MenuOpen()
    Ev "MenuOpen"
End Sub

Private Sub Form_MenuClose()
    Ev "MenuClose"
End Sub

Private Sub Form_SizeMoveBegin()
    Ev "SizeMoveBegin"
End Sub

Private Sub Form_SizeMoveEnd()
    Ev "SizeMoveEnd"
End Sub

Private Sub Form_Move()
    Ev "Move"
End Sub

Private Sub Form_Resize()
    Ev "Resize"
End Sub

Private Sub Form_Sizing(X As Single, Y As Single, Width As Single, Height As Single)
    Ev "Sizing"
    If Limit And Width > 9000 Then Width = 9000
End Sub
