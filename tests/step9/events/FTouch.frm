VERSION 5.00
Begin VB.Form FTouch
   Caption         =   "Touch"
   ClientHeight    =   3000
   ClientLeft      =   3000
   ClientTop       =   2000
   ClientWidth     =   4800
   Begin VB.CommandButton Command1
      Caption         =   "Command1"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   750
      Width           =   1215
   End
   Begin VB.Label Label1
      BackColor       =   &H0080FFFF&
      Caption         =   "Label1"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   150
      Width           =   1215
   End
End
Attribute VB_Name = "FTouch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Factor As Double, Turned As Double
Private mIds As String
Private Sub Form_Load()
    Factor = 1
End Sub
' (the numbers that the system gives are others each time: here 1, 2 in the order of their coming)
Private Function Nr(ByVal ID As Long) As Long
    If InStr(mIds, " " & ID & " ") = 0 Then mIds = mIds & " " & ID & " "
    Nr = UBound(Split(Trim$(Left$(mIds, InStr(mIds, " " & ID & " "))), "  ")) + 2
End Function
Private Sub Gone(ByVal ID As Long)
    mIds = Replace(mIds, " " & ID & " ", "")
End Sub
Private Sub Form_TouchDown(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean, Handled As Boolean)
    Ev "Form.Down " & Nr(ID) & " " & X & "," & Y & IIf(Pen, " pen " & Format$(Pressure, "0.00"), "")
    Handled = Takes
End Sub
Private Sub Form_TouchMove(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean)
    Ev "Form.Move " & Nr(ID) & " " & X & "," & Y & IIf(Pen, " pen " & Format$(Pressure, "0.00"), "")
End Sub
Private Sub Form_TouchUp(ID As Long, X As Single, Y As Single)
    Ev "Form.Up " & Nr(ID) & " " & X & "," & Y: Gone ID
End Sub
Private Sub Form_TouchCancel(ID As Long)
    Ev "Form.Cancel " & Nr(ID): Gone ID
End Sub
Private Sub Label1_TouchDown(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean, Handled As Boolean)
    Ev "Label1.Down " & Nr(ID) & " " & X & "," & Y
    Handled = Takes
End Sub
Private Sub Label1_TouchMove(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean)
    Ev "Label1.Move " & Nr(ID) & " " & X & "," & Y
End Sub
Private Sub Label1_TouchUp(ID As Long, X As Single, Y As Single)
    Ev "Label1.Up " & Nr(ID) & " " & X & "," & Y: Gone ID
End Sub
Private Sub Text1_TouchDown(ID As Long, X As Single, Y As Single, Pressure As Single, Pen As Boolean, Handled As Boolean)
    Ev "Text1.Down " & Nr(ID) & " " & X & "," & Y
    Handled = Takes
End Sub
Private Sub Text1_TouchUp(ID As Long, X As Single, Y As Single)
    Ev "Text1.Up " & Nr(ID) & " " & X & "," & Y: Gone ID
End Sub
Private Sub Text1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Text1.MouseDown"
End Sub
Private Sub Text1_Click()
    Ev "Text1.Click"
End Sub
Private Sub Command1_Click()
    Ev "Command1.Click"
End Sub
Private Sub Label1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Label1.MouseDown"
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Form.MouseDown " & X & "," & Y
End Sub
Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ev "Form.MouseUp"
End Sub
Private Sub Form_Click()
    Ev "Form.Click"
End Sub
Private Sub Form_Zoom(Factor1 As Single, X As Single, Y As Single)
    Factor = Factor * Factor1
    Ev "Form.Zoom"
End Sub
Private Sub Form_Rotate(Degrees As Single, X As Single, Y As Single)
    Turned = Turned + Degrees
    Ev "Form.Rotate"
End Sub
