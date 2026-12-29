VERSION 5.00
Begin VB.Form FCompose
   Caption         =   "Compose"
   ClientHeight    =   3000
   ClientLeft      =   3000
   ClientTop       =   2000
   ClientWidth     =   4800
   KeyPreview      =   -1  'True
   Begin VB.TextBox Text1
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Text            =   "abc"
      Top             =   120
      Width           =   2400
   End
   Begin VB.ComboBox Combo1
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2400
   End
   Begin VB.PictureBox Picture1
      Height          =   600
      Left            =   120
      ScaleHeight     =   540
      ScaleWidth      =   4500
      TabIndex        =   2
      Top             =   1080
      Width           =   4560
   End
   Begin VB.PictureBox Picture2
      Height          =   600
      Left            =   120
      ScaleHeight     =   540
      ScaleWidth      =   4500
      TabIndex        =   3
      Top             =   1800
      Width           =   4560
   End
   Begin VB.Timer Timer1
      Enabled         =   0   'False
      Interval        =   1500
      Left            =   3000
      Top             =   120
   End
End
Attribute VB_Name = "FCompose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' (KeyPress gives "?" for a character above 32767: CompositionEnd has it)
Private mTaken As Long
Private Sub Form_Load()
    Text1.SelStart = 3
    Picture1.CurrentX = 300: Picture1.CurrentY = 100
    Picture1.FontSize = 14: Picture2.FontSize = 14
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then Unload Me
    If KeyCode = vbKeyF5 Or KeyCode = vbKeyF6 Then Timer1.Tag = KeyCode: Timer1.Enabled = True
End Sub
' Soon after F5 the focus goes on, after F6 Text1 gets another text: also while a text is in the making.
Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Console.WriteLine IIf(Timer1.Tag = vbKeyF5, "The focus goes to Combo1", "Text1 gets a text")
    If Timer1.Tag = vbKeyF5 Then Combo1.SetFocus Else Text1.Text = "new"
End Sub
Private Sub Text1_Change()
    Console.WriteLine "Text1 changes: " & Codes(Text1.Text) & " " & Text1.SelStart & " " & Text1.SelLength
End Sub
Private Sub Combo1_Change()
    Console.WriteLine "Combo1 changes: " & Codes(Combo1.Text)
End Sub
' The text in the making at the pen, underlined, with the caret
Private Sub Show2(ByVal Text As String, ByVal Cursor As Long)
    Dim x As Single, y As Single
    Static wide As Single
    x = Picture2.CurrentX: y = Picture2.CurrentY
    Picture2.Line (x, y)-Step(wide, 400), Picture2.BackColor, BF
    Picture2.CurrentX = x: Picture2.CurrentY = y
    Picture2.FontUnderline = True
    Picture2.Print Text;
    Picture2.FontUnderline = False
    wide = Picture2.CurrentX - x + 15
    If Text <> "" Then Picture2.Line (x + Picture2.TextWidth(Left$(Text, Cursor)), y)-Step(0, 330), vbRed
    Picture2.CurrentX = x: Picture2.CurrentY = y
End Sub
Private Sub Text1_CompositionBegin(Handled As Boolean)
    Console.WriteLine "Text1 begins"
End Sub
Private Sub Text1_CompositionChange(Text As String, Cursor As Long)
    Console.WriteLine "Text1 is " & Codes(Text) & " " & Cursor
End Sub
Private Sub Text1_CompositionEnd(Text As String)
    Console.WriteLine "Text1 ends " & Codes(Text)
End Sub
Private Sub Text1_KeyPress(KeyAscii As Integer)
    Console.WriteLine "Text1 key " & Hex$(KeyAscii And 65535)
End Sub
Private Sub Combo1_CompositionBegin(Handled As Boolean)
    Console.WriteLine "Combo1 begins"
End Sub
Private Sub Combo1_CompositionChange(Text As String, Cursor As Long)
    Console.WriteLine "Combo1 is " & Codes(Text) & " " & Cursor
End Sub
Private Sub Combo1_CompositionEnd(Text As String)
    Console.WriteLine "Combo1 ends " & Codes(Text)
End Sub
Private Sub Combo1_KeyPress(KeyAscii As Integer)
    Console.WriteLine "Combo1 key " & Hex$(KeyAscii And 65535)
End Sub
Private Sub Picture1_CompositionBegin(Handled As Boolean)
    Console.WriteLine "Picture1 begins"
End Sub
Private Sub Picture1_CompositionChange(Text As String, Cursor As Long)
    Console.WriteLine "Picture1 is " & Codes(Text) & " " & Cursor
End Sub
Private Sub Picture1_CompositionEnd(Text As String)
    Console.WriteLine "Picture1 ends " & Codes(Text)
    Picture1.Print Text;
    mTaken = Len(Text)
End Sub
Private Sub Picture1_KeyPress(KeyAscii As Integer)
    Console.WriteLine "Picture1 key " & Hex$(KeyAscii And 65535)
    If mTaken > 0 Then mTaken = mTaken - 1 Else Picture1.Print ChrW$(KeyAscii);
End Sub
Private Sub Picture2_CompositionBegin(Handled As Boolean)
    Console.WriteLine "Picture2 begins"
    Handled = True
End Sub
Private Sub Picture2_CompositionChange(Text As String, Cursor As Long)
    Console.WriteLine "Picture2 is " & Codes(Text) & " " & Cursor
    Show2 Text, Cursor
End Sub
Private Sub Picture2_CompositionEnd(Text As String)
    Console.WriteLine "Picture2 ends " & Codes(Text)
    Show2 "", 0
    Picture2.Print Text;
    mTaken = Len(Text)
End Sub
Private Sub Picture2_KeyPress(KeyAscii As Integer)
    Console.WriteLine "Picture2 key " & Hex$(KeyAscii And 65535)
    If mTaken > 0 Then mTaken = mTaken - 1 Else Picture2.Print ChrW$(KeyAscii);
End Sub

