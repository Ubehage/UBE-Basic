VERSION 5.00
Begin VB.GtkForm GOwn
   Caption = "Own"
   ClientHeight = 3000
   ClientLeft = 600
   ClientTop = 900
   ClientWidth = 4200
   KeyPreview = -1
   ScaleHeight = 3000
   ScaleWidth = 4200
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 500
      Left = 200
      TabIndex = 0
      Top = 200
      Width = 3800
   End
   Begin VB.GtkTextBox Text2
      Height = 500
      Left = 200
      TabIndex = 1
      Top = 800
      Width = 3800
   End
   Begin VB.GtkCommandButton Command1
      Caption = "&Push"
      Height = 500
      Left = 200
      TabIndex = 2
      Top = 1400
      Width = 1800
   End
   Begin VB.GtkLabel Label1
      Caption = "Label"
      Height = 400
      Left = 200
      Top = 2200
      Width = 3800
   End
   Begin VB.GtkTimer Timer1
      Enabled = 0
      Interval = 30
      Left = 3000
      Top = 1400
   End
End
Attribute VB_Name = "GOwn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Log As String, Home As Long, Strange As Long, Ticks As Long, Clicks As Long, CloseAt As Long, Other As GOwn, Mode As String, Rounds As Long

' Each event must come on the thread that loaded the form.
Private Sub Here(ByVal What As String)
    If App.ThreadID <> Home Then Strange = Strange + 1
    If What <> "" Then Log = Log & What & " "
End Sub

Private Sub GtkForm_Load()
    Home = App.ThreadID
    Here "Load"
End Sub
Private Sub GtkForm_Activate()
    Here "Activate"
End Sub
Private Sub GtkForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Here "QueryUnload"
    If Mode = "stay" Then Cancel = 1: Label1.Caption = "stays": Mode = ""
End Sub
Private Sub GtkForm_Unload(Cancel As Integer)
    Here "Unload"
End Sub
Private Sub GtkForm_KeyDown(KeyCode As Integer, Shift As Integer)
    Here ""
    If Mode <> "deep" Then Exit Sub
    ' (the event waits for its answer, and GTK is asked meanwhile, for this form and for another thread's)
    Text2.Text = Text2.Text & "d": Label1.Caption = Text2.Text
    If Not Other Is Nothing Then Other.Label1.Caption = "key " & KeyCode: Other.Text2.Text = Other.Text2.Text & "o"
End Sub
Private Sub GtkForm_KeyPress(KeyAscii As Integer)
    Here ""
    If Mode = "deep" Then Text2.SelStart = Len(Text2.Text): Text2.SelText = "p"
End Sub
Private Sub Text1_Validate(Cancel As Boolean)
    Here "Validate"
    If Mode = "deep" Then Label1.Caption = "valid": If Text1.Width < 1 Then Cancel = True
End Sub
Private Sub Text1_Change()
    Here ""
End Sub
Private Sub Text2_GotFocus()
    Here "GotFocus2"
End Sub
Private Sub Command1_Click()
    Here ""
    Clicks = Clicks + 1
    If Mode = "pingpong" Then Exit Sub
    Label1.Caption = "clicks " & Clicks
End Sub
Private Sub Timer1_Timer()
    Here ""
    Ticks = Ticks + 1
    If Mode = "cross" Then
        ' two forms of two threads, each in an event of its own, use each other and GTK
        If Not Other Is Nothing Then
            Other.Text1.Text = "from " & Ticks: Text2.Text = Other.Text1.Text: Other.Label1.Caption = Text2.Text
            Rounds = Rounds + 1
        End If
    End If
    If CloseAt > 0 And Ticks >= CloseAt Then Unload Me
End Sub
