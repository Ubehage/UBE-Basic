VERSION 5.00
Begin VB.Form frmD 
   Caption         =   "Destination"
   ClientHeight    =   2400
   ClientLeft      =   6600
   ClientTop       =   900
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   Begin VB.Timer tmr 
      Interval        =   300
      Left            =   3600
      Top             =   1200
   End
   Begin VB.PictureBox Pic 
      AutoRedraw      =   -1  'True
      Height          =   600
      Left            =   2400
      ScaleHeight     =   540
      ScaleWidth      =   1140
      TabIndex        =   2
      Top             =   1200
      Width           =   1200
   End
   Begin VB.TextBox T 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "own"
      Top             =   120
      Width           =   2000
   End
   Begin VB.Label L 
      Caption         =   "own"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2000
   End
End
Attribute VB_Name = "frmD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mApp As String

Private Sub W(ByVal Seconds As Single)
    Dim t0 As Single
    t0 = Timer
    Do While Timer < t0 + Seconds: DoEvents: Loop
End Sub

Private Sub R(ByVal What As String)
    Dim n As Long, d As String
    n = Err.Number: d = Err.Description
    Say "D " & What & ": " & n & IIf(n <> 0, " " & d, "") & " | mode " & T.LinkMode & " text [" & T.Text & "]"
    Err.Clear
End Sub

Private Sub Link(ByVal Topic As String, ByVal Item As String, ByVal Mode As Integer)
    On Error Resume Next
    T.LinkMode = 0: T.LinkTopic = Topic: T.LinkItem = Item
    Err.Clear
    T.LinkMode = Mode
    R "link " & Topic & "!" & Item & " " & Mode
End Sub

Private Sub T_Change()
    Say "D   T_Change [" & T.Text & "]"
End Sub
Private Sub T_LinkOpen(Cancel As Integer)
    Say "D   T_LinkOpen cancel " & Cancel
End Sub
Private Sub T_LinkClose()
    Say "D   T_LinkClose mode " & T.LinkMode
End Sub
Private Sub T_LinkError(LinkErr As Integer)
    Say "D   T_LinkError " & LinkErr
End Sub
Private Sub T_LinkNotify()
    Say "D   T_LinkNotify"
End Sub
Private Sub L_Change()
    Say "D   L_Change [" & L.Caption & "]"
End Sub
Private Sub L_LinkClose()
    Say "D   L_LinkClose"
End Sub
Private Sub Pic_Change()
    Say "D   Pic_Change " & (Pic.Picture.Handle <> 0) & " type " & Pic.Picture.Type
End Sub
Private Sub Pic_LinkClose()
    Say "D   Pic_LinkClose"
End Sub

Private Sub tmr_Timer()
    Dim i As Long
    mApp = Trim$(Command$): If mApp = "" Then mApp = "Src"
    tmr.Enabled = False
    On Error Resume Next
    Say "D start topic [" & T.LinkTopic & "] item [" & T.LinkItem & "] timeout " & T.LinkTimeout & " form mode " & LinkMode & " topic " & LinkTopic
    LinkMode = 1: R "form mode 1": LinkMode = 0: Err.Clear
    T.LinkMode = 4: R "mode 4"
    T.LinkMode = -1: R "mode -1"
    T.LinkMode = 1: R "mode 1 without topic"
    T.LinkTimeout = -1: R "timeout -1 -> " & T.LinkTimeout
    T.LinkTimeout = -2: R "timeout -2 -> " & T.LinkTimeout
    T.LinkTimeout = 0: R "timeout 0 -> " & T.LinkTimeout
    T.LinkTimeout = 50: Err.Clear
    T.LinkExecute "x": R "execute without a link"
    T.LinkPoke: R "poke without a link"
    T.LinkRequest: R "request without a link"
    Pic.LinkSend: R "send without a link"
    T.LinkTopic = "abc": R "topic without | -> " & T.LinkTopic
    T.LinkMode = 2: R "  mode 2"
    Link "NoSuch|Topic", "x", 1
    Link "NoSuch|Topic", "x", 2
    Link "NoSuch|Topic", "x", 3
    Shell App.Path & "\Src.exe", vbNormalNoFocus: R "shell"
    W 2
    Link "SrcProj|TheTopic", "Text1", 1
    Link "Src title|TheTopic", "Text1", 1
    Link "Src.exe|TheTopic", "Text1", 1
    Link "Src|frmS", "Text1", 1
    Link "" & mApp & "|Wrong", "Text1", 1
    Link "" & mApp & "|TheTopic", "", 1
    Link "" & mApp & "|TheTopic", "NoItem", 1
    Link "" & mApp & "|TheTopic", "NoItem", 2
    T.LinkRequest: R "  request NoItem"
    T.LinkPoke: R "  poke NoItem"
    Link "" & mApp & "|TheTopic", "Btn", 2
    T.LinkRequest: R "  request Btn"
    Link "" & mApp & "|TheTopic", "Arr(1)", 2
    T.LinkRequest: R "  request Arr(1)"
    Link UCase$(mApp) & "|thetopic", "text1", 1
    W 0.3: R "  after 0.3 s"
    T.LinkExecute "set two": R "execute set two"
    W 0.3: R "  after 0.3 s"
    T.LinkExecute "later three": R "execute later three"
    W 1: R "  after 1 s"
    T.LinkExecute "unknown": R "execute unknown (Cancel stays)"
    T.LinkExecute "": R "execute empty"
    T.Text = "poked": T.LinkPoke: R "poke"
    W 0.3
    T.LinkRequest: R "request while automatic"
    T.LinkItem = "Lab": R "item while linked -> " & T.LinkItem
    W 0.3: R "  after"
    T.LinkItem = "NoItem": R "item to NoItem while linked"
    W 0.3
    T.LinkTopic = "" & mApp & "|TheTopic": R "same topic while linked"
    W 0.3
    Link "" & mApp & "|TheTopic", "Text1", 1
    T.LinkTopic = "" & mApp & "|Other": R "other topic while linked -> " & T.LinkTopic
    W 0.3
    T.LinkTopic = "" & mApp & "|TheTopic": R "topic back"
    T.LinkMode = 2: R "mode 2"
    T.LinkExecute "set four": W 0.3: R "manual, source changed"
    T.LinkRequest: R "request"
    T.LinkMode = 1: R "2 to 1"
    T.LinkMode = 3: R "1 to 3"
    W 0.3
    T.LinkExecute "set five": W 0.3: R "notify, source changed"
    T.LinkExecute "set six": W 0.3: R "notify, changed again without a request"
    T.LinkRequest: R "request"
    T.LinkExecute "set seven": W 0.3: R "notify, changed after a request"
    T.LinkMode = 0: R "mode 0": W 0.3
    Link "" & mApp & "|TheTopic", "Lab", 2
    T.LinkRequest: R "request of a Label"
    T.LinkTimeout = 10: T.LinkExecute "slow": R "slow with timeout 1 s"
    W 2.5
    R "  later": T.LinkRequest: R "  request"
    T.LinkTimeout = 50
    L.LinkTopic = "" & mApp & "|TheTopic": L.LinkItem = "Text1": L.LinkMode = 1: R "Label automatic -> " & L.Caption & " mode " & L.LinkMode
    W 0.3
    L.LinkExecute "set eight" & vbCrLf & "line": W 0.3: R "Label -> " & L.Caption
    Pic.LinkTopic = "" & mApp & "|TheTopic": Pic.LinkItem = "Pic": Pic.LinkMode = 1: R "Pic automatic -> " & Pic.LinkMode
    W 0.3
    Pic.LinkExecute "pic": R "pic": W 0.3: R "  after pic"
    Pic.LinkExecute "picsend": R "picsend": W 0.3: R "  after picsend"
    Pic.LinkRequest: R "pic request": W 0.3
    Pic.LinkItem = "Text1": R "pic of a text": W 0.3
    Pic.LinkMode = 0: Pic.LinkItem = "Pic"
    T.LinkMode = 0: T.LinkItem = "Pic": T.LinkMode = 1: R "text of a picture"
    T.LinkRequest: R "  request": W 0.3
    L.LinkExecute "refuse": R "refuse"
    Link "" & mApp & "|TheTopic", "Text1", 1
    L.LinkExecute "topic NewTopic": W 1: R "topic changed in the source, L " & L.LinkMode
    Link "" & mApp & "|TheTopic", "Text1", 1
    Link "" & mApp & "|NewTopic", "Text1", 1
    T.LinkExecute "mode 0": W 1: R "source to mode 0, L " & L.LinkMode
    Link "" & mApp & "|NewTopic", "Text1", 1
    Shell App.Path & "\Src.exe", vbNormalNoFocus: W 2
    Link "" & mApp & "|TheTopic", "Text1", 1
    T.LinkExecute "quit": W 1.5: R "source quits, L " & L.LinkMode
    T.LinkRequest: R "request after"
    Say "D end"
    Unload Me
End Sub
