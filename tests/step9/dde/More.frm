VERSION 5.00
Begin VB.Form frmE 
   Caption         =   "More"
   ClientHeight    =   2400
   ClientLeft      =   6600
   ClientTop       =   900
   ClientWidth     =   4800
   LinkMode        =   1  'Source
   LinkTopic       =   "Own"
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
   Begin VB.Timer beat 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   4200
      Top             =   1200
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
Attribute VB_Name = "frmE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mApp As String
Private mNo As Boolean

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
    If mNo Then Cancel = True
End Sub
Private Sub Form_LinkOpen(Cancel As Integer)
    Say "O LinkOpen"
End Sub
Private Sub Form_LinkClose()
    Say "O LinkClose"
End Sub
Private Sub Form_LinkExecute(CmdStr As String, Cancel As Integer)
    Say "O LinkExecute " & CmdStr: Cancel = 0
End Sub
Private Sub beat_Timer()
    Say "D   beat"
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
    tmr.Enabled = False
    On Error Resume Next
    mApp = "Src title"
    Load frmAuto: R "load of a form with links, no source"
    Say "D  " & frmAuto.A.LinkMode & " [" & frmAuto.A.Text & "]": Unload frmAuto: Err.Clear
    Link "More title|Own", "L", 1
    W 0.3: L.Caption = "changed": W 0.3: R "in one program"
    T.LinkExecute "hello": R "execute in one program"
    T.LinkRequest: R "request"
    T.LinkMode = 0: W 0.3
    Shell App.Path & "\Src.exe", vbNormalNoFocus: W 1.5
    Load frmAuto: R "load of a form with links, a source"
    Say "D  " & frmAuto.A.LinkMode & " [" & frmAuto.A.Text & "]": W 0.5: Unload frmAuto: W 0.3: Err.Clear
    mNo = True
    Link "Src title|TheTopic", "Text1", 1
    mNo = False
    Link "Src title|TheTopic", "Text1", 1
    T.LinkMode = 1: R "1 to 1"
    W 0.3
    T.LinkMode = 2: T.LinkTimeout = -1: beat.Enabled = True
    T.LinkExecute "slow": R "slow, no limit": W 0.5: beat.Enabled = False
    T.LinkTimeout = 50
    L.LinkTopic = "Src title|TheTopic": L.LinkItem = "Lab": L.LinkMode = 2: Err.Clear
    L.Caption = "from a label": L.LinkPoke: R "poke of a label": W 0.3
    T.LinkItem = "Lab": T.LinkRequest: R "  request"
    L.LinkItem = "Btn": L.LinkPoke: R "poke to a button": W 0.3
    Pic.Line (0, 0)-(300, 300), vbGreen, BF
    Pic.LinkTopic = "Src title|TheTopic": Pic.LinkItem = "Pic": Pic.LinkMode = 2: Err.Clear
    Pic.LinkPoke: R "poke of a picture": W 0.3
    Pic.LinkRequest: R "  request": W 0.3
    Pic.LinkItem = "Text1": Pic.LinkPoke: R "poke of a picture to a text": W 0.3
    Pic.LinkMode = 0: L.LinkMode = 0: T.LinkMode = 0: W 0.3
    Shell App.Path & "\Src.exe", vbNormalNoFocus: W 1.5
    Link "Src title|TheTopic", "Text1", 1
    Link "Src title|TheTopic", "Text1", 2
    Link "Src title", "Text1", 1
    Link "|TheTopic", "Text1", 1
    Link "Src title|", "Text1", 1
    Say "D end"
    Unload Me
End Sub
