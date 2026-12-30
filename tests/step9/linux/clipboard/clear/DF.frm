VERSION 5.00
Begin VB.Form DF
   Caption         =   "DF"
   ClientHeight    =   3900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   StartUpPosition =   0  'Manual
   Begin VB.PictureBox Pic2
      Height          =   1500
      Left            =   1800
      OLEDropMode     =   2
      Top             =   1500
      Width           =   1800
   End
   Begin VB.PictureBox Pic1
      Height          =   900
      Left            =   300
      OLEDragMode     =   1
      Top             =   1500
      Width           =   900
   End
   Begin VB.Label Lab
      BackColor       =   &H0080FF80&
      Caption         =   "drop here"
      Height          =   750
      Left            =   1800
      OLEDropMode     =   1
      Top             =   300
      Width           =   1500
   End
   Begin VB.Label Src
      BackColor       =   &H0080FFFF&
      Caption         =   "drag this"
      Height          =   750
      Left            =   300
      Top             =   300
      Width           =   900
   End
End
Attribute VB_Name = "DF"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load()
    Me.Move CLng(Word(1)) * Screen.TwipsPerPixelX, CLng(Word(2)) * Screen.TwipsPerPixelY
    Set Pic1.Picture = LoadPicture("soft.png")
    Set Pic2.Picture = LoadPicture("")
End Sub
Private Sub Src_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Say "down " & Button: Src.OLEDrag: Say "OLEDrag back"
End Sub
Private Sub Src_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single): Say "up": End Sub
Private Sub Src_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    Dim b() As Byte, i As Long
    AllowedEffects = 3
    Select Case Word(3)
    Case "text": Data.SetData "text " & ChrW$(8364) & vbCrLf & "line two", vbCFText
    Case "copy": Data.SetData "only copied": AllowedEffects = 1
    Case "link": Data.SetData "linked": AllowedEffects = 7
    Case "all": Data.SetData "t", 1: Data.SetData "{\rtf1 r}", vbCFRTF: Data.SetData LoadPicture("soft.png"): b = StrConv("bytes", vbFromUnicode): Data.SetData b, 1234: Data.Files.Add "/tmp/clip/rgb24.bmp": Data.Files.Add "/tmp/a b" & ChrW$(8364) & "%.txt"
    Case "promise": Data.SetData , vbCFText: Data.SetData , vbCFFiles: Data.SetData , vbCFBitmap
    Case "files": Data.Files.Add "/tmp/clip/rgb24.bmp": Data.SetData , vbCFFiles: AllowedEffects = 1
    Case "big": Data.SetData String$(25000000, "x") & "end"
    Case "none"
    End Select
    Say "start"
End Sub
Private Sub Src_OLESetData(Data As DataObject, DataFormat As Integer)
    Say "set " & DataFormat
    If DataFormat = 1 Then Data.SetData "promised text", 1
    If DataFormat = 15 Then Data.Files.Add "/tmp/promised.txt"
    If DataFormat = 2 Then Data.SetData LoadPicture("soft.png"), 2
End Sub
Private Sub Src_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
    Say "feed " & Effect
    If Word(4) = "own" Then DefaultCursors = False: Screen.MousePointer = vbCrosshair
End Sub
Private Sub Src_OLECompleteDrag(Effect As Long)
    Say "complete " & Effect: Screen.MousePointer = 0
End Sub
Private Sub Pic1_OLEStartDrag(Data As DataObject, AllowedEffects As Long): Say "pic start " & AllowedEffects: End Sub
Private Sub Pic1_OLECompleteDrag(Effect As Long): Say "pic complete " & Effect & " left " & Pic1.Picture.Width: End Sub
Private Sub Pic1_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean): Say "pic feed " & Effect: End Sub
Private Sub Pic2_Change(): Say "pic2 now " & Pic2.Picture.Width: End Sub
Private Sub Lab_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
    Say "over " & Effect & " b" & Button & " s" & Shift & " " & X & "," & Y & " state " & State & IIf(State <> 1, " text " & Data.GetFormat(1), "")
    If Word(5) = "none" Then Effect = 0
    If Word(5) = "move" Then Effect = 2
    If Word(5) = "scroll" Then Effect = 1 Or vbDropEffectScroll
End Sub
Private Sub Lab_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Variant, s As String, t As String, b() As Byte
    For Each i In Array(1, 2, 3, 8, 13, 14, 15, vbCFRTF, 1234): If Data.GetFormat(i) Then s = s & " " & i
    Next
    Say "drop " & Effect & " b" & Button & " s" & Shift & " has" & s
    On Error Resume Next
    If Data.GetFormat(1) Then t = Data.GetData(1): Say " text " & Len(t) & " [" & Replace(Left$(t, 30), vbCrLf, "<CRLF>") & "]"
    If Data.GetFormat(vbCFRTF) Then Say " rtf " & Data.GetData(vbCFRTF)
    If Data.GetFormat(8) Then Say " pic " & Data.GetData(8).Width: Shown Data.GetData(8)
    If Data.GetFormat(1234) Then b = Data.GetData(1234): Say " bytes " & LBound(b) & ".." & UBound(b) & " " & StrConv(b, vbUnicode)
    If Data.GetFormat(15) Then For Each i In Data.Files: Say " file " & i: Next
    If Err.Number <> 0 Then Say " error " & Err.Number & " " & Err.Description
    If Word(5) = "move" Then Effect = 2 Else If Word(5) <> "keep" Then Effect = 1
End Sub
Private Sub Shown(ByVal P As StdPicture)
    Pic2.BorderStyle = 0: Pic2.AutoRedraw = True
    Pic2.BackColor = vbBlue: Pic2.Cls: Pic2.PaintPicture P, 0, 0: SavePicture Pic2.Image, "onblue.bmp"
    Pic2.BackColor = vbRed: Pic2.Cls: Pic2.PaintPicture P, 0, 0: SavePicture Pic2.Image, "onred.bmp"
End Sub
