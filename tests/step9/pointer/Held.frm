VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Pointer"
   ClientHeight    =   3600
   ClientLeft      =   1200
   ClientTop       =   1200
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin VB.Timer Timer1 
      Interval        =   1500
      Left            =   5400
      Top             =   3000
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Button"
      Height          =   735
      Left            =   3240
      TabIndex        =   1
      Top             =   240
      Width           =   2415
   End
   Begin VB.PictureBox Picture1 
      Height          =   1455
      Left            =   240
      ScaleHeight     =   1395
      ScaleWidth      =   2595
      TabIndex        =   0
      Top             =   240
      Width           =   2655
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label"
      Height          =   735
      Left            =   240
      TabIndex        =   2
      Top             =   2160
      Width           =   2655
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Changes MousePointer and MouseIcon while the mouse rests, and writes whether the pointer on the screen changed: at once, and after DoEvents.
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function GetCursorInfo Lib "user32" (Info As Any) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Declare Function SetCapture Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal I As Long, ByVal N As Long) As Long
Private Declare Function DrawIconEx Lib "user32" (ByVal D As Long, ByVal X As Long, ByVal Y As Long, ByVal I As Long, ByVal W As Long, ByVal H As Long, ByVal S As Long, ByVal B As Long, ByVal F As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal F As Long, ByVal X As Long, ByVal Y As Long, ByVal D As Long, ByVal E As Long)
Private mWas As Long
Private mName As String

Private Function Pointer() As Long
    Dim B(5) As Long
    B(0) = 20
    If GetCursorInfo(B(0)) = 0 Then B(0) = 24: GetCursorInfo B(0)
    Pointer = B(2)
End Function

Private Sub Rest(ByVal X As Single, ByVal Y As Single)      ' the mouse rests at a place of the form, in twips
    Dim i As Long
    SetCursorPos (Left + (Width - ScaleWidth) / 2 + X) / Screen.TwipsPerPixelX, (Top + Height - ScaleHeight - (Width - ScaleWidth) / 2 + Y) / Screen.TwipsPerPixelY
    For i = 1 To 20: DoEvents: Sleep 10: Next
End Sub

Private Sub Before(ByVal Name As String)
    mName = Name
    mWas = Pointer
End Sub

Private Sub After()
    Dim Now1 As Long, Later As Long, i As Long
    Now1 = Pointer
    For i = 1 To 20: DoEvents: Sleep 10: Next
    Later = Pointer
    Print #1, mName; ": "; IIf(Now1 <> mWas, "changed at once", "same at once"); ", "; IIf(Later <> mWas, "changed later", "same later")
End Sub

Private Sub Timer1_Timer()
    Dim P1 As StdPicture, P2 As StdPicture, i As Long, j As Long, h As Long, s As String
    Timer1.Enabled = False
    Set P1 = LoadPicture("C:\Windows\Cursors\cross_r.cur")
    Set P2 = LoadPicture("C:\Windows\Cursors\help_r.cur")
    Open App.Path & "\pointer.txt" For Output As #1
    Rest 1500, 900
    Picture1.AutoRedraw = True
    For i = 0 To 15
        Picture1.MousePointer = i
        For j = 1 To 5: DoEvents: Sleep 10: Next
        h = Pointer: s = "own"
        For j = 32512 To 32651
            If LoadCursor(0, j) = h Then s = CStr(j)
        Next
        Print #1, "pointer"; i; s
        DrawIconEx Picture1.hDC, (i Mod 5) * 34, (i \ 5) * 23, h, 32, 32, 0, 0, 3
    Next
    Picture1.Refresh
    Picture1.MousePointer = 0
    mouse_event 2, 0, 0, 0, 0
    Rest 4500, 2000
    Before "Pressed on PictureBox, over form: PictureBox pointer 2": Picture1.MousePointer = 2: After
    Before "the same: Form pointer 10": MousePointer = 10: After
    Before "the same: PictureBox pointer 0": Picture1.MousePointer = 0: After
    MousePointer = 0
    Rest 4500, 600
    Before "the same, over Button: Button pointer 3": Command1.MousePointer = 3: After
    Before "the same, over Button: PictureBox pointer 7": Picture1.MousePointer = 7: After
    Rest 4500, 6500
    Before "the same, outside the form: PictureBox pointer 2": Picture1.MousePointer = 2: After
    mouse_event 4, 0, 0, 0, 0
    Picture1.MousePointer = 0: Command1.MousePointer = 0
    Rest 1500, 2500
    mouse_event 2, 0, 0, 0, 0
    Rest 4500, 2000
    Before "Pressed on Label, over form: Label pointer 2": Label1.MousePointer = 2: After
    Before "the same: Form pointer 10": MousePointer = 10: After
    Before "the same: Label pointer 0": Label1.MousePointer = 0: After
    mouse_event 4, 0, 0, 0, 0
    MousePointer = 0
    Rest 4500, 600
    mouse_event 2, 0, 0, 0, 0
    Rest 4500, 2000
    Before "Pressed on Button, over form: Button pointer 2": Command1.MousePointer = 2: After
    Before "the same: Form pointer 10": MousePointer = 10: After
    mouse_event 4, 0, 0, 0, 0
    Close #1
    For i = 1 To 500: DoEvents: Sleep 10: Next
    Unload Me
End Sub
