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
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongLong) As LongLong
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal D As LongLong) As LongLong
Private Declare Function XWarpPointer Lib "libX11.so.6" (ByVal D As LongLong, ByVal S As LongLong, ByVal T As LongLong, ByVal A As Long, ByVal B As Long, ByVal W As Long, ByVal H As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function XSync Lib "libX11.so.6" (ByVal D As LongLong, ByVal Discard As Long) As Long
Private Declare Function XFixesGetCursorImage Lib "libXfixes.so.3" (ByVal D As LongLong) As LongLong
Private Declare Function usleep Lib "libc.so.6" (ByVal Micro As Long) As Long
Private Declare Function memcpy Lib "libc.so.6" (T As Any, ByVal F As LongLong, ByVal N As LongLong) As LongLong
Private mD As LongLong
Private mWas As Long
Private mName As String

Private Function Pointer() As Long
    Dim n As LongLong
    memcpy n, XFixesGetCursorImage(mD) + 16, 8
    Pointer = n
End Function

Private Sub Rest(ByVal X As Single, ByVal Y As Single)      ' the mouse rests at a place of the form, in twips
    Dim i As Long
    XWarpPointer mD, 0, XDefaultRootWindow(mD), 0, 0, 0, 0, (Left + (Width - ScaleWidth) / 2 + X) / Screen.TwipsPerPixelX, (Top + Height - ScaleHeight - (Width - ScaleWidth) / 2 + Y) / Screen.TwipsPerPixelY
    XSync mD, 0
    For i = 1 To 20: DoEvents: usleep 10000: Next
End Sub

Private Sub Before(ByVal Name As String)
    mName = Name
    mWas = Pointer
End Sub

Private Sub After()
    Dim Now1 As Long, Later As Long, i As Long
    Now1 = Pointer
    For i = 1 To 20: DoEvents: usleep 10000: Next
    Later = Pointer
    Print #1, mName; ": "; IIf(Now1 <> mWas, "changed at once", "same at once"); ", "; IIf(Later <> mWas, "changed later", "same later")
End Sub

Private Sub Timer1_Timer()
    Dim P1 As StdPicture, P2 As StdPicture
    Timer1.Enabled = False
    mD = XOpenDisplay(0)
    Set P1 = LoadPicture(App.Path & "/a.cur")
    Set P2 = LoadPicture(App.Path & "/a.cur")
    Open App.Path & "/pointer.txt" For Output As #1
    Rest 1500, 900
    Before "PictureBox pointer 2": Picture1.MousePointer = 2: After
    Before "PictureBox icon, pointer still 2": Set Picture1.MouseIcon = P1: After
    Before "PictureBox pointer 99": Picture1.MousePointer = 99: After
    Before "PictureBox other icon": Set Picture1.MouseIcon = P2: After
    Before "PictureBox icon nothing": Set Picture1.MouseIcon = Nothing: After
    Before "PictureBox pointer 0": Picture1.MousePointer = 0: After
    Before "Form pointer 10, mouse on PictureBox": MousePointer = 10: After
    Before "Form pointer 0, mouse on PictureBox": MousePointer = 0: After
    Before "Button pointer 2, mouse on PictureBox": Command1.MousePointer = 2: After
    Before "Screen pointer 11": Screen.MousePointer = 11: After
    Before "PictureBox pointer 5 below Screen's": Picture1.MousePointer = 5: After
    Before "Screen pointer 0": Screen.MousePointer = 0: After
    Rest 1500, 2500
    Before "Label pointer 2": Label1.MousePointer = 2: After
    Before "Label pointer 99": Set Label1.MouseIcon = P1: Label1.MousePointer = 99: After
    Before "Label other icon": Set Label1.MouseIcon = P2: After
    Before "Label pointer 0": Label1.MousePointer = 0: After
    Before "Form pointer 10, mouse on Label": MousePointer = 10: After
    Rest 4500, 2000
    Before "Form pointer 2": MousePointer = 2: After
    Before "Form icon": Set MouseIcon = P1: MousePointer = 99: After
    Before "Form other icon": Set MouseIcon = P2: After
    Before "Form pointer 0": MousePointer = 0: After
    Rest 4500, 600
    Before "Button pointer 3": Command1.MousePointer = 3: After
    Before "Button pointer 0": Command1.MousePointer = 0: After
    Close #1
    Unload Me
End Sub
