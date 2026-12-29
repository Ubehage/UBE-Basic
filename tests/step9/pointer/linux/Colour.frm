VERSION 5.00
Begin VB.Form FColour 
   Caption         =   "Pointers in colour"
   ClientHeight    =   9000
   ClientLeft      =   900
   ClientTop       =   900
   ClientWidth     =   13500
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   900
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin VB.PictureBox Picture1 
      Height          =   1500
      Left            =   10
      ScaleHeight     =   96
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   96
      TabIndex        =   0
      Top             =   10
      Width           =   1500
   End
End
Attribute VB_Name = "FColour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Linux: the pointer that the X server shows for a MouseIcon, compared with the file's own pixels, and drawn beside them.
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongLong) As LongLong
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal D As LongLong) As LongLong
Private Declare Function XWarpPointer Lib "libX11.so.6" (ByVal D As LongLong, ByVal S As LongLong, ByVal T As LongLong, ByVal A As Long, ByVal B As Long, ByVal W As Long, ByVal H As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function XSync Lib "libX11.so.6" (ByVal D As LongLong, ByVal Discard As Long) As Long
Private Declare Function XFixesGetCursorImage Lib "libXfixes.so.3" (ByVal D As LongLong) As LongLong
Private Declare Function usleep Lib "libc.so.6" (ByVal Micro As Long) As Long
Private Declare Function memcpy Lib "libc.so.6" (T As Any, ByVal F As LongLong, ByVal N As LongLong) As LongLong

Private Sub Wait1()
    Dim i As Long
    For i = 1 To 20: DoEvents: usleep 10000: Next
End Sub

' A cursor of 48 x 48 dots: a ring from red to blue with soft edges, half transparent in the middle.
Private Sub MakeRing(ByVal Path As String)
    Dim b(0 To 9637) As Byte, x As Long, y As Long, i As Long, r As Double, a As Double, f As Integer
    b(2) = 2: b(4) = 1: b(6) = 48: b(7) = 48: b(10) = 10: b(12) = 20        ' the place that points: 10, 20
    b(14) = 9616 And 255: b(15) = 9616 \ 256: b(18) = 22                    ' how many bytes, and where
    b(22) = 40: b(26) = 48: b(30) = 96: b(34) = 1: b(36) = 32
    For y = 0 To 47
        For x = 0 To 47
            r = Sqr((x - 23.5) ^ 2 + (y - 23.5) ^ 2)
            a = 9 - Abs(r - 16)
            If a < 0 Then a = 0
            If a > 4 Then a = 4
            If r < 12 And a < 2 Then a = 2
            i = 62 + ((47 - y) * 48 + x) * 4
            b(i) = x * 5: b(i + 1) = y * 2: b(i + 2) = 255 - x * 5: b(i + 3) = a * 255 \ 4
        Next
    Next
    f = FreeFile
    Open Path For Binary As #f
    Put #f, , b
    Close #f
End Sub

' What the file has at Offset for a cursor of 32 bits without compression: Wide times Wide dots, the lowest row first.
Private Sub Show1(ByVal Name As String, ByVal Row As Long)
    Dim p As LongLong, q As LongLong, d As LongLong, s(0 To 11) As Integer, x As Long, y As Long, n As Long, soft As Long, colours As Long, wrong As Long
    Dim b() As Byte, f As Integer, i As Long, a As Long, k As Long, at As Long, w As Long, v As Long, t As StdPicture
    If Dir$(App.Path & "/" & Name) = "" Then Exit Sub
    Set t = LoadPicture(App.Path & "/" & Name, vbLPCustom, , 48, 48)
    Set Picture1.MouseIcon = t
    Wait1
    p = XFixesGetCursorImage(mD)
    memcpy s(0), p, 12
    memcpy q, p + 24, 8
    f = FreeFile
    Open App.Path & "/" & Name For Binary As #f
    ReDim b(0 To LOF(f) - 1): Get #f, , b: Close #f
    For i = 0 To b(4) - 1                                 ' the picture of 48 dots with 32 bits
        If b(6 + i * 16) = 48 Then
            memcpy at, VarPtr(b(6 + i * 16 + 12)), 4
            If b(at + 14) = 32 Then w = at + 40
        End If
    Next
    For y = 0 To s(3) - 1
        For x = 0 To s(2) - 1
            memcpy d, q + n * 8, 8
            d = d And 4294967295^                         ' (a solid dot comes as a negative number)
            a = (d \ 16777216) And 255
            If a > 0 And a < 255 Then soft = soft + 1
            If (d And 255) <> ((d \ 256) And 255) Or (d And 255) <> ((d \ 65536) And 255) Then colours = colours + 1
            If w > 0 And s(2) = 48 Then
                i = w + ((47 - y) * 48 + x) * 4
                If Abs(b(i + 3) - a) > 1 Then wrong = wrong + 1
                For k = 0 To 2
                    v = (b(i + k) * CLng(b(i + 3)) + 127) \ 255
                    If Abs(v - (d \ 256 ^ k And 255)) > 2 Then wrong = wrong + 1: Exit For
                Next
            End If
            ' on a ground of blue and white
            v = IIf(((x \ 4) + (y \ 4)) Mod 2 = 0, 255, 160)
            Line (130 + x * 4 + Row * 250, 40 + y * 4)-Step(3, 3), RGB(((d \ 65536) And 255) + v * (255 - a) \ 255, ((d \ 256) And 255) + v * (255 - a) \ 255, (d And 255) + 255 * (255 - a) \ 255), BF
            n = n + 1
        Next
    Next
    PaintPicture t, 130 + Row * 250, 250, 192, 192
    CurrentX = 130 + Row * 250: CurrentY = 10: Print Name; s(2); "x"; s(3); "spot"; s(4); s(5)
    Print #1, Name; ":"; s(2); "x"; s(3); ", spot"; s(4); s(5); ", soft dots"; soft; ", coloured dots"; colours; ", other than in the file"; IIf(w = 0, " -", wrong)
End Sub

Private mD As LongLong

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    mD = XOpenDisplay(0)
    Open App.Path & "/colour.txt" For Output As #1
    XWarpPointer mD, 0, XDefaultRootWindow(mD), 0, 0, 0, 0, (Left + 900) / Screen.TwipsPerPixelX, (Top + Height - 8100) / Screen.TwipsPerPixelY
    XSync mD, 0
    Picture1.MousePointer = 99
    MakeRing App.Path & "/ring.cur"
    Show1 "ring.cur", 0
    Show1 "two.cur", 1
    Show1 "a.cur", 2
    Close #1
    Dim i As Long
    For i = 1 To 40: Wait1: Next
    Unload Me
End Sub
