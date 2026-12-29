VERSION 5.00
Begin VB.Form ResForm
   AutoRedraw      =   -1  'True
   BackColor       =   &H00C0C0C0&
   Caption         =   "Resources"
   ClientHeight    =   4500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7500
   LinkTopic       =   "Form1"
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   500
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1
      Enabled         =   0   'False
      Interval        =   5000
      Left            =   6960
      Top             =   3960
   End
   Begin VB.Image Image1
      Height          =   495
      Left            =   120
      Top             =   3720
      Width           =   1215
   End
End
Attribute VB_Name = "ResForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Places As Long
Private Started As Single

' Draws the picture in the next place and gives the size and the sum of its pixels.
Public Function PutOne(ByVal P As StdPicture) As String
    Dim x As Long, y As Long, i As Long, j As Long, s As Double, w As Long, h As Long
    x = 8 + (Places Mod 8) * 60: y = 8 + (Places \ 8) * 60
    Places = Places + 1
    PaintPicture P, x, y
    w = ScaleX(P.Width, vbHimetric, vbPixels): h = ScaleY(P.Height, vbHimetric, vbPixels)
    For j = 0 To 55
        For i = 0 To 55
            s = s * 31 + Point(x + i, y + j)
            s = s - Int(s / 1000003) * 1000003
        Next
    Next
    PutOne = ", pixels " & w & " x " & h & ", sum " & s
End Function

Public Sub Finish()
    Dim p As StdPicture
    Set Image1.Picture = LoadResPicture("PHOTO", vbResBitmap)
    Set Icon = LoadResPicture(202, vbResIcon)
    MousePointer = vbCustom
    Set MouseIcon = LoadResPicture(302, vbResCursor)
    Report "Image1 " & Image1.Width & " x " & Image1.Height & ", icon type " & Icon.Type & ", mouse type " & MouseIcon.Type
    Set p = LoadResPicture(103, vbResBitmap)
    SavePicture p, App.Path & "\res103.bmp"
    Report "saved " & FileLen(App.Path & "\res103.bmp")
    Timer1.Enabled = True
    Started = Timer
End Sub

Private Sub Timer1_Timer()
    Report "shown for five seconds: " & (Timer - Started > 4)
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Timer1.Enabled = False
    Done
End Sub
