VERSION 5.00
Begin VB.Form Show1
   Caption         =   "hFont"
   ClientHeight    =   4200
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   7200
   ScaleHeight     =   280
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   480
   StartUpPosition =   0  'Manual
End
Attribute VB_Name = "Show1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' On the left Windows' own functions draw with hFont, on the right Print does with the same font: each pair must look the same.
#If Win32 Then
Private Type Size1
    cx As Long
    cy As Long
End Type
Private Type Rect1
    L As Long
    T As Long
    R As Long
    B As Long
End Type
Private Declare Function SelectObject Lib "gdi32" (ByVal dc As LongPtr, ByVal h As LongPtr) As LongPtr
Private Declare Function TextOut Lib "gdi32" Alias "TextOutW" (ByVal dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare Function DrawText Lib "user32" Alias "DrawTextW" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, r As Rect1, ByVal How As Long) As Long
Private Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32W" (ByVal dc As LongPtr, ByVal s As LongPtr, ByVal n As Long, z As Size1) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal dc As LongPtr, ByVal Mode As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal h As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal How As Long) As Long
#End If

Private Sub Form_Load()
    Dim f As StdFont, i As Long, y As Long, s As String
    AutoRedraw = True
#If Win32 Then
    SetWindowPos hWnd, -1, 0, 0, 0, 0, 19                            ' on top of all: to be looked at
#End If
    s = "Text " & ChrW$(228) & ChrW$(1046)
    y = 10
    For i = 1 To 4
        Set f = New StdFont
        f.Name = Choose(i, "Arial", "Times New Roman", "Courier New", "Arial"): f.Size = Choose(i, 12, 24, 18, 12)
        f.Bold = (i = 2): f.Italic = (i = 3)
        If i = 4 Then f.SetRatio 288, 2540                          ' three times as large as on the screen (96)
        DrawOwn f, s, y
        Set Font = f
        CurrentX = 240: CurrentY = y
        Print s
        y = y + TextHeight(s) + 6
    Next
End Sub

Private Sub DrawOwn(ByVal f As IFont, ByVal s As String, ByVal Y As Long)
#If Win32 Then
    Dim old As LongPtr, z As Size1, r As Rect1
    SetBkMode hDC, 1
    old = SelectObject(hDC, f.hFont)
    GetTextExtentPoint32 hDC, StrPtr(s), Len(s), z
    TextOut hDC, 10, Y, StrPtr(s), Len(s)
    SelectObject hDC, old
    Line (8, Y - 1)-Step(z.cx + 4, z.cy + 2), vbRed, B
#End If
End Sub
