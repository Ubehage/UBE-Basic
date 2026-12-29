VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiBrush"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A brush: one color, nothing, lines (hatched), or a bitmap that repeats.
Option Explicit
Inherits GdiThing

Private mStyle As Long            ' BS_SOLID 0, BS_NULL 1, BS_HATCHED 2, BS_PATTERN 3
Private mColor As Long
Private mHatch As Long
Private mMap As GdiBitmap

Friend Property Get Kind() As Long
    Kind = 2
End Property

Friend Sub Take(ByVal Style As Long, ByVal Color As Long, ByVal Hatch As Long)
    mStyle = Style: mColor = PlainColor(Color): mHatch = Hatch
End Sub

' The brush keeps a copy: the program may change or delete its bitmap.
Friend Sub TakePattern(ByVal Map As GdiBitmap)
    mStyle = 3
    Set mMap = Map.Copy()
End Sub

Friend Property Get Style() As Long
    Style = mStyle
End Property

Friend Property Get Color() As Long
    Color = mColor
End Property

Friend Property Get Map() As GdiBitmap
    Set Map = mMap
End Property

' A row of 8 pixels of the lines, the leftmost in bit 128.
Friend Function HatchRow(ByVal Y As Long) As Long
    Dim up As Long, down As Long
    down = 2 ^ (7 - Y): up = 2 ^ Y
    Select Case mHatch
    Case 0: If Y = 3 Then HatchRow = 255              ' HS_HORIZONTAL
    Case 1: HatchRow = 8                              ' HS_VERTICAL
    Case 2: HatchRow = down                           ' HS_FDIAGONAL
    Case 3: HatchRow = up                             ' HS_BDIAGONAL
    Case 4: HatchRow = IIf(Y = 3, 255, 8)             ' HS_CROSS
    Case 5: HatchRow = down Or up                     ' HS_DIAGCROSS
    End Select
End Function
