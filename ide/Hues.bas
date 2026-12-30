Attribute VB_Name = "Hues"
' Colours by hue, saturation and luminance, each from 0 to 240, with the whole numbers that Windows' colour dialog has.
Option Explicit

Private Const MOST As Long = 240

Public Sub HueOf(ByVal Color As Long, ByRef Hue As Long, ByRef Sat As Long, ByRef Lum As Long)
    Dim r As Long, g As Long, b As Long, high As Long, low As Long, d As Long, dr As Long, dg As Long, db As Long, both As Long
    r = Color And 255: g = Color \ 256 And 255: b = Color \ 65536 And 255
    high = IIf(r > g, r, g): If b > high Then high = b
    low = IIf(r < g, r, g): If b < low Then low = b
    d = high - low: both = high + low
    Lum = (both * MOST + 255) \ 510
    If d = 0 Then Hue = 160: Sat = 0: Exit Sub             ' (a gray has no hue: Windows shows 160)
    If Lum > MOST \ 2 Then both = 510 - both
    Sat = (d * MOST + both \ 2) \ both
    dr = ((high - r) * 40 + d \ 2) \ d
    dg = ((high - g) * 40 + d \ 2) \ d
    db = ((high - b) * 40 + d \ 2) \ d
    If r = high Then
        Hue = db - dg
    ElseIf g = high Then
        Hue = 80 + dr - db
    Else
        Hue = 160 + dg - dr
    End If
    If Hue < 0 Then Hue = Hue + MOST
    If Hue > MOST Then Hue = Hue - MOST
End Sub

Public Function ColorOf(ByVal Hue As Long, ByVal Sat As Long, ByVal Lum As Long) As Long
    Dim m1 As Long, m2 As Long, v As Long
    If Sat = 0 Then v = Lum * 255 \ MOST: ColorOf = RGB(v, v, v): Exit Function
    If Lum <= MOST \ 2 Then m2 = (Lum * (MOST + Sat) + MOST \ 2) \ MOST Else m2 = Lum + Sat - (Lum * Sat + MOST \ 2) \ MOST
    m1 = 2 * Lum - m2
    ColorOf = RGB(Part(m1, m2, Hue + 80), Part(m1, m2, Hue), Part(m1, m2, Hue - 80))
End Function

Private Function Part(ByVal M1 As Long, ByVal M2 As Long, ByVal Hue As Long) As Long
    Dim v As Long
    If Hue < 0 Then Hue = Hue + MOST
    If Hue > MOST Then Hue = Hue - MOST
    If Hue < 40 Then
        v = M1 + ((M2 - M1) * Hue + 20) \ 40
    ElseIf Hue < 120 Then
        v = M2
    ElseIf Hue < 160 Then
        v = M1 + ((M2 - M1) * (160 - Hue) + 20) \ 40
    Else
        v = M1
    End If
    Part = (v * 255 + MOST \ 2) \ MOST
End Function
