VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Scales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The units of a form or of a control that holds others or is drawn on: ScaleMode and what goes with it (vb6-lang/20-forms.md
' "Coordinates and units"). Inside, everything is in twips from the corner of the area.
Option Explicit

Private mMode As Long
Private mUnitX As Double        ' twips in a unit; below 0 when the axis is turned round
Private mUnitY As Double
Private mLeft As Single
Private mTop As Single
Private mAreaX As Double        ' the size of the area
Private mAreaY As Double
Private mWantX As Single        ' the size it is to have in units, from before there was an area
Private mWantY As Single
Private mPixelX As Double       ' twips in a pixel
Private mPixelY As Double

Private Sub Class_Initialize()
    mMode = 1: mUnitX = 1: mUnitY = 1
    mPixelX = 1440# / ScreenDpi(): mPixelY = mPixelX
End Sub

Friend Sub SetArea(ByVal Width As Double, ByVal Height As Double)
    mAreaX = Width: mAreaY = Height
    If mWantX <> 0 And Width <> 0 Then mUnitX = Width / mWantX: mWantX = 0
    If mWantY <> 0 And Height <> 0 Then mUnitY = Height / mWantY: mWantY = 0
End Sub

' It has other pixels than the screen's.
Friend Sub SetPixel(ByVal Wide As Double, ByVal High As Double)
    mPixelX = Wide: mPixelY = High
    If mMode = 3 Then mUnitX = Wide: mUnitY = High
End Sub

' Twips in one unit of Mode (1 to 8).
Private Function UnitOf(ByVal Mode As Long, ByVal Down As Boolean) As Double
    Select Case Mode
    Case 1: UnitOf = 1
    Case 2: UnitOf = 20
    Case 3: UnitOf = IIf(Down, mPixelY, mPixelX)
    Case 4: If Down Then UnitOf = 240 Else UnitOf = 120
    Case 5: UnitOf = 1440
    Case 6: UnitOf = 1440 / 25.4
    Case 7: UnitOf = 1440 / 2.54
    Case 8: UnitOf = 1440# / 2540
    End Select
End Function

Friend Property Get Mode() As Integer
    Mode = mMode
End Property

Friend Property Let Mode(ByVal NewMode As Integer)
    If NewMode < 0 Or NewMode > 7 Then RaiseNumber 380
    mMode = NewMode
    If NewMode = 0 Then Exit Property
    mLeft = 0: mTop = 0
    mUnitX = UnitOf(NewMode, False)
    mUnitY = UnitOf(NewMode, True)
End Property

Friend Property Get OriginX() As Single
    OriginX = mLeft
End Property

Friend Property Let OriginX(ByVal V As Single)
    mLeft = V: mMode = 0
End Property

Friend Property Get OriginY() As Single
    OriginY = mTop
End Property

Friend Property Let OriginY(ByVal V As Single)
    mTop = V: mMode = 0
End Property

Friend Property Get SizeX() As Single
    SizeX = mAreaX / mUnitX
End Property

Friend Property Let SizeX(ByVal V As Single)
    If V = 0 Then RaiseNumber 380
    If mAreaX <> 0 Then mUnitX = mAreaX / V Else mWantX = V
    mMode = 0
End Property

Friend Property Get SizeY() As Single
    SizeY = mAreaY / mUnitY
End Property

Friend Property Let SizeY(ByVal V As Single)
    If V = 0 Then RaiseNumber 380
    If mAreaY <> 0 Then mUnitY = mAreaY / V Else mWantY = V
    mMode = 0
End Property

' A place and a length: twips in units, and back (whole twips, reckoned in Singles, as in VB6).
Friend Function PlaceX(ByVal Twips As Double) As Single
    PlaceX = Twips / mUnitX + mLeft
End Function

Friend Function PlaceY(ByVal Twips As Double) As Single
    PlaceY = Twips / mUnitY + mTop
End Function

Friend Function LengthX(ByVal Twips As Double) As Single
    LengthX = Abs(Twips / mUnitX)
End Function

Friend Function LengthY(ByVal Twips As Double) As Single
    LengthY = Abs(Twips / mUnitY)
End Function

Friend Function TwipsX(ByVal Place As Double) As Long
    TwipsX = CSng((Place - mLeft) * mUnitX)
End Function

Friend Function TwipsY(ByVal Place As Double) As Long
    TwipsY = CSng((Place - mTop) * mUnitY)
End Function

' A length with its direction: for Step, and for TextWidth and TextHeight.
Friend Function StepX(ByVal Length As Double) As Long
    StepX = CSng(Length * mUnitX)
End Function

Friend Function StepY(ByVal Length As Double) As Long
    StepY = CSng(Length * mUnitY)
End Function

Friend Function UnitsX(ByVal Twips As Double) As Single
    UnitsX = Twips / mUnitX
End Function

Friend Function UnitsY(ByVal Twips As Double) As Single
    UnitsY = Twips / mUnitY
End Function

Friend Function TwipsWide(ByVal Length As Double) As Long
    TwipsWide = CSng(Length * Abs(mUnitX))
End Function

Friend Function TwipsHigh(ByVal Length As Double) As Long
    TwipsHigh = CSng(Length * Abs(mUnitY))
End Function

' ScaleX and ScaleY.
Friend Function Convert(ByVal Length As Single, FromScale As Variant, ToScale As Variant, ByVal Down As Boolean) As Single
    Dim a As Long, b As Long, x As Double, y As Double
    a = 8: b = mMode
    If Not IsMissing(FromScale) Then a = FromScale
    If Not IsMissing(ToScale) Then b = ToScale
    If a < 0 Or a > 8 Or b < 0 Or b > 8 Then RaiseNumber 5
    If a = 0 Then x = IIf(Down, mUnitY, mUnitX) Else x = UnitOf(a, Down)
    If b = 0 Then y = IIf(Down, mUnitY, mUnitX) Else y = UnitOf(b, Down)
    Convert = Length * x / y
End Function
