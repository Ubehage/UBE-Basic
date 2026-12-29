VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Control"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' This project's copy of procedures of the library (Control.cls). What is unchanged here stays the library's own.
Option Explicit
Inherits Visual
Hides ScaleMode ScaleLeft ScaleTop ScaleWidth ScaleHeight ScaleX ScaleY Scale CurrentX CurrentY DrawMode DrawStyle DrawWidth FillStyle FillColor
Hides FontTransparent AutoRedraw HasDC hDC Line Circle PSet Point Cls [@Print] TextWidth TextHeight Picture Image PaintPicture
Hides DataSource DataField DataMember DataChanged DataFormat

Private mForm As LongLong         ' the form's address; 0 when that is gone
Attribute mForm.UBE_CopyOf = "21d2ccfd5d24d81e"
Private mRaw As Boolean           ' its form is setting its first properties: places are twips then, whatever the units
Attribute mRaw.UBE_CopyOf = "4b38540c7143a07f"
Private mX As Long                ' its place there and its size, in twips
Attribute mX.UBE_CopyOf = "0e010cb3600fdab5"
Private mY As Long
Attribute mY.UBE_CopyOf = "5655854437fa5da1"
Private mW As Long
Attribute mW.UBE_CopyOf = "45ac9421082557dc"
Private mH As Long
Attribute mH.UBE_CopyOf = "08b9839a6167ac54"

' The edge of the form that it keeps to (Align), 0 for none; and its place there.
Friend Property Get DockedAt() As Long
Attribute DockedAt.UBE_CopyOf = "4e3755a8079c11af"
End Property

' It was moved, sized, shown or hidden.
Friend Sub PlaceChanged()
Attribute PlaceChanged.UBE_CopyOf = "4473ceb51b8861c5"
    PutWindow ToPixels(mH)
End Sub

' Its window goes to its place; High: how high it is to be, in pixels.
Friend Sub PutWindow(ByVal High As Long)
Attribute PutWindow.UBE_CopyOf = "036d0cd71e713292"
    If Handle = 0 Then Exit Sub
    Win32.SetWindowPos Handle, 0, ToPixels(mX), ToPixels(mY), ToPixels(mW), High, 20     ' SWP_NOZORDER, SWP_NOACTIVATE
End Sub

Friend Sub PutSize(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
Attribute PutSize.UBE_CopyOf = "445b82127dd91f3c"
    If W < 0 Or H < 0 Then RaiseNumber 380
    If X = mX And Y = mY And W = mW And H = mH Then Exit Sub
    mX = X + 300: mY = Y: mW = W: mH = H
    If mRaw Then Exit Sub
    PlaceChanged
    If DockedAt <> 0 Then FormObject(mForm).DockAll
End Sub
