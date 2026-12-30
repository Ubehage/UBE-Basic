VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Shadow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A picture in memory of an area of a window, for ActiveX controls without a window (compiler/DESIGN.md "Controls without a window"): what is there
' already is fetched, the control draws over it, and it is put back. Its pixels go from the top left on, 4 bytes each.
Option Explicit

Private mDc As LongLong
Private mBmp As LongLong
Private mFirst As LongLong
Private mBits As LongLong
Private mWide As Long
Private mHigh As Long

Friend Sub Start(ByVal Wide As Long, ByVal High As Long)
    Dim dc As LongLong, h(0 To 9) As Long      ' BITMAPINFOHEADER
    mWide = IIf(Wide < 1, 1, Wide): mHigh = IIf(High < 1, 1, High)
    h(0) = 40: h(1) = mWide: h(2) = -mHigh: h(3) = &H200001
    dc = Win32.GetDC(0)
    mDc = Win32.CreateCompatibleDC(dc)
    mBmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    Win32.ReleaseDC 0, dc
    If mBmp = 0 Then RaiseNumber 7
    mFirst = Win32.SelectObject(mDc, mBmp)
End Sub

Private Sub Class_Terminate()
    If mDc = 0 Then Exit Sub
    If mBmp <> 0 Then Win32.SelectObject mDc, mFirst: Win32.DeleteObject mBmp
    Win32.DeleteDC mDc
End Sub

Friend Property Get Dc() As LongLong
    Dc = mDc
End Property

Friend Property Get Wide() As Long
    Wide = mWide
End Property

Friend Property Get High() As Long
    High = mHigh
End Property

' The area of Other at X, Y, of the size W, H (0: its own).
Friend Sub Fetch(ByVal Other As LongLong, ByVal X As Long, ByVal Y As Long, Optional ByVal W As Long, Optional ByVal H As Long)
    If W = 0 Or (W = mWide And H = mHigh) Then
        Win32.BitBlt mDc, 0, 0, mWide, mHigh, Other, X, Y, &HCC0020
    Else
        Win32.StretchBlt mDc, 0, 0, mWide, mHigh, Other, X, Y, W, H, &HCC0020
    End If
End Sub

Friend Sub Give(ByVal Other As LongLong, ByVal X As Long, ByVal Y As Long, Optional ByVal W As Long, Optional ByVal H As Long)
    If W = 0 Or (W = mWide And H = mHigh) Then
        Win32.BitBlt Other, X, Y, mWide, mHigh, mDc, 0, 0, &HCC0020
    Else
        Win32.StretchBlt Other, X, Y, W, H, mDc, 0, 0, mWide, mHigh, &HCC0020
    End If
End Sub

' The same with pixels in memory, for another module that does not know the contexts here (Linux).
Friend Sub Take(ByVal Pixels As LongLong)
    Win32.GdiFlush
    MemCopy mBits, Pixels, CLngLng(mWide) * mHigh * 4
End Sub

Friend Property Get Bits() As LongLong
    Win32.GdiFlush
    Bits = mBits
End Property
