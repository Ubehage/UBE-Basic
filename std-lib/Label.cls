VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Label"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Label (vb6-lang/21-controls-a.md "Label"): it has no window; its form draws it and gives it the mouse.
Option Explicit
Inherits Windowless
Hides OLEDragMode
Shows DataSource DataField DataMember DataChanged DataFormat
Shows LinkTopic LinkItem LinkMode LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend

Public Event Change()
Public Event LinkOpen(Cancel As Integer)
Public Event LinkClose()
Public Event LinkError(LinkErr As Integer)
Public Event LinkNotify()

Private mCaption As String
Private mAlign As Long
Private mAuto As Boolean
Private mWrap As Boolean
Private mSolid As Long            ' BackStyle
Private mBorder As Long
Private mAccess As Boolean        ' UseMnemonic

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mCaption = "": mAlign = 0: mAuto = False: mWrap = False: mSolid = 1: mBorder = 0: mAccess = True
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Label
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mAlign = o.Alignment: mAuto = o.AutoSize: mWrap = o.WordWrap: mSolid = o.BackStyle: mBorder = o.BorderStyle: mAccess = o.UseMnemonic
End Sub

Friend Sub LinkSays(ByVal What As Long, ByVal Number As Integer, ByRef Cancel As Integer)
    Select Case What
    Case 1: RaiseEvent LinkOpen(Cancel)
    Case 2: RaiseEvent LinkClose
    Case 3: RaiseEvent LinkError(Number)
    Case 4: RaiseEvent LinkNotify
    End Select
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = mCaption
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Caption = TextOfField(NewValue)
End Property

Friend Function AccessText() As String
    If mAccess Then AccessText = mCaption
End Function

Friend Sub AccessPressed(ByVal Alone As Boolean)
    Dim done As Boolean
    done = FormOf().FocusNext(Me, False)
End Sub

' ---------------------------------------------------------------- how it looks

Friend Function IsSolid() As Boolean
    IsSolid = mSolid = 1
End Function

Friend Sub LooksChanged()
    FitText
    Redraw
End Sub

Friend Sub Build()
    FitText
End Sub

' DrawText's flags: DT_EXPANDTABS is not among them (as VB6: a tab has no width).
Private Function TextFlags() As Long
    TextFlags = Choose(mAlign + 1, 0, 2, 1) Or 16                    ' DT_LEFT, DT_RIGHT, DT_CENTER; DT_WORDBREAK
    If Not mAccess Then TextFlags = TextFlags Or 2048                ' DT_NOPREFIX
    If OwnRight Then TextFlags = TextFlags Or &H20000                ' DT_RTLREADING
End Function

' What the border takes of the width and of the height, both sides together.
Private Function BorderPixels() As Long
    BorderPixels = 2 * EdgeOf(mBorder)
End Function

' AutoSize: the size of the text. The side that Alignment names stays where it is.
Private Sub FitText()
    Dim dc As LongLong, old As LongLong, r(0 To 3) As Long, flags As Long, w As Long, h As Long, x As Long, s As String, edge As Long
    If Not mAuto Or FormOf() Is Nothing Then Exit Sub
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, OwnFont.Handle())
    flags = TextFlags() Or 1024                                      ' DT_CALCRECT
    edge = BorderPixels()
    If mWrap Then r(2) = ToPixels(TwipsWidth) - edge Else flags = flags And Not 16
    s = mCaption
    If s = "" Then s = " "
    Win32.DrawTextW dc, StrPtr(s), Len(s), VarPtr(r(0)), flags
    old = Win32.SelectObject(dc, old)
    Win32.ReleaseDC 0, dc
    w = ToTwips(r(2) + edge): h = ToTwips(r(3) + edge)
    If mCaption = "" Then w = ToTwips(edge)
    If mWrap And w < TwipsWidth + 15 Then w = TwipsWidth              ' (wider only for a word that does not fit)
    x = TwipsLeft
    If mAlign = 1 Then x = x + TwipsWidth - w
    If mAlign = 2 Then x = x + (TwipsWidth - w) \ 2
    PutSize x, TwipsTop, w, h
End Sub

Friend Sub Draw(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, old As LongLong
    PixelPlace r
    If mSolid = 1 Then Win32.FillRect Dc, VarPtr(r(0)), BackBrush()
    DrawBorder Dc, r, mBorder
    If mCaption = "" Then Exit Sub
    old = Win32.SelectObject(Dc, OwnFont.Handle())
    Win32.SetBkMode Dc, 1                                            ' TRANSPARENT
    If IsOn Then Win32.SetTextColor Dc, RealColor(OwnFore) Else Win32.SetTextColor Dc, DimText(RealColor(OwnFore), RealColor(OwnBack))
    Win32.DrawTextW Dc, StrPtr(mCaption), Len(mCaption), VarPtr(r(0)), TextFlags()
    old = Win32.SelectObject(Dc, old)
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Caption() As String
Attribute Caption.VB_UserMemId = 0
    Ready
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    If NewCaption = mCaption Then Exit Property
    mCaption = NewCaption
    LooksChanged
    If Not IsRaw Then Altered: RaiseEvent Change
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mAlign
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Ready
    If NewAlignment < 0 Or NewAlignment > 2 Then RaiseNumber 380
    mAlign = NewAlignment
    Redraw
End Property

Public Property Get AutoSize() As Boolean
    Ready
    AutoSize = mAuto
End Property

Public Property Let AutoSize(ByVal NewAuto As Boolean)
    Ready
    mAuto = NewAuto
    If Not IsRaw Then LooksChanged
End Property

Public Property Get WordWrap() As Boolean
    Ready
    WordWrap = mWrap
End Property

Public Property Let WordWrap(ByVal NewWrap As Boolean)
    Ready
    mWrap = NewWrap
    If Not IsRaw Then LooksChanged
End Property

Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mSolid
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mSolid = NewStyle
    Redraw
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Dim was As Long
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    was = BorderPixels()
    mBorder = NewStyle
    ' (the lines of a label that sizes itself stay as wide as they are)
    If mAuto And mWrap And Not IsRaw Then PutSize TwipsLeft, TwipsTop, TwipsWidth + ToTwips(BorderPixels() - was), TwipsHeight
    If Not IsRaw Then LooksChanged
End Property

Public Property Get UseMnemonic() As Boolean
    Ready
    UseMnemonic = mAccess
End Property

Public Property Let UseMnemonic(ByVal NewUse As Boolean)
    Ready
    mAccess = NewUse
    If Not IsRaw Then LooksChanged
End Property
