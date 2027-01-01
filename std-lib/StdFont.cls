VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StdFont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Index", "1"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
Attribute VB_Ext_KEY = "Homes", "-"
' A font (vb6-lang/20-forms.md "Font, FontName, ..."). Forms and controls may share one: whoever has it hears of a change.
' It is no thread's: what is asked of it is done where it is asked, and each form or control hears of a change on its own thread (Visual).
Option Explicit

Public Event FontChanged(ByVal PropertyName As String)

Private mName As String
Private mSize As Double           ' as asked for, in points
Private mWeight As Long
Private mItalic As Boolean
Private mUnderline As Boolean
Private mStrike As Boolean
Private mCharset As Long
Private mHandle As LongLong       ' Windows' font, made when it is needed; 0 after a change
Private mReal As Double           ' its size, in points: whole pixels
Private mFar As LongLong          ' the font of another program that this one is like, and changes with it (FarLooks.LookCast)
Private mDpi As Double            ' of what it is for (a printer, SetRatio), 0: the screen's
#If GtkControls Then
Private mEven As LongLong         ' the same with gray edges
#End If

Private Sub Class_Initialize()
    mName = "MS Sans Serif"
    mSize = 8.25
    mWeight = 400
End Sub

Private Sub Class_Terminate()
    GiveBack mHandle
#If GtkControls Then
    GiveBack mEven
#End If
    If mFar <> 0 Then ObjRelease mFar
End Sub

' Far is counted already.
Friend Sub Follow(ByVal Far As LongLong)
    mFar = Far
End Sub

' This font does not use the handle any more; AddRefHfont may keep it.
Private Sub GiveBack(ByVal h As LongLong)
    Dim k As Long
    If h = 0 Then Exit Sub
    If FontGivesBack = 0 Then Win32.DeleteObject h Else k = ComCall(FontGivesBack, -1, h)
End Sub

Private Sub Changed(ByVal What As String)
    Dim old As LongLong, k As Long
#If GtkControls Then
    Dim old2 As LongLong
    old2 = mEven: mEven = 0
#End If
    If mFar <> 0 Then k = ComCall(FontFollows, -1, ObjPtr(Me), mFar, StrPtr(What))
    old = mHandle                 ' in use until everybody has the new one
    mHandle = 0
    RaiseEvent FontChanged(What)
    GiveBack old
#If GtkControls Then
    GiveBack old2
#End If
End Sub

' For a printer.
Friend Property Let Dpi(ByVal NewDpi As Double)
    If NewDpi = mDpi Then Exit Property
    mDpi = NewDpi
    Changed "Size"
End Property

Friend Property Get Dpi() As Double
    Dpi = mDpi
End Property

' Windows' font.
Friend Function Handle() As LongLong
    Dim dc As LongLong, tm(0 To 14) As Long, old As LongLong, dpi As Double, h As LongLong, size As Double, look As Long
    If ProjectCarried Then
        ' (Several threads may ask at once: each makes one, the first one stays. Nothing but this object's own numbers is used under the lock.)
        Do
            Handle = mHandle
            If Handle <> 0 Then Exit Function
            size = mSize: look = LookNow()
            dpi = mDpi
            If dpi = 0 Then dpi = ScreenDpi()
            h = Win32.CreateFontW(-Int(size * dpi / 72 + 0.5), 0, 0, 0, mWeight, -mItalic, -mUnderline, -mStrike, mCharset, 0, 0, 0, 0, StrPtr(mName))
            dc = Win32.GetDC(0)
            old = Win32.SelectObject(dc, h)
            Win32.GetTextMetricsW dc, VarPtr(tm(0))
            old = Win32.SelectObject(dc, old)
            Win32.ReleaseDC 0, dc
            SysLockEnter FontGate
            ' (not when the font was changed meanwhile)
            If mHandle = 0 And size = mSize And look = LookNow() Then mHandle = h: h = 0: mReal = (tm(0) - tm(3)) * 72 / dpi
            Handle = mHandle
            SysLockLeave FontGate
            If h <> 0 Then Win32.DeleteObject h
        Loop While Handle = 0 And h <> 0            ' (0: Windows has no room for another font)
        Exit Function
    End If
    If mHandle = 0 Then
        dpi = mDpi
        If dpi = 0 Then dpi = ScreenDpi()
        mHandle = Win32.CreateFontW(-Int(mSize * dpi / 72 + 0.5), 0, 0, 0, mWeight, -mItalic, -mUnderline, -mStrike, mCharset, 0, 0, 0, 0, StrPtr(mName))
        dc = Win32.GetDC(0)
        old = Win32.SelectObject(dc, mHandle)
        Win32.GetTextMetricsW dc, VarPtr(tm(0))
        old = Win32.SelectObject(dc, old)
        Win32.ReleaseDC 0, dc
        mReal = (tm(0) - tm(3)) * 72 / dpi     ' tmHeight, tmInternalLeading
    End If
    Handle = mHandle
End Function

Private Function LookNow() As Long
    LookNow = (mWeight And &HFFFF&) Or (mItalic And &H10000) Or (mUnderline And &H20000) Or (mStrike And &H40000) Or (mCharset And 255) * &H100000
End Function

#If GtkControls Then
' The same font, whose letters get gray edges and no colored ones (ClearType): GTK's own texts have them too, and only these can follow another theme
' (Canvas.Retint).
Friend Function Even() As LongLong
    Dim dpi As Double, size As Double, look As Long, h As LongLong
    Do
        Even = mEven
        If Even <> 0 Then Exit Function
        size = mSize: look = LookNow()
        dpi = mDpi
        If dpi = 0 Then dpi = ScreenDpi()
        h = Win32.CreateFontW(-Int(size * dpi / 72 + 0.5), 0, 0, 0, mWeight, -mItalic, -mUnderline, -mStrike, mCharset, 0, 0, 4, 0, StrPtr(mName))      ' ANTIALIASED_QUALITY
        If ProjectCarried Then
            ' (several threads, as in Handle)
            SysLockEnter FontGate
            If mEven = 0 And size = mSize And look = LookNow() Then mEven = h: h = 0
            Even = mEven
            SysLockLeave FontGate
            If h <> 0 Then Win32.DeleteObject h
        Else
            mEven = h: Even = h
            Exit Function
        End If
    Loop While Even = 0 And h <> 0
End Function
#End If

' The size that it was given; Size is that of the whole pixels which came of it.
Friend Property Get Asked() As Double
    Asked = mSize
End Property

' All as Other has it.
Friend Sub Take(ByVal Other As StdFont)
    mName = Other.Name
    mSize = Other.Asked
    mWeight = Other.Weight
    mItalic = Other.Italic: mUnderline = Other.Underline: mStrike = Other.Strikethrough
    mCharset = Other.Charset
    Changed "Name"
End Sub

' There is a font of this name.
Friend Function Exists(ByVal Face As String) As Boolean
    Dim h As LongLong, dc As LongLong, old As LongLong, got As String, n As Long
    If Face = "" Then Exit Function
    h = Win32.CreateFontW(-11, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(Face))
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, h)
    got = Space$(64)
    n = Win32.GetTextFaceW(dc, 64, StrPtr(got))
    old = Win32.SelectObject(dc, old)
    Win32.ReleaseDC 0, dc
    Win32.DeleteObject h
    Exists = (LCase$(Strings.Left$(got, n - 1)) = LCase$(Face))
End Function

Public Property Get Name() As String
Attribute Name.VB_UserMemId = 0
    Name = mName
End Property

Public Property Let Name(ByVal NewName As String)
    If NewName = mName Then Exit Property
    mName = NewName
    Changed "Name"
End Property

Public Property Get Size() As Currency
    Dim h As LongLong
    h = Handle()
    Size = mReal
End Property

Public Property Let Size(ByVal NewSize As Currency)
    If NewSize <= 0 Then RaiseNumber 380
    If NewSize = mSize Then Exit Property
    mSize = NewSize
    Changed "Size"
End Property

Public Property Get Weight() As Integer
    Weight = mWeight
End Property

' (Windows' fonts have these two.)
Public Property Let Weight(ByVal NewWeight As Integer)
    Dim w As Long
    w = 400
    If NewWeight > 550 Then w = 700
    If w = mWeight Then Exit Property
    mWeight = w
    Changed "Weight"
End Property

Public Property Get Bold() As Boolean
    Bold = mWeight > 550
End Property

Public Property Let Bold(ByVal NewBold As Boolean)
    If NewBold = (mWeight > 550) Then Exit Property
    If NewBold Then mWeight = 700 Else mWeight = 400
    Changed "Bold"
End Property

Public Property Get Italic() As Boolean
    Italic = mItalic
End Property

Public Property Let Italic(ByVal NewItalic As Boolean)
    If NewItalic = mItalic Then Exit Property
    mItalic = NewItalic
    Changed "Italic"
End Property

Public Property Get Underline() As Boolean
    Underline = mUnderline
End Property

Public Property Let Underline(ByVal NewUnderline As Boolean)
    If NewUnderline = mUnderline Then Exit Property
    mUnderline = NewUnderline
    Changed "Underline"
End Property

Public Property Get Strikethrough() As Boolean
    Strikethrough = mStrike
End Property

Public Property Let Strikethrough(ByVal NewStrike As Boolean)
    If NewStrike = mStrike Then Exit Property
    mStrike = NewStrike
    Changed "Strikethrough"
End Property

Public Property Get Charset() As Integer
    Charset = mCharset
End Property

Public Property Let Charset(ByVal NewCharset As Integer)
    If NewCharset = mCharset Then Exit Property
    mCharset = NewCharset
    Changed "Charset"
End Property

' ---------------------------------------------------------------- what IFont has besides

' Windows' font, for the functions that draw text; on Linux it is for UBE's own functions only. It is gone when the font changes or ends (AddRefHfont).
Public Property Get hFont() As LongPtr
    hFont = Handle()
End Property

' The font may change or end now: this handle stays until ReleaseHfont has come as often, of this font or of any other.
Public Sub AddRefHfont(ByVal hFont As LongPtr)
    If hFont = 0 Then RaiseNumber &H80004003
    HoldFont hFont
End Sub

Public Sub ReleaseHfont(ByVal hFont As LongPtr)
    If hFont = 0 Then RaiseNumber 5
    LetFontGo hFont
End Sub

' A new font that is like this one.
Public Sub Clone(ByRef ppfont As StdFont)
    Dim f As StdFont
    Set f = New StdFont
    f.Take Me
    f.Dpi = mDpi
    Set ppfont = f
End Sub

' (In VB6 it is a Sub, and nobody hears the answer.)
Public Function IsEqual(ByVal pfontOther As StdFont) As Boolean
    If pfontOther Is Nothing Then RaiseNumber 91
    If mName <> pfontOther.Name Or Size <> pfontOther.Size Or mWeight <> pfontOther.Weight Then Exit Function
    If mItalic <> pfontOther.Italic Or mUnderline <> pfontOther.Underline Then Exit Function
    IsEqual = (mStrike = pfontOther.Strikethrough And mCharset = pfontOther.Charset)
End Function

' How many units of a device context (cyLogical) are how many hundredths of a millimeter (cyHimetric): hFont becomes as large as that.
' 1, 1: as on the screen.
Public Sub SetRatio(ByVal cyLogical As Long, ByVal cyHimetric As Long)
    If cyLogical <= 0 Or cyHimetric <= 0 Then RaiseNumber &H80004005
    If cyLogical = 1 And cyHimetric = 1 Then Dpi = 0 Else Dpi = cyLogical * 2540# / cyHimetric
End Sub
