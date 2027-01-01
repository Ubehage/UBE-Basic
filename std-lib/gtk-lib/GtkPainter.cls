VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkPainter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What is drawn on a GtkForm or a GtkPictureBox. The library's own Canvas draws, as on the other forms, on a bitmap that stands for the window's area; GTK gets it as a
' texture, at most once for each turn of the loop. (For the Canvas this is the Visual that it belongs to, as Printer is one for a page.)
Option Explicit
Inherits Visual

Private mFor As LongLong          ' the GtkVisual
Private mDc As LongLong           ' the bitmap that stands for the window's area
Private mBmp As LongLong
Private mBits As LongLong
Private mOld As LongLong
Private mW As Long                ' its size, in pixels
Private mH As Long
Private mFloor As LongLong        ' GTK's widget that shows it, below all others there
Private mShownW As Long           ' the size of the texture that it has now, in pixels
Private mShownH As Long
Private mTimer As Long            ' it is to be shown anew
Private mStale As Boolean         ' the picture in memory of AutoRedraw has changed
Private mDue As Boolean           ' Paint is to come
Private mBusy As Boolean

Private Sub Class_Terminate()
    Halt
End Sub

Friend Sub Start(ByVal Box As GtkVisual)
    mFor = ObjPtr(Box)
    ResetShared vbButtonText, vbButtonFace
    Set Font = Box.OwnFont
    Set Surface.Units = Box.Units
    Surface.IsBare = True                         ' (each drawing says when it is over)
    Surface.Even = True
    Recolor
End Sub

' (Only a color that is another one: a new background means Paint.)
Friend Sub Recolor()
    Dim v As GtkVisual, c As Long
    Set v = GtkAt(mFor)
    If v.HasOwn(2) Then c = v.OwnFore Else c = ThemeColor(v.Widget, "theme_fg_color", vbButtonText)
    If c <> OwnFore Then ForeColor = c
    If v.HasOwn(3) Then c = v.OwnBack Else c = ThemeColor(v.Widget, "theme_bg_color", vbButtonFace)
    If c <> OwnBack Then BackColor = c
End Sub

' The theme is another one. What the program drew in memory stays, in the new colors where it has not chosen its own.
Friend Sub Restyle()
    Dim v As GtkVisual, fore As Long, back As Long
    Set v = GtkAt(mFor)
    fore = OwnFore: back = OwnBack
    Surface.Keeps = True
    Recolor
    Surface.Keeps = False
    If fore = OwnFore And back = OwnBack Then Exit Sub
    Surface.Retint BitsColor(back), BitsColor(OwnBack), BitsColor(fore), BitsColor(OwnFore)
    Spoil 0, False
End Sub

' It has a widget now.
Friend Sub Attach()
    Dim v As GtkVisual
    Set v = GtkAt(mFor)
    If mFloor <> 0 Or v.Area = 0 Then Exit Sub
    mFloor = gtk_picture_new()
    gtk_widget_set_can_target mFloor, 0
    gtk_box_prepend v.Area, mFloor
    FloorIs v.Area, mFloor
    PutFloor
    Recolor
    Listen mFloor, "map", mFor, sgMapped
    mStale = True
    If gtk_widget_get_mapped(mFloor) <> 0 Then Mapped
    Dirty
End Sub

' Its widget goes.
Friend Sub Halt()
    If mTimer <> 0 Then TimeEnds mTimer: mTimer = 0
    mFloor = 0
    If mDc = 0 Then Exit Sub
    Surface.Drop
    Win32.SelectObject mDc, mOld
    Win32.DeleteObject mBmp
    Win32.DeleteDC mDc
    mDc = 0
End Sub

' Its widget gets its place: the size of what it shows, whatever the area is at the moment.
Private Sub PutFloor()
    Dim s As Double
    If mFloor = 0 Then Exit Sub
    s = GtkScale()
    If mShownW > 0 Then PlaceAt mFloor, 0, 0, mShownW / s, mShownH / s, True Else PlaceAt mFloor, 0, 0, 1, 1, True
End Sub

' ---------------------------------------------------------------- the bitmap

Private Sub Fit()
    Dim w As Long, h As Long, dc As LongLong, bmp As LongLong, bits As LongLong, was As LongLong, ow As Long, oh As Long, grown As Boolean
    GtkAt(mFor).AreaPixels w, h
    If w < 1 Then w = 1
    If h < 1 Then h = 1
    If mDc <> 0 And w = mW And h = mH Then Exit Sub
    grown = w > mW Or h > mH
    dc = Win32.GetDC(0)
    If mDc = 0 Then mDc = Win32.CreateCompatibleDC(dc) Else was = mBmp
    ow = mW: oh = mH
    mBits = NewBits(dc, w, h, bmp)
    mW = w: mH = h
    If was <> 0 Then Win32.SelectObject mDc, bmp Else mOld = Win32.SelectObject(mDc, bmp)
    mBmp = bmp
    Surface.Backdrop mDc
    If was <> 0 Then
        If Not AutoRedraw Then
            bmp = Win32.CreateCompatibleDC(dc)
            bits = Win32.SelectObject(bmp, was)
            Win32.BitBlt mDc, 0, 0, ow, oh, bmp, 0, 0, &HCC0020
            Win32.SelectObject bmp, bits
            Win32.DeleteDC bmp
        End If
        Win32.DeleteObject was
    End If
    Win32.ReleaseDC 0, dc
    If grown Then mDue = True
End Sub

' The area has another size.
Friend Sub Sized()
    Dim w As Long, h As Long
    GtkAt(mFor).AreaPixels w, h
    Surface.Resized w, h
    If mDc = 0 Then Exit Sub
    Fit
    Dirty
End Sub

Friend Sub ImageSize(ByRef Wide As Long, ByRef High As Long)
    GtkAt(mFor).AreaPixels Wide, High
    If Wide < 1 Then Wide = 1
    If High < 1 Then High = 1
End Sub

Friend Function OpenContext() As LongLong
    Fit
    OpenContext = mDc
End Function

Friend Sub CloseContext(ByVal Dc As LongLong)
    Dirty
End Sub

' (So the Canvas asks Beneath for the background, and tells Spoil when it is to be cleared.)
Friend Property Get SeesThrough() As Boolean
    SeesThrough = True
End Property

Friend Sub Beneath(ByVal Dc As LongLong, ByVal Memory As LongLong)
    Surface.ClearArea Dc, mW, mH
    If Memory <> 0 Then Win32.BitBlt Dc, 0, 0, mW, mH, Memory, 0, 0, &HCC0020
End Sub

' Something is drawn in memory, or (Back) the area is cleared.
Friend Sub Spoil(ByVal R As LongLong, ByVal Back As Boolean, Optional ByVal Kids As Boolean)
    If Back Then
        If mDc = 0 Then Fit Else Surface.Backdrop mDc
    Else
        mStale = True
    End If
    Dirty
End Sub

' Another background: Paint draws on it.
Friend Sub GroundChanged()
    LooksChanged
End Sub

Friend Sub LooksChanged()
    Spoil 0, True
    mDue = True
End Sub

Friend Sub InkChanged()
End Sub

Friend Sub PictureSet()
    GtkAt(mFor).PictureIs
End Sub

' ---------------------------------------------------------------- showing it

Friend Sub Dirty()
    If mFloor = 0 Then Exit Sub
    If mTimer = 0 Then mTimer = TimeStart(mFor, 0, sgDraw)
End Sub

' It is on the screen: what was drawn before is not, but for what is in memory.
Friend Sub Mapped()
    If mDc <> 0 Then Surface.Backdrop mDc
    mDue = True
    Dirty
End Sub

' The background and Paint, at once.
Friend Sub PaintNow()
    If mFloor = 0 Then Exit Sub
    If mDc = 0 Then Fit Else Surface.Backdrop mDc
    PaintIt
    Dirty
End Sub

Private Sub PaintIt()
    Dim v As GtkVisual
    mDue = False
    Set v = GtkAt(mFor)
    If AutoRedraw Or mBusy Or Not v.WantsPaint Then Exit Sub
    ' (this thread waits and has a lock: the area is shown without it until DOOR_PAINT)
    If ProjectCarried Then If PaintWaits() Then mDue = True: Exit Sub
    Fit
    mDue = False
    mBusy = True
    Surface.Backdrop mDc                                          ' (after the area grew it is not empty: letters drawn twice get thicker)
    Surface.Painting mDc
    v.RaisePaint
    If mDc <> 0 Then Surface.Painting 0
    mBusy = False
End Sub

Friend Sub PaintLate()
    If mDue Then Dirty
End Sub

' (The timer's time has come.)
Friend Sub Flush()
    Dim t As LongLong
    mTimer = 0
    If mFloor = 0 Then Exit Sub
    If mDue Then PaintIt
    If mFloor = 0 Then Exit Sub
    Fit
    If AutoRedraw And mStale Then Surface.Backdrop mDc
    mStale = False
    ' (the theme's background is GTK's to draw)
    If GtkAt(mFor).HasOwn(3) Then t = SolidTexture(mBits, mW, mH) Else t = SolidTexture(mBits, mW, mH, BitsColor(OwnBack))
    gtk_picture_set_paintable mFloor, t
    g_object_unref t
    If mShownW = mW And mShownH = mH Then Exit Sub
    mShownW = mW: mShownH = mH
    PutFloor
End Sub
