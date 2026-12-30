VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UserDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's UserDocument (vb6-lang/23-components.md "UserDocument"; compiler/DESIGN.md "User documents"). The class of a .dob extends it. It is a
' UserControl that stands in a window of its own kind (DocumentFrame.frm), which shows a part of it, the viewport, when it is larger.
Option Explicit
Inherits UserControl
Hides AccessKeyPress AmbientChanged HitTest Extender Ambient ContainedControls ParentControls PropertyPages EventsFrozen Size
Hides BorderStyle AccessKeys BackStyle MaskColor MaskPicture ClipBehavior HitBehavior CanPropertyChange GetDataMember DataMembers DataMemberChanged
Shows Show PrintForm

Public Event Scroll()

Private mBars As Long             ' ScrollBars: 1 across, 2 down
Private mLive As Boolean          ' ContinuousScroll
Private mStepX As Single          ' HScrollSmallChange and VScrollSmallChange, in its units
Private mStepY As Single
Private mMinX As Long             ' MinWidth and MinHeight, in twips
Private mMinY As Long
Private mSaidX As Single          ' the same in the .dob, in its units; below 0 it says nothing
Private mSaidY As Single
Private mFirstW As Long           ' its size in the .dob, in pixels
Private mFirstH As Long
Private mAtX As Long              ' the viewport: its place and size, in pixels
Private mAtY As Long
Private mWide As Long
Private mHigh As Long
Private mLaying As Boolean
Private mHere As Boolean          ' it has its place in the window
Private mFile As String           ' where its properties are kept
Private mChanged As Boolean       ' and they are others now

Private Sub Class_Initialize()
    mBars = 3: mLive = True: mStepX = 225: mStepY = 225: mSaidX = -1: mSaidY = -1
End Sub

' ---------------------------------------------------------------- what the compiler writes for each document (FormFile.WriteDocument)

' The program's document Name (in small letters), Nothing when there is none; Fresh: another one than the one that has its name.
Friend Function [@doc](ByVal Name As String, ByVal Fresh As Boolean) As UserDocument
End Function

' Its name means a new one from now on, if it meant this one.
Friend Sub [@drop]()
End Sub

' ---------------------------------------------------------------- its life

' It was made: it comes into a window, the one that goes to it or a new one that is not shown yet.
Friend Sub BeginLife()
    Dim f As DocumentFrame, isNew As Boolean, n As Long, what As String, from As String
    mFile = GoingFor: GoingFor = ""
    If mFile = "" Then mFile = FileOfDocument(TypeName(Me))
    Set f = FormObject(GoingFrom): GoingFrom = 0
    If f Is Nothing Then Set f = New DocumentFrame: isNew = True
    f.Ready
    On Error GoTo failed
    f.TakeDocument Me
    Exit Sub
failed:
    n = Err.Number: what = Err.Description: from = Err.Source
    If isNew Then f.UnloadNow vbFormCode
    Err.Raise n, from, what
End Sub

' Its window is made.
Friend Sub Enlist()
    Dim r(0 To 3) As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    mFirstW = r(2): mFirstH = r(3)
    If mSaidX < 0 Then mMinX = ToTwips(mFirstW) Else mMinX = Units.TwipsWide(mSaidX)
    If mSaidY < 0 Then mMinY = ToTwips(mFirstH) Else mMinY = Units.TwipsHigh(mSaidY)
End Sub

Private Function FrameOf() As DocumentFrame
    Set FrameOf = FormObject(Host().FormAddress)
End Function

Friend Property Get WindowOf() As DocumentFrame
    Set WindowOf = FrameOf()
End Property

Friend Property Get FirstWide() As Long
    FirstWide = mFirstW
End Property

Friend Property Get FirstHigh() As Long
    FirstHigh = mFirstH
End Property

Friend Property Get FileName() As String
    FileName = mFile
End Property

Friend Sub Unchanged()
    mChanged = False
End Sub

' WriteProperties and the file, when a property has changed. Asks: the user may be asked. False: it could not be saved, and the user wants it to stay open.
Friend Function SaveNow(ByVal Asks As Boolean, ByVal Closes As Boolean) As Boolean
    Dim b As PropertyBag, why As String
    SaveNow = True
    If Not mChanged Then Exit Function
    Set b = New PropertyBag
    RaiseWrite b
    why = WriteDocumentFile(mFile, TypeName(Me), b)
    If why = "" Then mChanged = False: Exit Function
    If Not Asks Then Exit Function
    If Closes Then
        SaveNow = (MsgBox(why & vbCrLf & vbCrLf & "Close the document without saving it?", vbYesNo Or vbExclamation, App.Title) = vbYes)
        If SaveNow Then mChanged = False
    Else
        MsgBox why, vbExclamation, App.Title
    End If
End Function

' The Unload statement: only its window can be closed.
Friend Sub UnloadNow(ByVal Mode As Integer)
    FormError 361
End Sub

' ---------------------------------------------------------------- its menus are in the title of its window

Friend Sub PutBar(ByVal Bar As LongLong)
    If FrameOf().IsNow(Me) Then FrameOf().PutBar Bar
End Sub

Friend Sub ShowMenus()
    If Menus Is Nothing Then FrameOf().PutBar 0 Else Menus.ShowBar
End Sub

' ---------------------------------------------------------------- the viewport

' It is as large as the viewport, but not smaller than MinWidth and MinHeight; what does not fit is scrolled to. The window has another size,
' or one of these is another one. First: Resize has not been yet.
Friend Sub LayOut(Optional ByVal First As Boolean)
    Dim v As DocumentView, w As Long, h As Long, cw As Long, ch As Long, mx As Long, my As Long, dx As Long, dy As Long, pass As Long
    Dim across As Boolean, down As Boolean, r(0 To 3) As Long, had(0 To 3) As Long, x As Long, y As Long
    If mLaying Or Handle = 0 Or Not (mHere Or First) Then Exit Sub
    mLaying = True: mHere = True
    Set v = FrameOf().View
    Win32.GetWindowRect v.Handle, VarPtr(r(0))
    w = r(2) - r(0): h = r(3) - r(1)
    mx = ToPixels(mMinX): my = ToPixels(mMinY)
    cw = w: ch = h
    For pass = 1 To 2
        down = (mBars And 2) <> 0 And my > ch
        cw = w - IIf(down, Win32.GetSystemMetrics(2), 0)          ' SM_CXVSCROLL
        across = (mBars And 1) <> 0 And mx > cw
        ch = h - IIf(across, Win32.GetSystemMetrics(3), 0)        ' SM_CYHSCROLL
    Next
    If cw < 0 Then cw = 0
    If ch < 0 Then ch = 0
    dx = IIf(mx > cw, mx, cw): dy = IIf(my > ch, my, ch)
    Win32.GetClientRect Handle, VarPtr(had(0))
    x = mAtX: y = mAtY: w = mWide: h = mHigh
    mWide = cw: mHigh = ch
    If mAtX > dx - cw Then mAtX = dx - cw
    If mAtY > dy - ch Then mAtY = dy - ch
    v.PutBar 0, across, dx, cw, mAtX
    v.PutBar 1, down, dy, ch, mAtY
    Host().Dock ToTwips(-mAtX), ToTwips(-mAtY), ToTwips(dx), ToTwips(dy)
    mLaying = False
    If First Or Handle = 0 Then Exit Sub
    ' (it stays as large, but another part of it is seen)
    If had(2) = dx And had(3) = dy And (w <> cw Or h <> ch) Then SizeFirst
    If Handle <> 0 And (x <> mAtX Or y <> mAtY) Then RaiseEvent Scroll
End Sub

' A viewport of W x H pixels takes so much room with its scroll bars.
Friend Sub AddBars(ByRef W As Long, ByRef H As Long)
    Dim down As Boolean
    down = (mBars And 2) <> 0 And ToPixels(mMinY) > H
    If (mBars And 1) <> 0 And ToPixels(mMinX) > W Then H = H + Win32.GetSystemMetrics(3)
    If down Then W = W + Win32.GetSystemMetrics(2)
End Sub

' The viewport begins at X, Y, in pixels, or as near to that as it can.
Private Sub ScrollTo(ByVal X As Long, ByVal Y As Long)
    Dim r(0 To 3) As Long, v As DocumentView
    If Handle = 0 Or Not mHere Then Exit Sub
    Win32.GetClientRect Handle, VarPtr(r(0))
    If X > r(2) - mWide Then X = r(2) - mWide
    If Y > r(3) - mHigh Then Y = r(3) - mHigh
    If X < 0 Then X = 0
    If Y < 0 Then Y = 0
    If X = mAtX And Y = mAtY Then Exit Sub
    mAtX = X: mAtY = Y
    Set v = FrameOf().View
    v.MoveBar 0, X
    v.MoveBar 1, Y
    Host().Dock ToTwips(-X), ToTwips(-Y), ToTwips(r(2)), ToTwips(r(3))
    Win32.UpdateWindow Handle
    RaiseEvent Scroll
End Sub

' The user moved a scroll bar (WM_HSCROLL, WM_VSCROLL); Track is where the thumb is.
Friend Sub BarMoved(ByVal Down As Boolean, ByVal Code As Long, ByVal Track As Long)
    Dim at As Long, small As Long, large As Long
    If Down Then
        at = mAtY: small = ToPixels(Units.TwipsHigh(mStepY)): large = mHigh
    Else
        at = mAtX: small = ToPixels(Units.TwipsWide(mStepX)): large = mWide
    End If
    Select Case Code
    Case 0: at = at - small                                       ' SB_LINEUP and so on
    Case 1: at = at + small
    Case 2: at = at - large
    Case 3: at = at + large
    Case 4: at = Track
    Case 5: If mLive Then at = Track
    Case 6: at = 0
    Case 7: at = 1000000
    End Select
    If Down Then ScrollTo mAtX, at Else ScrollTo at, mAtY
End Sub

' The wheel, that nothing on it wanted: three small steps for each notch. False: there is nothing to scroll.
Friend Function Wheeled(ByVal Across As Boolean, ByVal Turn As Single) As Boolean
    If Across Then
        If (mBars And 1) = 0 Then Exit Function
        ScrollTo mAtX + Turn * 3 * ToPixels(Units.TwipsWide(mStepX)), mAtY
    Else
        If (mBars And 2) = 0 Then Exit Function
        ScrollTo mAtX, mAtY - Turn * 3 * ToPixels(Units.TwipsHigh(mStepY))
    End If
    Wheeled = True
End Function

' ---------------------------------------------------------------- the members

' Shows it in its window. Modal: the statement after Show runs when that is closed or hidden.
Public Sub Show(Optional Modal As Variant, Optional OwnerForm As Variant)
    Ready
    FrameOf().ShowDocument Me, Modal, OwnerForm
End Sub

' Its properties are saved when the user leaves it.
Public Sub PropertyChanged(Optional ByVal PropertyName As Variant)
    mChanged = True
End Sub

Public Property Get ScrollBars() As Integer
    Ready
    ScrollBars = mBars
End Property

Public Property Let ScrollBars(ByVal NewBars As Integer)
    Ready
    If NewBars < 0 Or NewBars > 3 Then RaiseNumber 380
    mBars = NewBars
    LayOut
End Property

Public Property Get ContinuousScroll() As Boolean
    Ready
    ContinuousScroll = mLive
End Property

Public Property Let ContinuousScroll(ByVal NewValue As Boolean)
    Ready
    mLive = NewValue
End Property

Public Property Get HScrollSmallChange() As Single
    Ready
    HScrollSmallChange = mStepX
End Property

Public Property Let HScrollSmallChange(ByVal NewChange As Single)
    Ready
    If NewChange < 0 Then RaiseNumber 380
    mStepX = NewChange
End Property

Public Property Get VScrollSmallChange() As Single
    Ready
    VScrollSmallChange = mStepY
End Property

Public Property Let VScrollSmallChange(ByVal NewChange As Single)
    Ready
    If NewChange < 0 Then RaiseNumber 380
    mStepY = NewChange
End Property

Public Property Get MinWidth() As Single
    Ready
    MinWidth = Units.LengthX(mMinX)
End Property

Public Property Let MinWidth(ByVal NewWidth As Single)
    Ready
    If NewWidth < 0 Then RaiseNumber 380
    If Handle = 0 Then mSaidX = NewWidth: Exit Property           ' (the .dob: its units may come later)
    mMinX = Units.TwipsWide(NewWidth)
    LayOut
End Property

Public Property Get MinHeight() As Single
    Ready
    MinHeight = Units.LengthY(mMinY)
End Property

Public Property Let MinHeight(ByVal NewHeight As Single)
    Ready
    If NewHeight < 0 Then RaiseNumber 380
    If Handle = 0 Then mSaidY = NewHeight: Exit Property
    mMinY = Units.TwipsHigh(NewHeight)
    LayOut
End Property

' The part of it that is seen, in its units.
Public Property Get ViewportLeft() As Single
    Ready
    ViewportLeft = Units.PlaceX(ToTwips(mAtX))
End Property

Public Property Let ViewportLeft(ByVal NewLeft As Single)
    Ready
    ScrollTo ToPixels(Units.TwipsX(NewLeft)), mAtY
End Property

Public Property Get ViewportTop() As Single
    Ready
    ViewportTop = Units.PlaceY(ToTwips(mAtY))
End Property

Public Property Let ViewportTop(ByVal NewTop As Single)
    Ready
    ScrollTo mAtX, ToPixels(Units.TwipsY(NewTop))
End Property

Public Property Get ViewportWidth() As Single
    Ready
    ViewportWidth = Units.LengthX(ToTwips(mWide))
End Property

Public Property Get ViewportHeight() As Single
    Ready
    ViewportHeight = Units.LengthY(ToTwips(mHigh))
End Property

Public Sub SetViewport(ByVal Left As Single, ByVal Top As Single)
    Ready
    ScrollTo ToPixels(Units.TwipsX(Left)), ToPixels(Units.TwipsY(Top))
End Sub

' Its size, in twips. Another one: its window gets the size that shows so much of it. (In the .dob ClientWidth and ClientHeight say it.)
Public Property Let Width(ByVal NewWidth As Single)
    Ready
    If NewWidth < 0 Then RaiseNumber 380
    If mHere Then FrameOf().FitTo ToPixels(NewWidth), mHigh
End Property

Public Property Let Height(ByVal NewHeight As Single)
    Ready
    If NewHeight < 0 Then RaiseNumber 380
    If mHere Then FrameOf().FitTo mWide, ToPixels(NewHeight)
End Property
