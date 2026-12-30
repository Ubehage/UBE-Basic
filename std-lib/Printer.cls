VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Printer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "FontCount"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "-"
' A printer (vb6-lang/24-app-and-globals.md "Printer and Printers"). The object Printer is the user's default printer until the program sets
' another one, from Printers. What is drawn goes onto the page as on a form; a document begins with the first drawing.
Option Explicit
Inherits Visual
Hides LinkTopic LinkItem LinkMode LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend
Hides Click DblClick GotFocus LostFocus KeyDown KeyPress KeyUp CompositionBegin CompositionChange CompositionEnd MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate ContextMenu Help WindowMessage
Hides DragOver DragDrop OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag OLEDropMode OLEDrag
Hides Name Tag BackColor Enabled MousePointer MouseIcon HelpContextID Appearance AutoRedraw HasDC Picture Image Point Cls

Private mName As String           ' "": the default printer
Private mDriver As String
Private mPort As String
Private mTrack As Boolean         ' TrackDefault
Private mLooked As LongLong       ' when it last asked for the default printer
Private mDc As LongLong           ' 0 until it is used
Private mSet() As Byte            ' the settings (DEVMODEW)
Private mPage As Long
Private mInDoc As Boolean         ' a document is open, and a page of it
Private mInPage As Boolean
Private mWide As Long             ' the paper, in twips
Private mTall As Long
Private mNext As LongLong         ' the next one with an open document (PrintData)

Private Sub Class_Initialize()
    ResetShared 0, &HFFFFFF
    OwnFont.Name = "Arial"
    mPage = 1
    mTrack = True
End Sub

' What is not finished is printed.
Private Sub Class_Terminate()
    On Error Resume Next
    EndDoc
    Disconnect
End Sub

' ---------------------------------------------------------------- for std-lib

Friend Sub PutName(ByVal NewName As String)
    mName = NewName
    mTrack = False
End Sub

Friend Property Get NextOpen() As LongLong
    NextOpen = mNext
End Property

Friend Property Let NextOpen(ByVal Address As LongLong)
    mNext = Address
End Property

' A picture at the upper left corner.
Friend Sub Stamp(ByVal Pic As StdPicture)
    Ready
    Surface.Stamp Pic
End Sub

' ---------------------------------------------------------------- the device

' Before every use of a member that needs the printer: it is there. The default printer may be another one by now.
Friend Sub Ready()
    If mDc <> 0 Then
        If Not Moved() Then Exit Sub
        Disconnect
    End If
    Connect
End Sub

' The user chose another default printer, and TrackDefault is on. (Asked every second, not in a document.)
Private Function Moved() As Boolean
    Dim t As LongLong
    If Not mTrack Or mInDoc Then Exit Function
    t = SysMilliseconds()
    If t - mLooked < 1000 Then Exit Function
    mLooked = t
    Moved = (PrinterDefault() <> mName)
End Function

' Its name; "" when there is no printer.
Private Function NameNow() As String
    If mDc <> 0 Then If Moved() Then Disconnect
    If mDc = 0 And (mTrack Or mName = "") Then mName = PrinterDefault(): mLooked = SysMilliseconds()
    NameNow = mName
End Function

Private Sub Connect()
    If NameNow() = "" Then FormError 482
    If Not PrinterSettings(mName, mSet, False) Then FormError 482
    PrinterWhere mName, mDriver, mPort
    mDc = PageOpen(mName, mSet)
    If mDc = 0 Then FormError 482
    Measure
End Sub

Private Sub Disconnect()
    If mDc = 0 Then Exit Sub
    Surface.Drop
    PageClose mDc
    mDc = 0
End Sub

' The page as it is now.
Private Sub Measure()
    Dim x As Long, y As Long, h As Long
    x = PageFact(mDc, 88): y = PageFact(mDc, 90): h = PageFact(mDc, 10)
    mWide = PageFact(mDc, 110) * 1440# / x
    mTall = PageFact(mDc, 111) * 1440# / y
    Surface.SetPaper x, y, h
    Units.SetArea CLng(PageFact(mDc, 8) * 1440# / x), CLng(h * 1440# / y)
    OwnFont.Dpi = y
End Sub

Friend Function OpenContext() As LongLong
    OpenContext = mDc
End Function

Friend Sub CloseContext(ByVal Dc As LongLong)
End Sub

' It has fonts that the screen does not have, and takes the nearest for others.
Friend Function FaceFor(ByVal Given As String) As String
    FaceFor = FaceOn(mDc, Given)
    If FaceFor = "" Then FaceFor = OwnFont.Name
End Function

' (A font counts in the dots of what it is for, so the printer has its own.)
Friend Function FontFor(ByVal Given As StdFont) As StdFont
    Dim f As StdFont
    Set f = New StdFont
    f.Take Given
    f.Dpi = PageFact(mDc, 90)
    Set FontFor = f
End Function

' ---------------------------------------------------------------- the document

' Something is drawn: there is a page.
Friend Sub Inked()
    Dim t As String
    If mInPage Then Exit Sub
    If Not mInDoc Then
        t = AppTitle()
        If t = "" Then t = AppExeName()
        If Not DocStart(mDc, t) Then FormError 482
        mInDoc = True
        PrintsOpen Me
    End If
    If Not SheetStart(mDc) Then FormError 482
    mInPage = True
End Sub

' A line of text does not fit on the page any more.
Friend Sub NextSheet()
    SheetEnd mDc
    mInPage = False
    mPage = mPage + 1
    Inked
End Sub

Public Property Get Page() As Long
    Page = mPage
End Property

Public Sub NewPage()
    Ready
    Inked
    mInPage = False
    If Not SheetEnd(mDc) Then FormError 482
    mPage = mPage + 1
    Surface.Home
End Sub

Public Sub EndDoc()
    Dim ok As Boolean
    If Not mInDoc Then Exit Sub
    ok = True
    If mInPage Then ok = SheetEnd(mDc)
    If Not DocEnd(mDc) Then ok = False
    Closed
    If Not ok Then FormError 482
End Sub

Public Sub KillDoc()
    If Not mInDoc Then Exit Sub
    DocKill mDc
    Surface.Drop                                  ' Windows begins no other document on this context
    PageClose mDc
    mDc = PageOpen(mName, mSet)
    Closed
End Sub

Private Sub Closed()
    mInDoc = False: mInPage = False
    mPage = 1
    Surface.Home
    PrintsClosed Me
End Sub

' ---------------------------------------------------------------- the members

Public Property Get DeviceName() As String
    If NameNow() = "" Then FormError 484
    DeviceName = mName
End Property

Public Property Get DriverName() As String
    If NameNow() = "" Then FormError 484
    If mDc = 0 Then PrinterWhere mName, mDriver, mPort
    DriverName = mDriver
End Property

Public Property Get Port() As String
    If NameNow() = "" Then FormError 484
    If mDc = 0 Then PrinterWhere mName, mDriver, mPort
    Port = mPort
End Property

Public Property Get TrackDefault() As Boolean
    TrackDefault = mTrack
End Property

Public Property Let TrackDefault(ByVal NewTrack As Boolean)
    mTrack = NewTrack
    mLooked = 0
End Property

Public Property Get TwipsPerPixelX() As Single
    Ready
    TwipsPerPixelX = 1440 / PageFact(mDc, 88)
End Property

Public Property Get TwipsPerPixelY() As Single
    Ready
    TwipsPerPixelY = 1440 / PageFact(mDc, 90)
End Property

Public Property Get FontCount() As Long
    Dim n() As String
    Ready
    FontCount = FontsOf(mDc, n)
End Property

' The names of its fonts, from 0; "" for one that there is not.
Public Property Get Fonts(ByVal Index As Long) As String
    Dim n() As String
    Ready
    If Index < 0 Or Index >= FontsOf(mDc, n) Then Exit Property
    Fonts = n(Index)
End Property

Private Function Setting(ByVal At As Long) As Integer
    Ready
    Setting = MemInteger(VarPtr(mSet(0)) + At)
End Function

' Another value for the field At of the settings, whose bit in dmFields is Bit.
Private Sub Change(ByVal What As String, ByVal At As Long, ByVal Bit As Long, ByVal Value As Long)
    Dim s() As Byte
    s = mSet
    MemInteger(VarPtr(s(0)) + At) = Value
    MemLong(VarPtr(s(0)) + 72) = MemLong(VarPtr(s(0)) + 72) Or Bit
    Renew s
End Sub

Private Sub Renew(Settings() As Byte)
    If Not PrinterSettings(mName, Settings, True) Then FormError 482
    mSet = Settings
    Surface.Changed
    PageReset mDc, mSet
    Measure
End Sub

' A setting is to change: not while a page is being drawn, and only to what there is.
Private Sub Check(ByVal What As String, ByVal Allowed As Boolean)
    If mInPage Then FormError 396, What
    If Not Allowed Then RaiseNumber 380
End Sub

Public Property Get Orientation() As Integer
    Orientation = Setting(76)
End Property

Public Property Let Orientation(ByVal NewSide As Integer)
    Ready
    Check "Orientation", NewSide = 1 Or NewSide = 2
    Change "Orientation", 76, 1, NewSide
End Property

Public Property Get PaperSize() As Integer
    PaperSize = Setting(78)
End Property

Public Property Let PaperSize(ByVal NewSize As Integer)
    Ready
    Check "PaperSize", PrinterHas(mName, mPort, 2, NewSize And 65535)
    Change "PaperSize", 78, 2, NewSize
End Property

Public Property Get PaperBin() As Integer
    PaperBin = Setting(88)
End Property

Public Property Let PaperBin(ByVal NewBin As Integer)
    Ready
    Check "PaperBin", PrinterHas(mName, mPort, 6, NewBin And 65535)
    Change "PaperBin", 88, 512, NewBin
End Property

Public Property Get Copies() As Long
    Copies = Setting(86)
End Property

Public Property Let Copies(ByVal NewCount As Long)
    Dim most As Long
    Ready
    most = PrinterCan(mName, mPort, 18)
    If most < 1 Then most = 1
    Check "Copies", NewCount >= 1 And NewCount <= most
    Change "Copies", 86, 256, NewCount
End Property

Public Property Get Duplex() As Integer
    Duplex = Setting(94)
End Property

Public Property Let Duplex(ByVal NewSides As Integer)
    Ready
    Check "Duplex", NewSides = 1 Or ((NewSides = 2 Or NewSides = 3) And PrinterCan(mName, mPort, 7) = 1)
    Change "Duplex", 94, 4096, NewSides
End Property

Public Property Get ColorMode() As Integer
    ColorMode = Setting(92)
End Property

Public Property Let ColorMode(ByVal NewMode As Integer)
    Ready
    Check "ColorMode", NewMode = 1 Or NewMode = 2
    Change "ColorMode", 92, 2048, NewMode
End Property

Public Property Get PrintQuality() As Integer
    PrintQuality = Setting(90)
End Property

Public Property Let PrintQuality(ByVal NewQuality As Integer)
    Ready
    Check "PrintQuality", NewQuality > 0 Or (NewQuality >= -4 And NewQuality < 0)
    Change "PrintQuality", 90, 1024, NewQuality
End Property

Public Property Get Zoom() As Long
    Zoom = Setting(84)
End Property

Public Property Let Zoom(ByVal NewZoom As Long)
    Ready
    Check "Zoom", NewZoom > 0 And NewZoom < 32768
    Change "Zoom", 84, 16, NewZoom
End Property

' The size of the paper. A printer that takes any size gets one of its own; another one keeps what it has.
Public Property Get Width() As Long
    Ready
    Width = mWide
End Property

Public Property Let Width(ByVal NewWidth As Long)
    Ready
    PutPaper "Width", NewWidth, mTall
End Property

Public Property Get Height() As Long
    Ready
    Height = mTall
End Property

Public Property Let Height(ByVal NewHeight As Long)
    Ready
    PutPaper "Height", mWide, NewHeight
End Property

Private Sub PutPaper(ByVal What As String, ByVal Wide As Long, ByVal Tall As Long)
    Dim s() As Byte, p As LongLong, a As Double, b As Double
    a = Wide * 254# / 1440: b = Tall * 254# / 1440                           ' tenths of a millimeter
    Check What, a >= 1 And b >= 1 And a <= 32767 And b <= 32767
    If Setting(76) = 2 Then Swap a, b
    s = mSet
    p = VarPtr(s(0))
    MemInteger(p + 78) = 256                                                 ' DMPAPER_USER
    MemInteger(p + 80) = b: MemInteger(p + 82) = a
    MemLong(p + 72) = MemLong(p + 72) Or 14
    If Not PrinterSettings(mName, s, True) Then FormError 482
    p = VarPtr(s(0))
    If Abs(MemInteger(p + 80) - b) > 1 Or Abs(MemInteger(p + 82) - a) > 1 Then Exit Sub
    Renew s
End Sub

Private Sub Swap(ByRef A As Double, ByRef B As Double)
    Dim t As Double
    t = A: A = B: B = t
End Sub
