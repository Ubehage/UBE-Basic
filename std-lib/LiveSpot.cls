VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LiveSpot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a control stands on that the IDE's designer shows (Lives.bas): a form of its own. It tells the control that nothing runs
' (Ambient.UserMode). All of them stand on one more, which is shown to the program but not on the screen.
Option Explicit
Inherits Form

Private mOn As LongLong           ' the window of that one; 0: this is it
Private mBox As VBControlExtender
Private mUnits As String          ' Ambient.ScaleUnits
Private mSettled As Boolean
Private mWide As Long             ' its size in pixels
Private mHigh As Long
Private mAreaW As Long            ' that of the form
Private mAreaH As Long
Private mSent() As Byte           ' the picture that the IDE has
Private mHasSent As Boolean
Private mId As Long
Private mWatched As String        ' the properties whose values the IDE shows
Private mOld As Boolean           ' it may look different since the IDE got its picture
Private mSeen As Boolean          ' it is in view

Friend Sub StartHost()
    Dim cloak As Long
    Ready
    cloak = 1
    Win32.DwmSetWindowAttribute Handle, 13, VarPtr(cloak), 4                   ' DWMWA_CLOAK
    Win32.SetWindowPos Handle, 0, 0, 0, HostSize(), HostSize(), &H54           ' SWP_SHOWWINDOW, SWP_NOACTIVATE, SWP_NOZORDER
End Sub

' Values: what the form's file says of it. Fresh: it is a new one. A size of 0: the one it has itself.
Friend Sub Start(ByVal Host As LongLong, ByVal Id As Long, ByVal Values As PropertyBag)
    Dim c As Control, n As Variant, v As Variant, class As String
    mOn = Host
    mId = Id
    mWatched = Values.ReadProperty("watched", "")
    mSeen = Values.ReadProperty("seen", True)
    class = Values.ReadProperty("class", "")
    Ready
    TakeAround Values
    Set c = NewControl(class)
    If c Is Nothing Then Err.Raise 711, , "Invalid class string." & vbLf & "Looking for object with ProgID: " & class
    Set mBox = c
    mBox.Attach Me, Values.ReadProperty("name", "")
    If Values.ReadProperty("fresh", False) Then mBox.StartSize: mBox.OwnShown = True
    If Values.ReadProperty("index", -1) >= 0 Then mBox.ElementIndex = Values.ReadProperty("index", -1)
    mBox.PutSize 0, 0, ToTwips(Values.ReadProperty("w", 0)), ToTwips(Values.ReadProperty("h", 0))
    For Each n In Split(Values.ReadProperty("names", ""), "|")
        If Values.Raw("v:" & n, v) Then mBox.Keep n, v
    Next
    mBox.Built
    mSettled = True
    TellControls
    mWide = ToPixels(mBox.TwipsWidth): mHigh = ToPixels(mBox.TwipsHeight)
    FitArea
End Sub

' What the form around it is like.
Friend Sub TakeAround(ByVal Values As PropertyBag)
    Dim f As StdFont, v As Variant
    If Values.Raw("back", v) Then If v <> OwnBack Then BackColor = v
    If Values.Raw("fore", v) Then If v <> OwnFore Then ForeColor = v
    If Values.Raw("font", v) Then
        Set f = v
        If f.Name <> Font.Name Or f.Size <> Font.Size Or f.Weight <> Font.Weight Or f.Italic <> Font.Italic Or f.Underline <> Font.Underline Then Set Font = f
    End If
    mUnits = Values.ReadProperty("units", mUnits)
    mOld = True
End Sub

Friend Property Get Box() As VBControlExtender
    Set Box = mBox
End Property

Friend Property Get Id() As Long
    Id = mId
End Property

Friend Property Get Watched() As String
    Watched = mWatched
End Property

Friend Property Let Watched(ByVal NewNames As String)
    mWatched = NewNames
End Property

Friend Property Get IsOld() As Boolean
    IsOld = mOld And mSeen
End Property

Friend Property Let IsOld(ByVal NewOld As Boolean)
    mOld = NewOld
End Property

Friend Property Get IsSeen() As Boolean
    IsSeen = mSeen
End Property

Friend Property Let IsSeen(ByVal NewSeen As Boolean)
    mSeen = NewSeen
End Property

Friend Property Get Wide() As Long
    Wide = mWide
End Property

Friend Property Get High() As Long
    High = mHigh
End Property

Friend Sub Resized(ByVal Wide As Long, ByVal High As Long)
    mBox.PutSize 0, 0, ToTwips(Wide), ToTwips(High)
    mWide = Wide: mHigh = High
    FitArea
    mOld = True
End Sub

Friend Sub Renamed(ByVal Name As String, ByVal Index As Long)
    mBox.OwnName = Name
    If Index >= 0 Then mBox.ElementIndex = Index
    mBox.AmbientChanged "DisplayName"
    mOld = True
End Sub

' It has given itself another size than the IDE knows.
Friend Function SizedItself() As Boolean
    Dim w As Long, h As Long
    w = ToPixels(mBox.TwipsWidth): h = ToPixels(mBox.TwipsHeight)
    If w = mWide And h = mHigh Then Exit Function
    mWide = w: mHigh = h
    FitArea
    SizedItself = True
End Function

' The form is as large as a control that shows what is behind it; else it only grows, in steps, as another size takes Windows long.
Private Sub FitArea()
    Dim x As Long, y As Long
    If mBox.SeesThrough Then
        If mWide = mAreaW And mHigh = mAreaH Then Exit Sub
        mAreaW = mWide: mAreaH = mHigh
    ElseIf mWide <= mAreaW And mHigh <= mAreaH Then
        Exit Sub
    Else
        If mWide > mAreaW Then mAreaW = (mWide + 63) And Not 31
        If mHigh > mAreaH Then mAreaH = (mHigh + 63) And Not 31
    End If
    SpotPlace mAreaW, mAreaH, x, y
    Win32.SetWindowPos Handle, 0, x, y, mAreaW, mAreaH, &H54                   ' SWP_SHOWWINDOW, SWP_NOACTIVATE, SWP_NOZORDER
End Sub

' Its picture: the pixels, 32 bits each, the lowest row first. False: it is the one that the IDE has, or there is none.
Friend Function NewLook(b() As Byte) As Boolean
    Dim w As LongLong
    mOld = False
    w = mBox.Handle
    If mBox.SeesThrough Or w = 0 Then w = Handle: FitArea
    If Not WindowPixels(w, mWide, mHigh, b) Then Exit Function
    Win32.RedrawWindow Handle, 0, 0, 136                                       ' RDW_VALIDATE, RDW_ALLCHILDREN: what was to be painted is in the picture
    If mHasSent Then If UBound(mSent) = UBound(b) Then If IsSame(VarPtr(b(0)), VarPtr(mSent(0)), UBound(b) + 1) Then Exit Function
    mSent = b
    mHasSent = True
    NewLook = True
End Function

Private Function IsSame(ByVal A As LongLong, ByVal B As LongLong, ByVal N As LongLong) As Boolean
    Dim k As LongLong, last As LongLong
    last = N - N Mod 8
    For k = 0 To last - 8 Step 8
        If MemLongLong(A + k) <> MemLongLong(B + k) Then Exit Function
    Next
    For k = last To N - 1
        If MemByte(A + k) <> MemByte(B + k) Then Exit Function
    Next
    IsSame = True
End Function

' ---------------------------------------------------------------- what a form does its own way

Friend Function Styles() As Long
    Styles = IIf(mOn = 0, &H82000000, &H42000000)                              ' WS_POPUP or WS_CHILD, WS_CLIPCHILDREN
End Function

Friend Function ExStyles() As Long
    If mOn = 0 Then ExStyles = &H8000080                                       ' WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW
End Function

Friend Function ParentNow() As LongLong
    ParentNow = IIf(mOn = 0, MainWindow, mOn)
End Function

Friend Property Get HasOwnBar() As Boolean
End Property

Friend Sub PutBar(ByVal Bar As LongLong)
End Sub

Friend Sub CloseWindow(ByVal Window As LongLong)
    Win32.DestroyWindow Window
End Sub

Friend Property Get TellsAmbient() As Boolean
    TellsAmbient = mSettled
End Property

Friend Function Told(ByVal Id As Long, ByVal Otherwise As Variant) As Variant
    If Id = -709 Then Told = False: Exit Function
    If Id = -707 And mUnits <> "" Then Told = mUnits: Exit Function
    If IsObject(Otherwise) Then Set Told = Otherwise Else Told = Otherwise
End Function
