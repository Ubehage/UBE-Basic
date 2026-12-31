VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkSpot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A control of GTK that the IDE's designer shows (Lives.bas): what LiveSpot is for the others, with the same questions. Its own form is never loaded; the
' control stands on the GtkStage that all share. A GtkForm is shown as well: its area, which looks like a GtkPictureBox without a border.
Option Explicit
Inherits LiveSpot

Private mBox As GtkControl
Private mWide As Long             ' its size in pixels
Private mHigh As Long
Private mNumber As Long
Private mUnder As Long            ' the color of the form around it; -1: that of the theme
Private mSent() As Byte           ' the picture that the IDE has
Private mHasSent As Boolean
Private mTries As Long
Private mItems() As Byte          ' List and ItemData as the control reads them: the length in 8 bytes, then what the .frx has
Private mData() As Byte

Friend Property Get Held() As GtkControl
    Set Held = mBox
End Property

Friend Sub Start(ByVal Host As LongLong, ByVal Id As Long, ByVal Values As PropertyBag)
    Dim n As Variant, v As Variant, class As String, isForm As Boolean
    mNumber = Id
    Watched = Values.ReadProperty("watched", "")
    IsSeen = Values.ReadProperty("seen", True)
    class = LCase$(Values.ReadProperty("class", ""))
    isForm = (class = "vb.gtkform")
    If isForm Then class = "vb.gtkpicturebox"
    TakeAround Values
    StageNow.Changed                                                             ' (error 53 when GTK is not there)
    Set mBox = NewGtkControl(class)
    If mBox Is Nothing Then Err.Raise 711, , "Invalid class string." & vbLf & "Looking for object with ProgID: " & class
    If class = "vb.gtktimer" Or class = "vb.gtkmenu" Or class = "vb.gtkline" Then Set mBox = Nothing: Err.Raise 5, , "The designer itself draws a control of this kind"
    mBox.ByCode = True
    mBox.Attach StageNow, Values.ReadProperty("name", "")
    If Values.ReadProperty("fresh", False) Then mBox.StartSize
    mBox.OwnShown = True
    If Values.ReadProperty("index", -1) >= 0 Then mBox.ElementIndex = Values.ReadProperty("index", -1)
    If Values.ReadProperty("w", 0) > 0 Then mBox.PutSize 0, 0, ToTwips(Values.ReadProperty("w", 0)), ToTwips(Values.ReadProperty("h", 0))
    For Each n In Split(Values.ReadProperty("names", ""), "|")
        If Values.Raw("v:" & n, v) Then PutValue LCase$(n), v, isForm
    Next
    If isForm Then CallByName mBox, "BorderStyle", VbLet, 0
    mBox.Built
    mWide = ToPixels(mBox.TwipsWidth): mHigh = ToPixels(mBox.TwipsHeight)
    IsOld = True
End Sub

' A property as the form's file has it. What only counts in the program, or is given in another way, is left out.
Private Sub PutValue(ByVal Name As String, ByRef Value As Variant, ByVal OfForm As Boolean)
    Dim button As GtkButtonBase, list As GtkListBase, combo As GtkComboBox, lines As GtkListBox, files As GtkFileListBox, text As GtkTextBox, box As GtkPictureBox
    Select Case Name
    Case "name", "index", "left", "top", "width", "height", "visible", "tabindex", "align", "default", "cancel", "datasource", "datafield", "datamember", "dataformat"
        Exit Sub
    Case "borderstyle", "enabled"
        If OfForm Then Exit Sub
    Case "list", "itemdata"
        If VarType(Value) <> vbArray + vbByte Then Exit Sub
        If Not TypeOf mBox Is GtkListBase Then Exit Sub
        Set list = mBox
        If Name = "list" Then mItems = WithLength(Value): list.FirstItems VarPtr(mItems(0)) Else mData = WithLength(Value): list.FirstData VarPtr(mData(0))
        Exit Sub
    ' what only the design can set
    Case "style"
        If TypeOf mBox Is GtkButtonBase Then Set button = mBox: button.Style = Value: Exit Sub
        If TypeOf mBox Is GtkComboBox Then Set combo = mBox: combo.Style = Value: Exit Sub
        If TypeOf mBox Is GtkListBox Then Set lines = mBox: lines.Style = Value: Exit Sub
    Case "integralheight"
        If TypeOf mBox Is GtkComboBox Then Set combo = mBox: combo.IntegralHeight = Value: Exit Sub
        If TypeOf mBox Is GtkListBox Then Set lines = mBox: lines.IntegralHeight = Value: Exit Sub
    Case "sorted"
        If TypeOf mBox Is GtkListBase Then Set list = mBox: list.Sorted = Value: Exit Sub
    Case "multiselect"
        If TypeOf mBox Is GtkListBox Then Set lines = mBox: lines.MultiSelect = Value: Exit Sub
        If TypeOf mBox Is GtkFileListBox Then Set files = mBox: files.MultiSelect = Value: Exit Sub
    Case "hasdc"
        If TypeOf mBox Is GtkPictureBox Then Set box = mBox: box.HasDC = Value: Exit Sub
    Case "multiline", "scrollbars", "hideselection"
        If TypeOf mBox Is GtkTextBox Then
            Set text = mBox
            If Name = "multiline" Then text.MultiLine = Value
            If Name = "scrollbars" Then text.ScrollBars = Value
            If Name = "hideselection" Then text.HideSelection = Value
            Exit Sub
        End If
    End Select
    On Error GoTo bad
    CallByName mBox, Name, IIf(IsObject(Value), VbSet, VbLet), Value
    Exit Sub
bad:
    ' (it has no such property, or it is one of the form's window)
    If Err.Number = 438 Or Err.Number = 382 Or Err.Number = 383 Or Err.Number = 393 Or Err.Number = 394 Or OfForm Then Exit Sub
    Err.Raise Err.Number, , Err.Description
End Sub

Private Function WithLength(ByRef Value As Variant) As Byte()
    Dim b() As Byte, a() As Byte
    a = Value
    ReDim b(0 To UBound(a) + 12)                                              ' (four more: an empty one is a count of 0)
    MemLongLong(VarPtr(b(0))) = UBound(a) + 1
    If UBound(a) >= 0 Then MemCopy VarPtr(b(8)), VarPtr(a(0)), UBound(a) + 1
    WithLength = b
End Function

Friend Sub TakeAround(ByVal Values As PropertyBag)
    Dim v As Variant
    mUnder = -1
    If Values.Raw("back", v) Then If v <> vbButtonFace Then mUnder = RealColor(v)
    IsOld = True
End Sub

Friend Property Get Id() As Long
    Id = mNumber
End Property

' (Lives.Pump asks whose window was painted.)
Friend Property Get Handle() As LongLong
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
    DrawAgain
End Sub

' A property that the user gave another value.
Friend Sub Put(ByVal Name As String, ByRef Value As Variant)
    CallByName mBox, Name, IIf(IsObject(Value), VbSet, VbLet), Value
    DrawAgain
End Sub

Friend Sub Renamed(ByVal Name As String, ByVal Index As Long)
    mBox.OwnName = Name
    If Index >= 0 Then mBox.ElementIndex = Index
End Sub

' Its picture is to be made again.
Private Sub DrawAgain()
    StageNow.Changed
    IsOld = True
End Sub

' It decides about its size itself: a list shows whole rows, a combo box is as high as its font.
Friend Function SizedItself() As Boolean
    Dim w As Long, h As Long
    w = ToPixels(mBox.TwipsWidth): h = ToPixels(mBox.TwipsHeight)
    If w = mWide And h = mHigh Then Exit Function
    mWide = w: mHigh = h
    SizedItself = True
End Function

Friend Function NewLook(b() As Byte) As Boolean
    Dim under As Long
    If mWide < 1 Or mHigh < 1 Then Exit Function
    If Not StageNow.Settled() Then
        mTries = mTries + 1
        If mTries < 10 Then Exit Function                                     ' (it stays old: Lives asks again)
    End If
    mTries = 0
    IsOld = False
    under = mUnder
    If under < 0 Then under = RealColor(ThemeColor(StageNow.Widget, "theme_bg_color", vbButtonFace))
    StageNow.LookOf mBox.Cell, mWide, mHigh, under, b
    If mHasSent Then If SameBytes(b, mSent) Then Exit Function
    mSent = b
    mHasSent = True
    NewLook = True
End Function

Friend Sub TearDown()
    If mBox Is Nothing Then Exit Sub
    StageNow.DropControl mBox
    Set mBox = Nothing
End Sub
