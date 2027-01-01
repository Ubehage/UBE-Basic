VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkSpot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A control of GTK that the IDE's designer shows. It stands on the GtkStage that all share. A GtkForm is shown as well: its area, which looks like a GtkPictureBox
' without a border.
Option Explicit
Inherits Spot

Private mBox As GtkControl
Private mLook As LongLong         ' GTK's picture of it, which says when it is another one
Private mUnder As Long            ' the color of the form around it; -1: that of the theme
Private mSent() As Byte           ' the picture that the IDE has
Private mHasSent As Boolean
Private mRefused As String

Friend Property Get Held() As Object
    Set Held = mBox
End Property

Friend Property Get Refused() As String
    Refused = mRefused
End Property

Friend Sub Start(ByVal Host As LongLong, ByVal Id As Long, ByVal Values As PropertyBag)
    Dim n As Variant, v As Variant, class As String, isForm As Boolean
    Begin Id, Values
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
    mLook = gtk_widget_paintable_new(mBox.Cell)
    Listen mLook, "invalidate-contents", ObjPtr(StageNow), sgLooks, 2
    SizeIs ToPixels(mBox.TwipsWidth), ToPixels(mBox.TwipsHeight)
    StageNow.Holds Wide, High
    DrawAgain
End Sub

' A property as the form's file has it. Where it stands and when it comes is the IDE's business, as is what fields of a record it shows.
Private Sub PutValue(ByVal Name As String, ByRef Value As Variant, ByVal OfForm As Boolean)
    If InStr("|name|index|left|top|width|height|visible|tabindex|align|datasource|datafield|datamember|dataformat|", "|" & Name & "|") > 0 Then Exit Sub
    ' (the picture box that stands for the form has these too, but they mean the window)
    If OfForm And (Name = "borderstyle" Or Name = "enabled") Then Exit Sub
    On Error GoTo bad
    If mBox.TakeDesign(Name, Value) Then Exit Sub
    CallByName mBox, Name, IIf(IsObject(Value), VbSet, VbLet), Value
    Exit Sub
bad:
    ' (what the picture box does not have belongs to the form's window)
    If OfForm And Err.Number = 438 Then Exit Sub
    mRefused = mRefused & IIf(mRefused = "", "", "|") & Name
End Sub

Friend Sub TakeAround(ByVal Values As PropertyBag)
    Dim v As Variant
    mUnder = -1
    If Values.Raw("back", v) Then If v <> vbButtonFace Then mUnder = RealColor(v)
    IsMarked = True
End Sub

' (GTK says when it looks different: a theme, a picture that came later.)
Friend Property Get IsOld() As Boolean
    If mLook <> 0 Then If g_object_get_data(mLook, U("ube-old")) <> 0 Then g_object_set_data mLook, U("ube-old"), 0: DrawAgain
    IsOld = IsMarked
End Property

Friend Sub Resized(ByVal Wide As Long, ByVal High As Long)
    mBox.PutSize 0, 0, ToTwips(Wide), ToTwips(High)
    SizeIs Wide, High
    StageNow.Holds Wide, High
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
    IsMarked = True
End Sub

' It decides about its size itself: a list shows whole rows, a combo box is as high as its font.
Friend Function SizedItself() As Boolean
    Dim w As Long, h As Long
    w = ToPixels(mBox.TwipsWidth): h = ToPixels(mBox.TwipsHeight)
    If w = Wide And h = High Then Exit Function
    SizeIs w, h
    StageNow.Holds w, h
    SizedItself = True
End Function

Friend Function NewLook(b() As Byte) As Boolean
    Dim under As Long
    If Wide < 1 Or High < 1 Then Exit Function
    If Not StageNow.Settled() Then Exit Function                              ' (it stays old: Lives asks again)
    g_object_set_data mLook, U("ube-old"), 0
    IsMarked = False
    under = mUnder
    If under < 0 Then under = RealColor(ThemeColor(StageNow.Widget, "theme_bg_color", vbButtonFace))
    StageNow.LookOf mLook, Wide, High, under, b
    If mHasSent Then If SameBytes(b, mSent) Then Exit Function
    mSent = b
    mHasSent = True
    NewLook = True
End Function

Friend Sub TearDown()
    If mLook <> 0 Then g_object_unref mLook: mLook = 0
    If mBox Is Nothing Then Exit Sub
    StageNow.DropControl mBox
    Set mBox = Nothing
End Sub
