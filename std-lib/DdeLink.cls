VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DdeLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The link of a TextBox, Label or PictureBox to a value in another program (vb6-lang/21-controls-a.md "DDE members"; compiler/DESIGN.md "DDE"): what
' LinkTopic, LinkItem, LinkMode and LinkTimeout say, and the conversation. SysLinks does what the system has for it. A control without a link has none.
Option Explicit

Private mOwner As LongLong        ' the control
Private mTopic As String          ' "application|topic"
Private mItem As String
Private mMode As Long
Private mTenths As Long           ' LinkTimeout
Private mBusy As Boolean          ' in LinkOpen
Private mNewTalk As Boolean       ' the conversation has just begun
Private mFollows As String        ' the item that the source tells about

' What SysLinks keeps here.
Public Talk As LongLong           ' the window of this side, 0: no conversation
Public Partner As LongLong        ' the source's
Public Answer As Long             ' 0 none yet, 1 yes, 2 no, 3 busy
Public Late As Long               ' answers that nobody waits for any more
Public Code As Long               ' the format that the source has the item in

Private mNew As Variant           ' the answer to a request

Friend Sub Start(ByVal Owner As LongLong)
    mOwner = Owner
    mTenths = 50
    LinkProc = AddressOf Links.LinkTell
End Sub

Private Sub Class_Terminate()
    If Talk <> 0 Then LinkHang Me
End Sub

Private Function Owner() As Control
    Set Owner = VisualAt(mOwner)
End Function

' The control is gone, or begins anew: the conversation ends and nobody is told.
Friend Sub Leave()
    mMode = 0
    If Talk <> 0 Then LinkHang Me
    mOwner = 0
End Sub

Friend Sub CopyOf(ByVal Other As DdeLink)
    mTopic = Other.Topic: mItem = Other.Item: mTenths = Other.Timeout
End Sub

Friend Property Get WantsPicture() As Boolean
    WantsPicture = (Owner.OleKind = 4)
End Property

' ---------------------------------------------------------------- the properties

Friend Property Get Topic() As String
    Topic = mTopic
End Property

Friend Property Let Topic(ByVal NewTopic As String)
    If NewTopic <> "" And InStr(NewTopic, "|") = 0 Then RaiseNumber 380
    If Talk <> 0 Then HangUp                                             ' (in a .frm LinkMode comes before LinkTopic)
    mTopic = NewTopic
End Property

Friend Property Get Item() As String
    Item = mItem
End Property

' With a link it is to the new item at once.
Friend Property Let Item(ByVal NewItem As String)
    Dim m As Long
    mItem = NewItem
    m = mMode
    If Talk <> 0 And (m = 1 Or m = 3) Then mMode = 2: Follow m
End Property

Friend Property Get Timeout() As Long
    Timeout = mTenths
End Property

Friend Property Let Timeout(ByVal NewTime As Long)
    mTenths = NewTime
End Property

Friend Property Get Mode() As Long
    Mode = mMode
End Property

Friend Property Let Mode(ByVal NewMode As Long)
    Dim p As Long, no As Integer, e As Long
    If NewMode < 0 Or NewMode > 3 Then RaiseNumber 380
    If Owner.IsRaw Then mMode = NewMode: Exit Property                  ' (of the .frm: Join does it when the form is there)
    If NewMode = 0 Then HangUp: Exit Property
    If Talk = 0 Then
        mMode = 0
        p = InStr(mTopic, "|")
        If p = 0 Then FormError 297
        If mBusy Then Exit Property
        mBusy = True
        Owner.LinkSays 1, 0, no
        mBusy = False
        If no <> 0 Then Exit Property
        If mOwner = 0 Then Exit Property
        Late = 0: mFollows = ""
        e = LinkCall(Me, Left$(mTopic, p - 1), Mid$(mTopic, p + 1))
        If e <> 0 Then FormError e
        mMode = 2
        mNewTalk = True
    End If
    Follow NewMode
    mNewTalk = False
End Property

' The form is there: the links that the .frm names are made. One that cannot be made stays at LinkMode 0. (In a program made by VB6 all do.)
Friend Sub Join()
    Dim m As Long
    m = mMode
    If m = 0 Or Talk <> 0 Then Exit Sub
    mMode = 0
    On Error GoTo Failed
    Mode = m
    Exit Sub
Failed:
End Sub

' Mode 1 and 3: the source tells when the item has changed, with its value or without; 1 gets the value at once. When the source does not have the
' item, the link stays as with mode 2.
Private Sub Follow(ByVal NewMode As Long)
    Dim e As Long
    If mFollows <> "" Then
        LinkLetGo Me, mFollows
        mFollows = ""
    End If
    If Talk = 0 Then Exit Sub
    mMode = 2
    If NewMode = 2 Then Exit Sub
    e = LinkAsk(Me, mItem)
    If e = 292 And mNewTalk Then mNewTalk = False: FormError 282       ' (a VB6 program that refuses first says yes and then ends it)
    mNewTalk = False
    If e = 0 Then e = LinkFollow(Me, mItem, NewMode = 3)
    If e <> 0 Then mNew = Empty: FormError e
    mFollows = mItem
    mMode = NewMode
    If NewMode = 1 Then Show1 mNew
    mNew = Empty
End Sub

Private Sub HangUp()
    If Talk = 0 Then mMode = 0: Exit Sub
    LinkHang Me
    Ended
End Sub

' ---------------------------------------------------------------- the methods

Private Sub NeedLink()
    If Talk = 0 Then FormError 293
End Sub

Friend Sub Request()
    Dim e As Long
    NeedLink
    e = LinkAsk(Me, mItem)
    If e <> 0 Then FormError e
    Show1 mNew
    mNew = Empty
End Sub

Friend Sub Poke()
    Dim e As Long
    NeedLink
    If WantsPicture Then e = LinkPokeIt(Me, mItem, Owner.LinkPicture) Else e = LinkPokeIt(Me, mItem, Owner.BoundValue)
    If e <> 0 Then FormError e
End Sub

Friend Sub Execute(ByVal Command As String)
    Dim e As Long
    NeedLink
    e = LinkCommand(Me, Command)
    If e <> 0 Then FormError e
End Sub

' ---------------------------------------------------------------- what comes from the source (SysLinks)

' The answer to a request.
Friend Sub Fetched(ByVal Value As Variant)
    If IsObject(Value) Then Set mNew = Value Else mNew = Value
End Sub

' The item has changed.
Friend Sub Came(ByVal Value As Variant)
    If mOwner <> 0 And mMode = 1 Then Show1 Value
End Sub

Friend Sub Told()
    Dim no As Integer
    If mOwner <> 0 And mMode = 3 Then Owner.LinkSays 4, 0, no
End Sub

' The conversation is over.
Friend Sub Ended()
    Dim no As Integer
    Talk = 0: Partner = 0: mMode = 0: mFollows = ""
    If mOwner <> 0 And Not mNewTalk Then Owner.LinkSays 2, 0, no
End Sub

Private Sub Show1(ByVal Value As Variant)
    If mOwner = 0 Then Exit Sub
    If IsObject(Value) Then
        Set Owner.OlePicture = Value
    ElseIf Not IsEmpty(Value) And Not WantsPicture Then
        Owner.BoundValue = Value
    End If
End Sub
