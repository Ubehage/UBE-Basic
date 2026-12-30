VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DdeTalk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One conversation of a form that is a source (DdeSource) with another program.
Option Explicit

Public Window As LongLong         ' of this side
Public Partner As LongLong

Private mSource As LongLong       ' the DdeSource
Private mForm As LongLong
Private mCount As Long            ' what the other side follows
Private mItem() As String
Private mAt() As LongLong         ' the control
Private mCode() As Long
Private mBare() As Boolean

Friend Sub Start(ByVal Source As DdeSource, ByVal Client As LongLong)
    mSource = ObjPtr(Source)
    mForm = Source.FormAddress
    Partner = Client
    Window = EndWindow(3, ObjPtr(Me))
End Sub

Friend Sub HangUp()
    If Window <> 0 Then EndTalk Window, Partner
    Window = 0: mCount = 0
End Sub

Private Sub Class_Terminate()
    HangUp
End Sub

' The other side has ended it.
Friend Sub Ended()
    Dim no As Integer, f As Form
    Window = 0: mCount = 0
    Set f = FormObject(mForm)
    DdeOf(mForm).Forget Me
    f.LinkSays 2, "", no
End Sub

' The control that Item names: a TextBox, Label or PictureBox of the form, also an element "Name(3)". 0: none.
Friend Function ItemAt(ByVal Item As String) As LongLong
    Dim c As Control
    On Error Resume Next
    Set c = Feeds.SourceOn(FormObject(mForm), Item)
    On Error GoTo 0
    If c Is Nothing Then Exit Function
    If TypeOf c Is TextBox Or TypeOf c Is Label Or TypeOf c Is PictureBox Then ItemAt = ObjPtr(c)
End Function

Friend Sub Follow(ByVal Item As String, ByVal At As LongLong, ByVal Code As Long, ByVal Bare As Boolean)
    LetGo Item
    ReDim Preserve mItem(0 To mCount): ReDim Preserve mAt(0 To mCount): ReDim Preserve mCode(0 To mCount): ReDim Preserve mBare(0 To mCount)
    mItem(mCount) = Item: mAt(mCount) = At: mCode(mCount) = Code: mBare(mCount) = Bare
    mCount = mCount + 1
End Sub

' ("": all of them)
Friend Sub LetGo(ByVal Item As String)
    Dim i As Long, n As Long
    For i = 0 To mCount - 1
        If Item <> "" And StrComp(mItem(i), Item, vbTextCompare) <> 0 Then
            mItem(n) = mItem(i): mAt(n) = mAt(i): mCode(n) = mCode(i): mBare(n) = mBare(i)
            n = n + 1
        End If
    Next
    mCount = n
End Sub

Friend Sub Altered(ByVal At As LongLong)
    Dim i As Long
    For i = 0 To mCount - 1
        If mAt(i) = At Then DdePush Me, Window, mItem(i), At, mCode(i), mBare(i)
    Next
End Sub

' LinkPoke of the other side.
Friend Function Poked(ByVal At As LongLong, ByVal Value As Variant) As Boolean
    Dim c As Control
    If At = 0 Or IsEmpty(Value) Then Exit Function
    Set c = VisualAt(At)
    If IsObject(Value) <> (c.OleKind = 4) Then Exit Function
    If IsObject(Value) Then Set c.OlePicture = Value Else c.BoundValue = Value
    Poked = True
End Function

' LinkExecute of the other side: False when the program leaves Cancel as it is.
Friend Function Command(ByVal Text As String) As Boolean
    Dim no As Integer
    no = True
    FormObject(mForm).LinkSays 4, Text, no
    Command = (no = 0)
End Function
