VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ComboBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "IntegralHeight Sorted Style"
' VB6's ComboBox (vb6-lang/21-controls-a.md "ComboBox").
Option Explicit
Inherits DropList
Shows DataSource DataField DataMember DataChanged DataFormat

Public Event Change()
Public Event DropDown()
' (VB6 has none of these: the user asks for it by key or menu.)
Public Event Cut(Cancel As Boolean)
Public Event Copy(Cancel As Boolean)
Public Event Paste(Cancel As Boolean)
Public Event Undo(Cancel As Boolean)

Private mStyle As Long
Private mSorted As Boolean
Private mWhole As Boolean         ' IntegralHeight
Private mLocked As Boolean
Private mText As String           ' until there is a window

Friend Sub Reset()
    ResetList
    mStyle = 0: mSorted = False: mWhole = True: mLocked = False: mText = ""
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As ComboBox
    CopyControl Other
    Set o = Other
    mStyle = o.Style: mSorted = o.Sorted: mWhole = o.IntegralHeight: mLocked = o.Locked
    If mStyle <> 2 Then mText = o.Text
End Sub

Friend Sub StartSize()
    StartAs 1200, 315
End Sub

Friend Sub Build()
    MakeDrop Choose(mStyle + 1, 2, 1, 3), IIf(mSorted, 256, 0) Or IIf(mWhole, 0, 1024), mText, 0        ' CBS_SORT, CBS_NOINTEGRALHEIGHT
    TakeFirst
    If mLocked Then ShowLocked
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = TextNow()
End Property

' (With Style 2 a text that is no item shows none.)
Friend Property Let BoundValue(ByVal NewValue As Variant)
    Dim i As Long
    If mStyle <> 2 Or Handle = 0 Then Text = TextOfField(NewValue): Exit Property
    i = FindItem(TextOfField(NewValue))
    If i <> Current() Then MakeCurrent i: RaiseClick
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Property Get OleKind() As Long
    OleKind = 3
End Property

Friend Function Refused(ByVal Msg As Long) As Boolean
    Select Case Msg
    Case 768: If [@Handled]("ComboBox", "Cut") Then RaiseEvent Cut(Refused)                 ' WM_CUT
    Case 769: If [@Handled]("ComboBox", "Copy") Then RaiseEvent Copy(Refused)               ' WM_COPY
    Case 770: If [@Handled]("ComboBox", "Paste") Then RaiseEvent Paste(Refused)             ' WM_PASTE
    Case 199, 772: If [@Handled]("ComboBox", "Undo") Then RaiseEvent Undo(Refused)          ' EM_UNDO, WM_UNDO
    End Select
    If Handle = 0 Then Refused = True
End Function

Friend Sub OleTaken()
    TextTyped
End Sub

Friend Property Get OlePart() As LongLong
    OlePart = EditPart
End Property

Friend Property Get IsLocked() As Boolean
    IsLocked = mLocked
End Property

Private Sub ShowLocked()
    If EditPart <> 0 Then Win32.SendMessageW EditPart, 207, -CLng(mLocked), 0                           ' EM_SETREADONLY
End Sub

Friend Sub RaiseDropDown()
    RaiseEvent DropDown
End Sub

Friend Sub RaiseChange()
    Altered
    RaiseEvent Change
End Sub

Private Function TextNow() As String
    If Handle = 0 Then
        TextNow = mText
    ElseIf EditPart = 0 Then
        TextNow = ItemText(Current())
    Else
        TextNow = EditText()
    End If
End Function

' ---------------------------------------------------------------- the members

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = TextNow()
End Property

' With Style 2 only the text of an item.
Public Property Let Text(ByVal NewText As String)
    Dim i As Long
    Ready
    If Handle = 0 Then mText = NewText: Exit Property
    If EditPart = 0 Then
        i = FindItem(NewText)
        If i < 0 Then FormError 383, "Text"
        MakeCurrent i
        RaiseClick
        Exit Property
    End If
    If NewText = TextNow() Then Exit Property
    Win32.SetWindowTextW EditPart, StrPtr(NewText & "")
    TextTyped
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = ItemText(Index)
End Property

Public Property Let List(ByVal Index As Long, ByVal NewItem As String)
    Ready
    ReplaceItem Index, NewItem
End Property

' The marked part of the text: error 380 with Style 2, that has no text to mark.
Private Sub Marked(ByRef First As Long, ByRef Last As Long)
    Ready
    If EditPart = 0 Then RaiseNumber 380
    Win32.SendMessageW EditPart, 176, VarPtr(First), VarPtr(Last)                                       ' EM_GETSEL
End Sub

Public Property Get SelStart() As LongLong
    Dim a As Long, b As Long
    Marked a, b
    SelStart = a
End Property

Public Property Let SelStart(ByVal NewStart As LongLong)
    Dim a As Long, b As Long
    Marked a, b
    If NewStart < 0 Then RaiseNumber 380
    If NewStart > Len(TextNow()) Then NewStart = Len(TextNow())
    Win32.SendMessageW EditPart, 177, NewStart, NewStart                                                ' EM_SETSEL
End Property

Public Property Get SelLength() As LongLong
    Dim a As Long, b As Long
    Marked a, b
    SelLength = b - a
End Property

Public Property Let SelLength(ByVal NewLength As LongLong)
    Dim a As Long, b As Long
    Marked a, b
    If NewLength < 0 Then RaiseNumber 380
    If NewLength > Len(TextNow()) - a Then NewLength = Len(TextNow()) - a
    Win32.SendMessageW EditPart, 177, a, a + NewLength
End Property

Public Property Get SelText() As String
    Dim a As Long, b As Long
    Marked a, b
    SelText = Mid$(TextNow(), a + 1, b - a)
End Property

Public Property Let SelText(ByVal NewText As String)
    Dim a As Long, b As Long
    Marked a, b
    If NewText = "" And a = b Then Exit Property
    Win32.SendMessageW EditPart, 194, 1, StrPtr(NewText & "")                                           ' EM_REPLACESEL
    TextTyped
End Property

Public Property Get Locked() As Boolean
    Ready
    Locked = mLocked
End Property

Public Property Let Locked(ByVal NewLocked As Boolean)
    Ready
    mLocked = NewLocked
    If Handle <> 0 Then ShowLocked
End Property

' 0: a text and a list that drops, 1: a text and a list that stays, 2: a list that drops.
Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 2 Then RaiseNumber 380
    mStyle = NewStyle
End Property

Public Property Get Sorted() As Boolean
    Ready
    Sorted = mSorted
End Property

Friend Property Let Sorted(ByVal NewSorted As Boolean)
    mSorted = NewSorted
End Property

Public Property Get IntegralHeight() As Boolean
    Ready
    IntegralHeight = mWhole
End Property

Friend Property Let IntegralHeight(ByVal NewWhole As Boolean)
    mWhole = NewWhole
End Property
