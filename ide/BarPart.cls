VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BarPart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The sums of a scroll bar that its control draws itself.
Option Explicit

Public Length As Long             ' of the bar, in pixels
Public Total As Long              ' how much there is
Public Page As Long               ' how much of it is seen
Public Dragged As Boolean
Private mValue As Long
Private mGrab As Long

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    If NewValue > Total - Page Then NewValue = Total - Page
    If NewValue < 0 Then NewValue = 0
    mValue = NewValue
End Property

Public Property Get Needed() As Boolean
    Needed = Total > Page And Page > 0 And Length > 0
End Property

Public Property Get ThumbSize() As Long
    If Not Needed Then Exit Property
    ThumbSize = CLng(CDbl(Length) * Page / Total)
    If ThumbSize < Dp(24) Then ThumbSize = Dp(24)
    If ThumbSize > Length Then ThumbSize = Length
End Property

Public Property Get ThumbAt() As Long
    If Needed Then ThumbAt = CLng(CDbl(Length - ThumbSize) * mValue / (Total - Page))
End Property

' The mouse goes down at P: on the thumb it takes hold of it, beside it one page is turned.
Public Sub Press(ByVal P As Long)
    If Not Needed Then Exit Sub
    If P < ThumbAt Then
        Value = mValue - Page
    ElseIf P >= ThumbAt + ThumbSize Then
        Value = mValue + Page
    Else
        Dragged = True
        mGrab = P - ThumbAt
    End If
End Sub

Public Sub Drag(ByVal P As Long)
    If Dragged And Length > ThumbSize Then Value = CLng(CDbl(P - mGrab) * (Total - Page) / (Length - ThumbSize))
End Sub
