VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BoxData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An open MsgBox or InputBox (Boxes.bas).
Option Explicit

Public Text As String
Public Title As String
Public Flags As Long              ' DrawText's, for the text
Public Icon As Long               ' vbCritical and the others, 0 for none
Public Font As LongLong
Public TextX As Long              ' the places of the text and of the icon
Public TextY As Long
Public TextW As Long
Public TextH As Long
Public IconX As Long
Public IconY As Long
Public IconSize As Long
Public Foot As Long               ' where the gray part with the buttons begins; 0: all is gray
Public Edit As LongLong           ' the line of an InputBox
Public Entry As String            ' and its text
Public EscId As Long              ' the button that Esc and the X mean, 0: they do nothing
Public HelpFile As String
Public Topic As LongLong
Public Copies As Boolean          ' Ctrl+C takes its texts
Public Focus As LongLong          ' the control that has the focus when the box is active
Public Default As LongLong        ' the button that Enter presses
Public Answer As Long             ' the button that was pressed, 0 while it is open
Private mKids(0 To 5) As LongLong ' its controls, in the order of Tab
Private mCount As Long

Public Sub AddKid(ByVal hWnd As LongLong)
    mKids(mCount) = hWnd
    mCount = mCount + 1
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Kid(ByVal Which As Long) As LongLong
    Kid = mKids(Which)
End Property

' The next control after hWnd, or the one before it (Turn -1).
Public Function After(ByVal hWnd As LongLong, ByVal Turn As Long) As LongLong
    Dim i As Long
    For i = 0 To mCount - 1
        If mKids(i) = hWnd Then Exit For
    Next
    After = mKids((i + Turn + mCount) Mod mCount)
End Function
