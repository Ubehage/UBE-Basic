VERSION 5.00
Begin VB.UserControl Pad
   AccessKeys      =   "p"
   BackColor       =   &H00FFFFFF&
   Windowless      =   -1  'True
   ClientHeight    =   900
   ClientWidth     =   2700
   MousePointer    =   3  'I-Beam
   ScaleHeight     =   60
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   180
End
Attribute VB_Name = "Pad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' It has a background and takes the focus and keys. What is typed is seen; the line under it is drawn outside Paint.
Public Event Click()
Public Event KeyPress(KeyAscii As Integer)
Public Event Moved(ByVal IsOver As Boolean)
Private mText As String
Private mNotes As String
Private mHas As Boolean

Private Sub Note(ByVal What As String)
    mNotes = mNotes & What & " "
End Sub

Public Function Notes() As String
    Notes = mNotes
    mNotes = ""
End Function

Private Sub UserControl_Paint()
    CurrentX = 6: CurrentY = 6
    Print mText & IIf(mHas, "|", "")
    Line (0, 0)-(ScaleWidth - 1, ScaleHeight - 1), IIf(mHas, vbRed, vbBlack), B
End Sub

Public Property Get Text() As String
    Text = mText
End Property

Public Property Let Text(ByVal NewText As String)
    mText = NewText
    PropertyChanged "Text"
    Refresh
End Property

' (outside Paint, and read back from what is seen)
Public Function Mark() As String
    Dim i As Long
    For i = 10 To 100 Step 10
        Line (i, 40)-(i + 5, 50), vbBlue, BF
    Next
    Mark = Hex$(Point(12, 45)) & " " & Hex$(Point(18, 45))
End Function

Private Sub UserControl_KeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
    If KeyAscii >= 32 Then mText = mText & Chr$(KeyAscii): Refresh
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Or KeyCode = vbKeyLeft Then Note "key" & KeyCode
End Sub

Private Sub UserControl_AccessKeyPress(KeyAscii As Integer)
    Note "letter" & Chr$(KeyAscii)
End Sub

Private Sub UserControl_EnterFocus()
    Note "enter"
End Sub

Private Sub UserControl_ExitFocus()
    Note "exit"
End Sub

Private Sub UserControl_GotFocus()
    mHas = True: Note "got": Refresh
End Sub

Private Sub UserControl_LostFocus()
    mHas = False: Note "lost": Refresh
End Sub

Private Sub UserControl_MouseEnter()
    Note "over"
End Sub

Private Sub UserControl_MouseLeave()
    Note "away"
End Sub

Private Sub UserControl_DblClick()
    Note "twice"
End Sub

Private Sub UserControl_Show()
    Note "show"
End Sub

Private Sub UserControl_Hide()
    Note "hide"
End Sub

Private Sub UserControl_Resize()
    Note "size" & ScaleWidth & "x" & ScaleHeight
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mText = PropBag.ReadProperty("Text", "")
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Text", mText, ""
End Sub

Public Property Get Handle() As Long
    Handle = CLng(hWnd)
End Property

Public Function Place() As String
    Place = Ambient.DisplayName
    Place = Place & " " & Extender.Name
    Place = Place & " " & ScaleWidth & "x" & ScaleHeight
End Function
