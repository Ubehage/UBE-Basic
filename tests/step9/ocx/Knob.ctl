VERSION 5.00
Begin VB.UserControl Knob
   BackColor       =   &H00FFFFC0&
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   DefaultCancel   =   -1  'True
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   Begin VB.CommandButton Command1
      Caption         =   "&More"
      Height          =   375
      Left            =   1560
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox Text1
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Text            =   "text"
      Top             =   960
      Width           =   1215
   End
End
Attribute VB_Name = "Knob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public Event Click()
Attribute Click.VB_UserMemId = -600
Public Event Changed(ByVal OldValue As Long, NewValue As Long)
Private mValue As Long
Private mCaption As String

Public Property Get Value() As Long
Attribute Value.VB_Description = "Where the knob stands"
Attribute Value.VB_UserMemId = 0
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    Dim n As Long
    n = NewValue
    RaiseEvent Changed(mValue, n)
    mValue = n
    PropertyChanged "Value"
    UserControl.Refresh
End Property

Public Property Get Caption() As String
Attribute Caption.VB_UserMemId = -518
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    mCaption = NewCaption
    PropertyChanged "Caption"
    UserControl.Refresh
End Property

Public Property Get BackColor() As Long
Attribute BackColor.VB_UserMemId = -501
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal NewColor As Long)
    UserControl.BackColor = NewColor
    PropertyChanged "BackColor"
End Property

Public Property Get Font() As StdFont
    Set Font = UserControl.Font
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    Set UserControl.Font = NewFont
    PropertyChanged "Font"
End Property

Public Property Get Picture() As StdPicture
    Set Picture = UserControl.Picture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Set UserControl.Picture = NewPicture
    PropertyChanged "Picture"
End Property

Public Property Get Text() As String
    Text = Text1.Text
End Property

' What the container says of itself.
Public Function Around() As String
    Around = "name=" & Ambient.DisplayName & " mode=" & Ambient.UserMode & " back=" & Hex$(Ambient.BackColor) & " font=" & Ambient.Font.Name & " size=" & CLng(Ambient.Font.Size)
End Function

Public Function OuterName() As String
    On Error Resume Next
    OuterName = "none"
    OuterName = Extender.Name
End Function

Public Sub Grow(ByVal Wide As Long, ByVal High As Long)
    UserControl.Size Wide * Screen.TwipsPerPixelX, High * Screen.TwipsPerPixelY
End Sub

Public Function Size() As String
    Size = CLng(ScaleX(ScaleWidth, vbTwips, vbPixels)) & "x" & CLng(ScaleY(ScaleHeight, vbTwips, vbPixels))
End Function

Private Sub Command1_Click()
    Note "More"
    Value = Value + 1
End Sub

Private Sub Text1_GotFocus()
    Note "Text1+"
End Sub

Private Sub Text1_LostFocus()
    Note "Text1-"
End Sub

Private Sub Command1_GotFocus()
    Note "Command1+"
End Sub

Private Sub Command1_LostFocus()
    Note "Command1-"
End Sub

Private Sub UserControl_Initialize()
    Note "Initialize"
End Sub

Private Sub UserControl_InitProperties()
    Note "InitProperties"
    mCaption = Ambient.DisplayName
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Note "ReadProperties"
    mValue = PropBag.ReadProperty("Value", 0)
    mCaption = PropBag.ReadProperty("Caption", "")
    UserControl.BackColor = PropBag.ReadProperty("BackColor", &HFFFFC0)
    Set UserControl.Font = PropBag.ReadProperty("Font", Ambient.Font)
    Set UserControl.Picture = PropBag.ReadProperty("Picture", Nothing)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Note "WriteProperties"
    PropBag.WriteProperty "Value", mValue, 0
    PropBag.WriteProperty "Caption", mCaption, ""
    PropBag.WriteProperty "BackColor", UserControl.BackColor, &HFFFFC0
    PropBag.WriteProperty "Font", UserControl.Font, Ambient.Font
    PropBag.WriteProperty "Picture", UserControl.Picture, Nothing
End Sub

Private Sub UserControl_Resize()
    Note "Resize"
End Sub

Private Sub UserControl_Show()
    Note "Show"
End Sub

Private Sub UserControl_Hide()
    Note "Hide"
End Sub

Private Sub UserControl_EnterFocus()
    Note "Enter"
End Sub

Private Sub UserControl_ExitFocus()
    Note "Exit"
End Sub

Private Sub UserControl_AccessKeyPress(KeyAscii As Integer)
    Note "Access" & KeyAscii
End Sub

Private Sub UserControl_AmbientChanged(PropertyName As String)
    Note "Ambient:" & PropertyName
End Sub

Private Sub UserControl_Click()
    Note "Click"
    RaiseEvent Click
End Sub

Private Sub UserControl_Paint()
    UserControl.CurrentX = 120: UserControl.CurrentY = 60
    UserControl.Print mCaption & " " & mValue
    UserControl.Line (120, 480)-(2700, 780), vbBlack, B
    UserControl.Line (120, 480)-(120 + 25 * mValue, 780), vbRed, BF
End Sub

Private Sub UserControl_Terminate()
    Note "Terminate"
End Sub
