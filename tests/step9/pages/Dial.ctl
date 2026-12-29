VERSION 5.00
Begin VB.UserControl Dial
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2700
   PropertyPages   =   "Dial.ctx":0000
   ScaleHeight     =   1200
   ScaleWidth      =   2700
End
Attribute VB_Name = "Dial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mValue As Long
Private mCaption As String

Private Sub UserControl_InitProperties()
    mCaption = "new"
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mCaption = PropBag.ReadProperty("Caption", "read")
    mValue = PropBag.ReadProperty("Value", 0)
    UserControl.ForeColor = PropBag.ReadProperty("ForeColor", vbBlack)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Caption", mCaption, "read"
    PropBag.WriteProperty "Value", mValue, 0
    PropBag.WriteProperty "ForeColor", UserControl.ForeColor, vbBlack
End Sub

Private Sub UserControl_Paint()
    CurrentX = 0: CurrentY = 0
    If Not UserControl.Picture Is Nothing Then If UserControl.Picture.Type <> 0 Then CurrentX = 900
    Print mCaption & " " & mValue
End Sub

Public Property Get Value() As Long
Attribute Value.VB_ProcData.VB_Invoke_Property = "DialPage"
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    If NewValue < 0 Then Err.Raise 380
    mValue = NewValue
    PropertyChanged "Value"
    Refresh
End Property

Public Property Get Caption() As String
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    mCaption = NewCaption
    PropertyChanged "Caption"
    Refresh
End Property

Public Property Get BackColor() As OLE_COLOR
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal NewColor As OLE_COLOR)
    UserControl.BackColor = NewColor
    PropertyChanged "BackColor"
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal NewColor As OLE_COLOR)
    UserControl.ForeColor = NewColor
    PropertyChanged "ForeColor"
    Refresh
End Property

' (Only to be read: no page shows it.)
Public Property Get EdgeColor() As OLE_COLOR
    EdgeColor = 255
End Property

Public Property Get Font() As StdFont
    Set Font = UserControl.Font
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    Set UserControl.Font = NewFont
    PropertyChanged "Font"
    Refresh
End Property

Public Property Get Picture() As StdPicture
    Set Picture = UserControl.Picture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Set UserControl.Picture = NewPicture
    PropertyChanged "Picture"
    Refresh
End Property

' What the pages did.
Public Function Notes() As String
    Notes = TakeNotes()
End Function
