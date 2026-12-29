VERSION 5.00
Begin VB.UserControl Gauge 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   ScaleHeight     =   300
   ScaleWidth      =   1800
End
Attribute VB_Name = "Gauge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mValue As Long

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    mValue = NewValue
    UserControl.Refresh
    PropertyChanged "Value"
End Property

Public Property Get Where() As String
    Where = TypeName(UserControl.Parent)
End Property

Public Sub GoTo1(ByVal Target As String)
    UserControl.Hyperlink.NavigateTo Target
End Sub

Private Sub UserControl_Paint()
    UserControl.Line (0, 0)-(ScaleWidth * mValue / 100, ScaleHeight), vbRed, BF
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mValue = PropBag.ReadProperty("Value", 0)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Value", mValue, 0
End Sub
