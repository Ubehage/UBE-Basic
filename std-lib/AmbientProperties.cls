VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AmbientProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' What a UserControl's surroundings are like: UserControl.Ambient (vb6-lang/23-components.md "AmbientProperties").
Option Explicit

Private mOf As LongLong           ' the UserControl; 0 when that is gone

Friend Sub Start(ByVal Address As LongLong)
    mOf = Address
End Sub

Friend Sub Orphan()
    mOf = 0
End Sub

Private Function Site() As VBControlExtender
    Dim c As UserControl
    If mOf = 0 Then FormError 398
    Set c = FormObject(mOf)
    Set Site = c.Around
End Function

Private Function Around() As Form
    Set Around = FormObject(Site().FormAddress)
End Function

Public Property Get DisplayName() As String
Attribute DisplayName.VB_UserMemId = 0
    DisplayName = Site().Name
    If Site().ElementIndex >= 0 Then DisplayName = DisplayName & "(" & Site().ElementIndex & ")"
    DisplayName = Around().Told(-702, DisplayName)
End Property

Public Property Get BackColor() As Long
    BackColor = Around().OwnBack
End Property

Public Property Get ForeColor() As Long
    ForeColor = Around().OwnFore
End Property

Public Property Get Font() As StdFont
    Set Font = Around().OwnFont
End Property

' The palette around the control is of screens with 256 colors: there is none.
Public Property Get Palette() As StdPicture
    Set Palette = NoPicture()
End Property

Public Property Get RightToLeft() As Boolean
    RightToLeft = Around().Told(-732, Around().RightToLeft)
End Property

' The language of the user, as Windows numbers it.
Public Property Get LocaleID() As Long
    LocaleID = Around().Told(-705, SysTextLcid())
End Property

Public Property Get MessageReflect() As Boolean
    MessageReflect = Around().Told(-706, True)
End Property

' The units of what it stands on.
Public Property Get ScaleUnits() As String
    ScaleUnits = Around().Told(-707, Choose(Site().Around().Mode + 1, "User", "Twip", "Point", "Pixel", "Character", "Inch", "Millimeter", "Centimeter"))
End Property

Public Property Get TextAlign() As Integer
    TextAlign = Around().Told(-708, 0)
End Property

Public Property Get UserMode() As Boolean
    UserMode = Around().Told(-709, True)
End Property

Public Property Get UIDead() As Boolean
    UIDead = Around().Told(-710, False)
End Property

Public Property Get ShowGrabHandles() As Boolean
    ShowGrabHandles = Around().Told(-711, False)
End Property

Public Property Get ShowHatching() As Boolean
    ShowHatching = Around().Told(-712, False)
End Property

Public Property Get DisplayAsDefault() As Boolean
    DisplayAsDefault = Around().Told(-713, Site().IsThick)
End Property

Public Property Get SupportsMnemonics() As Boolean
    SupportsMnemonics = Around().Told(-714, True)
End Property
