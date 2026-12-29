VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LicenseInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An element of Licenses.
Option Explicit

Private mProgID As String
Private mKey As String

Friend Sub Start(ByVal ProgID As String, ByVal Key As String)
    mProgID = ProgID
    mKey = Key
End Sub

Public Property Get ProgId() As String
    ProgId = mProgID
End Property

Public Property Get LicenseKey() As String
    LicenseKey = mKey
End Property
