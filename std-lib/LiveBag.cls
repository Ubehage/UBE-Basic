VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LiveBag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a control writes of itself for the IDE's designer: a PropertyBag that puts everything into the answer, and knows the names as they were written.
Option Explicit
Inherits PropertyBag

Private mInto As PropertyBag
Private mShown As String

Friend Sub Start(ByVal Into As PropertyBag)
    Set mInto = Into
End Sub

Friend Property Get Names() As String
    Names = Mid$(mShown, 2)
End Property

Public Sub WriteProperty(ByVal Name As String, ByVal Value As Variant, Optional ByVal DefaultValue As Variant)
    If Name = "" Then RaiseNumber 5
    If Not IsMissing(DefaultValue) Then If IsSame(Value, DefaultValue) Then Exit Sub
    mInto.WriteProperty "o:" & Name, Value
    mShown = mShown & "|" & Name
End Sub
