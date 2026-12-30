VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Own"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Color As Long
Private mDefault As Long

Public Property Get Default() As Long
    Default = mDefault
End Property

Public Property Let Default(ByVal NewValue As Long)
    mDefault = NewValue * 2
End Property

Public Function Inside() As String
    Default = Color + 1
    Inside = Color & " " & Default & " " & Gray
End Function
