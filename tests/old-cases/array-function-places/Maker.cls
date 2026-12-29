VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Maker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Prefix As String

Public Function Names(ByVal Count As Long) As String()
  Dim T() As String
  Dim I As Long
  ReDim T(1 To Count)
  For I = 1 To Count
    T(I) = Prefix & CStr(I)
  Next I
  Names = T
End Function

Public Property Get Sizes() As Long()
  ReDim Sizes(0 To 4)
End Property
