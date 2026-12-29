VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UdtHolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' A class with fields of user-defined types: they are freed with the object.
Private Count As Long
Private M As Mixed
Private P(1) As Point
Private Ms() As Mixed

Public Sub Fill(ByVal S As String)
    Count = Count + 1
    M.S = S
    M.Sub1.Tag = S & "-tag"
    ReDim M.Dyn(1)
    M.Dyn(1) = S & "-dyn"
    Set M.O = New UdtObj
    M.O.Name = S & "-obj"
    P(1).Y = 12
    ReDim Ms(0)
    Ms(0) = M
End Sub

Public Function Describe() As String
    Describe = M.S & " " & M.Sub1.Tag & " " & M.Dyn(1) & " " & M.O.Name & " " & P(1).Y & " " & Ms(0).Dyn(1) & " " & Count
End Function
