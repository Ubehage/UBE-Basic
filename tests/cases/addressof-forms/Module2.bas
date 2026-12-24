Attribute VB_Name = "Module2"
Option Explicit

Public Function Triple(ByVal N As Long) As Long
  On Error Resume Next
  Triple = N * 3
End Function

Public Function TripleAddress() As LongPtr
  On Error Resume Next
  TripleAddress = AddressOf Triple
End Function
