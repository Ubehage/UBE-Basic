Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim C As New Collection
  Dim D As Collection
  Set D = New Collection
  C.N = 5
  D.N = 2
  If TypeOf D Is Collection Then Main = C.N + D.N
End Function
