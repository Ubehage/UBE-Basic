Public Type TS
  S As String
  L As Long
End Type

Public Common As TS
Public List(1 To 2) As TS

Function Main() As Long
  Common.S = "shared"
  List(1) = Common
  If Module2.Check() Then Main = 1
  If Common.S = "changed" And List(2).S = "shared" Then Main = Main + 2
End Function
