Option Explicit
Sub RD(ByVal T As String)
  On Error Resume Next
  Dim D As Double
  D = -99
  Err.Clear
  D = T
  Console.WriteLine "D<-[" & T & "]|" & CStr(D) & "|" & Err
End Sub
Sub RS(ByVal T As String)
  On Error Resume Next
  Dim F As Single
  F = -99
  Err.Clear
  F = T
  Console.WriteLine "F<-[" & T & "]|" & CStr(F) & "|" & Err
End Sub
Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Double
  Dim F As Single
  Dim E As Double
  RD "1.5"
  RD "  2.25  "
  RD "-0.5"
  RD "- 3.5"
  RD "+7"
  RD ".5"
  RD "5."
  RD "1e3"
  RD "1.5E-7"
  RD "1E400"
  RD "1E-400"
  RD "&H10"
  RD "&HFFFF"
  RD "-&HFFFF"
  RD "&H8000000000000000"
  RD "1E308"
  RD "1.7976931348623157E308"
  RD "1.7976931348623159E308"
  RD "2E308"
  RD "4.9406564584124654E-324"
  RD "2.4703282292062328E-324"
  RD "2.4703282292062327E-324"
  RD "0.1"
  RD "0.333333333333333333333333333333"
  RD "123456789012345678901234567890"
  RD "1E+999999999999"
  RD "1E-999999999999"
  RD ""
  RD "x"
  RD "1,5"
  RD "1.5.5"
  RD "1.5E"
  RD "1d5"
  RD "."
  RD "--1"
  RD "1 5"
  RS "0.1"
  RS "3.4028234E38"
  RS "3.4028236E38"
  RS "1E39"
  RS "1E-50"
  RS "1E-45"
  RS "16777217"
  RS "16777219"
  RS "&H7FFFFFFFFFFFFFFF"
  RS "x"
  Err.Clear
  D = "9007199254740993"
  Console.WriteLine "2^53+1 " & CStr(D - 9007199254740992#)
  D = "9007199254740995"
  Console.WriteLine "2^53+3 " & CStr(D - 9007199254740992#)
  D = "9007199254740993.0000000000000000000000000000001"
  Console.WriteLine "2^53+1+ " & CStr(D - 9007199254740992#)
  D = "0.1"
  E = "0.2"
  D = D + E
  Console.WriteLine "0.1+0.2 " & CStr(D) & " " & (D = 0.3) & " " & (D = 0.1 + 0.2)
  F = "16777217"
  Console.WriteLine "F 2^24+1 " & CStr(F - 16777216)
  F = "16777219"
  Console.WriteLine "F 2^24+3 " & CStr(F - 16777216)
  F = "0.1"
  Console.WriteLine "F 0.1 = 0.1! " & (F = 0.1!)
  D = "0." & String$(400, "0") & "1"
  Console.WriteLine "tiny " & CStr(D) & " " & Err
  D = String$(5000, "9") & "E-4700"
  Console.WriteLine "many nines " & CStr(D) & " " & Err
End Sub
