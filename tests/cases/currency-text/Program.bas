Option Explicit
Function Echo(ByVal T As String) As String
  On Error Resume Next
  Echo = "[" & T & "]"
End Function
Function Back(ByVal C As Currency) As Currency
  On Error Resume Next
  Back = C
End Function
Function AsText(ByVal C As Currency) As String
  On Error Resume Next
  AsText = C
End Function
Sub Main()
  On Error Resume Next
  Console.Show
  Dim C As Currency, T As String, S(1 To 2) As String
  C = -0.5: Console.WriteLine "CStr -0.5 " & CStr(C)
  C = -1234567.891: Console.WriteLine "CStr " & CStr(C)
  C = 0: Console.WriteLine "CStr 0 " & CStr(C)
  C = -0.0001: Console.WriteLine "& " & C & "|" & (C & "")
  Console.WriteLine "max " & CStr(922337203685477.5807@) & " " & (-922337203685477.5807@ - 0.0001@)
  Console.WriteLine "CStr 1E14 " & CStr(100000000000000@) & " " & CStr(0.0001@) & " " & CStr(-10.01@) & " " & CStr(123.4560@)
  Console.WriteLine "Str " & Str(1.5@) & "|" & Str(-0.0001@) & "|" & Str(0@) & "|" & Str(12@) & "|" & Str$(-3.25@)
  C = 1.2345: T = C: Console.WriteLine "T=C " & T
  S(2) = C: Console.WriteLine "S(2)=C " & S(2)
  Console.WriteLine "Echo " & Echo(C) & " AsText " & AsText(2.5)
  T = "0.00005": C = T: Console.WriteLine "s 0.00005 " & C
  T = "0.00015": C = T: Console.WriteLine "s 0.00015 " & C
  T = "0.00025": C = T: Console.WriteLine "s 0.00025 " & C
  T = "-0.00025": C = T: Console.WriteLine "s -0.00025 " & C
  T = "0.000250001": C = T: Console.WriteLine "s 0.000250001 " & C
  T = "1.23456789": C = T: Console.WriteLine "s 1.23456789 " & C
  T = "1e3": C = T: Console.WriteLine "s 1e3 " & C
  T = "&H10": C = T: Console.WriteLine "s &H10 " & C
  T = " 12 ": C = T: Console.WriteLine "s sp12sp " & C
  T = "922337203685477.5807": C = T: Console.WriteLine "s max " & C
  T = "-922337203685477.5808": C = T: Console.WriteLine "s min " & C
  T = "1.5E-3": C = T: Console.WriteLine "s 1.5E-3 " & C
  Console.WriteLine "Back " & Back("2.71828") & " " & Back(T)
  C = 7: T = "abc": Err.Clear: C = T: Console.WriteLine "s abc " & Err & " " & C
  T = "": Err.Clear: C = T: Console.WriteLine "s empty " & Err & " " & C
  T = "922337203685477.5808": Err.Clear: C = T: Console.WriteLine "s too big " & Err & " " & C
  T = "922337203685477.58075": Err.Clear: C = T: Console.WriteLine "s max+half " & Err & " " & C
  T = "&H7FFFFFFFFFFFFFFF": Err.Clear: C = T: Console.WriteLine "s hex too big " & Err & " " & C
  T = "1,5": Err.Clear: C = T: Console.WriteLine "s 1,5 " & Err & " " & C
End Sub
