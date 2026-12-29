Option Explicit
Const S1 As String = #1/2/2000#
Const S2 As String = #1/2/2000 2:30:05 PM#
Const S3 As String = #2:30:05 PM#
Const S4 = "d" & #1/2/2000#
Const S5 As String = #12/30/1899#
Const S6 As String = #1/2/2000# + 0.5
Const S7 As String = #1/1/100#
Const S8 As String = #12/31/9999 11:59:59 PM#
Const S9 As String = #12/29/1899 6:00:00 AM#
Const S10 As String = #1/1/2000# + 0.99999999
Const S11 As String = #1/1/2000# + 0.4999999
Const S12 As String = #12/29/1899# - 0.99999999
Const S13 = #2026-12-17 08:05:09# & "|" & 1.5
Const S14 As String = #12/31/9999# + 0.999999999

Sub Show(ByVal Name As String, ByVal Value As String, ByVal Runtime As String)
  Console.WriteLine Name & " " & Value & " " & CStr(Value = Runtime)
End Sub

Sub Main()
  Dim D As Date
  Console.Show
  D = #1/2/2000#: Show "S1", S1, CStr(D)
  D = #1/2/2000 2:30:05 PM#: Show "S2", S2, CStr(D)
  D = #2:30:05 PM#: Show "S3", S3, CStr(D)
  D = #1/2/2000#: Show "S4", S4, "d" & CStr(D)
  D = #12/30/1899#: Show "S5", S5, CStr(D)
  D = #1/2/2000#: D = D + 0.5: Show "S6", S6, CStr(D)
  D = #1/1/100#: Show "S7", S7, CStr(D)
  D = #12/31/9999 11:59:59 PM#: Show "S8", S8, CStr(D)
  D = #12/29/1899 6:00:00 AM#: Show "S9", S9, CStr(D)
  D = #1/1/2000#: D = D + 0.99999999: Show "S10", S10, CStr(D)
  D = #1/1/2000#: D = D + 0.4999999: Show "S11", S11, CStr(D)
  D = #12/29/1899#: D = D - 0.99999999: Show "S12", S12, CStr(D)
  D = #2026-12-17 08:05:09#: Show "S13", S13, CStr(D) & "|1.5"
  D = #12/31/9999#: D = D + 0.999999999: Show "S14", S14, CStr(D)
End Sub
