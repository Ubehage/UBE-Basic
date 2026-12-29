Option Explicit
Sub Main()
  On Error Resume Next
  Dim V As Variant
  Dim N As Variant
  Dim E As Variant
  Dim I As Long
  Dim T As String
  Console.Show
  N = Null
  Console.WriteLine CStr(RGB(1, 2, 3)) & " " & TypeName(RGB(1, 2, 3))
  Console.WriteLine CStr(RGB(255, 255, 255))
  Console.WriteLine CStr(RGB(300, 0, 0)) & " " & CStr(RGB(0, 300, 0)) & " " & CStr(RGB(0, 0, 300))
  Err.Clear: V = RGB(-1, 0, 0): Console.WriteLine "neg " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(0, -5, 0): Console.WriteLine "neg2 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(1.5, 2.5, 3.4): Console.WriteLine "round " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(40000, 0, 0): Console.WriteLine "big " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB("10", 0, 0): Console.WriteLine "text " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB("x", 0, 0): Console.WriteLine "badtext " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(1000000, 0, 0): Console.WriteLine "huge " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(-40000, 0, 0): Console.WriteLine "hugeneg " & Err.Number & " " & CStr(V)
  For I = 0 To 15
    T = T & " " & Hex$(QBColor(I))
  Next I
  Console.WriteLine Mid$(T, 2) & " " & TypeName(QBColor(1))
  Err.Clear: V = Empty: V = QBColor(16): Console.WriteLine "16 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(-1): Console.WriteLine "-1 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(2.5): Console.WriteLine "2.5 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(15.6): Console.WriteLine "15.6 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor("3"): Console.WriteLine "text " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(40000): Console.WriteLine "big " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(3000000000#): Console.WriteLine "huge " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(255, 255, 255.5): Console.WriteLine "rgb255.5 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(32767, 32767, 32767): Console.WriteLine "rgbmax " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(0, 0, 32768): Console.WriteLine "rgb32768 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(-0.4, 0, 0): Console.WriteLine "rgb-0.4 " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(N, 0, 0): Console.WriteLine "rgbnull " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = RGB(E, 1, 0): Console.WriteLine "rgbempty " & Err.Number & " " & CStr(V)
  Err.Clear: V = Empty: V = QBColor(N): Console.WriteLine "qbnull " & Err.Number & " " & CStr(V)
End Sub
