Option Explicit

Sub Main()
  Console.Show
  Dim I As Long, S As String, D As Double, F As Single, C As Currency, Dt As Date, B As Byte, L As String
  S = "12"
  For I = "2" To S Step "5": L = L & " " & I: Next I
  Console.WriteLine "Long" & L
  L = ""
  For D = "0.5" To "1.5" Step "0.5": L = L & " " & D: Next D
  Console.WriteLine "Double" & L
  L = ""
  For I = "2.5" To "4.5": L = L & " " & I: Next I
  Console.WriteLine "half" & L
  L = ""
  For F = "0.25" To "1" Step "0.25": L = L & " " & F: Next F
  Console.WriteLine "Single" & L
  L = ""
  For C = "0.00005" To "0.0002" Step "0.0001": L = L & " " & C: Next C
  Console.WriteLine "Currency" & L
  L = ""
  For Dt = "2000-01-01" To "2000-01-02": L = L & " " & Dt: Next Dt
  Console.WriteLine "Date" & L
  L = ""
  For Dt = "1" To "2": L = L & " " & CDbl(Dt): Next Dt
  Console.WriteLine "days" & L
  L = ""
  For B = "1" To "3": L = L & " " & B: Next B
  Console.WriteLine "Byte" & L & " " & B
  On Error Resume Next
  L = ""
  For I = "abc" To 3: L = L & " " & I: Next I
  Console.WriteLine "abc" & L & " error " & Err.Number: Err.Clear
  For I = 1 To "1e30": L = L & " " & I: Next I
  Console.WriteLine "1e30" & L & " error " & Err.Number: Err.Clear
  For B = 1 To "300": L = L & " " & B: Next B
  Console.WriteLine "300" & L & " error " & Err.Number: Err.Clear
End Sub
