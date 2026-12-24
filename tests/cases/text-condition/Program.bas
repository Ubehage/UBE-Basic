Option Explicit

Private Function Txt(ByVal T As String) As String
  Txt = T
End Function

Private Sub Test(ByVal T As String)
  On Error Resume Next
  If T Then Console.WriteLine "If """ & T & """ then" Else Console.WriteLine "If """ & T & """ else, error " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim S As String, N As Long
  Test "12": Test "0": Test "True": Test "false": Test " 1 ": Test "0.4": Test "-1": Test "&H0"
  Test "abc": Test "": Test "1e400": Test " True "
  S = "0"
  If False Then
    Console.WriteLine "no"
  ElseIf S Then
    Console.WriteLine "ElseIf 0 then"
  ElseIf "5" Then
    Console.WriteLine "ElseIf 5 then"
  End If
  If Txt("1") & "0" Then Console.WriteLine "joined then"
  If Left$("0x", 1) Then Console.WriteLine "no" Else Console.WriteLine "Left$ else"
  S = "3": N = 0
  Do While S
    N = N + 1: S = CStr(3 - N)
  Loop
  Console.WriteLine "Do While " & N
  S = "0": N = 0
  Do Until S
    N = N + 1: If N = 2 Then S = "True"
  Loop
  Console.WriteLine "Do Until " & N
  S = "2": N = 0
  Do
    N = N + 1: S = CStr(2 - N)
  Loop While S
  Console.WriteLine "Loop While " & N
  S = "0": N = 0
  Do
    N = N + 1: If N = 3 Then S = "-1"
  Loop Until S
  Console.WriteLine "Loop Until " & N
  S = "4": N = 0
  While S
    N = N + 1: S = CStr(4 - (2 * N))
  Wend
  Console.WriteLine "While " & N
  Console.WriteLine IIf("12", "a", "b") & IIf("0", "a", "b") & IIf("True", "a", "b")
  On Error Resume Next
  On Error Resume Next
  N = 0
  Do While "abc"
    N = N + 1: If N > 2 Then Exit Do
  Loop
  Console.WriteLine "Do While abc " & N & " error " & Err.Number: Err.Clear
  S = "x"
  Console.WriteLine IIf(S, "a", "b")
  Console.WriteLine "IIf x error " & Err.Number: Err.Clear
End Sub
