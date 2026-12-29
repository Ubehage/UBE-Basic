Attribute VB_Name = "Module1"
' A Boolean stored into a Byte is 255 for True (VB6, measured 2026-12-13; the owner chose VB6's way), the number
' -1 is error 6; text with spaces around True into a Boolean is True (owner's choice; VB6: error 13). (0.0.138)
Option Explicit

Sub Main()
  Dim B As Byte
  Dim F As Boolean
  Dim I As Integer
  Dim T As Boolean
  Dim V As Variant
  Dim N As Long
  Console.Show
  On Error Resume Next
  T = True
  Err.Clear: B = 1: B = True: Console.WriteLine "B=True " & B & " " & Err.Number
  Err.Clear: B = 1: B = T: Console.WriteLine "B=T " & B & " " & Err.Number
  Err.Clear: B = 1: V = True: B = V: Console.WriteLine "B=VTrue " & B & " " & Err.Number
  Err.Clear: I = 1: I = True: Console.WriteLine "I=True " & I & " " & Err.Number
  Err.Clear: F = False: F = " TRUE ": Console.WriteLine "F=' TRUE ' " & F & " " & Err.Number
  Err.Clear: F = False: F = "TRUE ": Console.WriteLine "F='TRUE ' " & F & " " & Err.Number
  Err.Clear: F = False: F = " 1 ": Console.WriteLine "F=' 1 ' " & F & " " & Err.Number
  Err.Clear: F = False: V = " true": F = V: Console.WriteLine "F=V' true' " & F & " " & Err.Number
  Err.Clear: B = 1: B = CByte(T): Console.WriteLine "CByte(T) " & B & " " & Err.Number
  Err.Clear: I = 1: I = CInt(T): Console.WriteLine "CInt(T) " & I & " " & Err.Number
  Err.Clear: B = 9: B = 1 < 2: Console.WriteLine "B=1<2 " & B & " " & Err.Number
  Err.Clear: B = 9: B = Not 0: Console.WriteLine "B=Not 0 " & B & " " & Err.Number
  Err.Clear: B = 9: N = -1: B = N: Console.WriteLine "B=N(-1) " & B & " " & Err.Number
  Err.Clear: B = 9: B = False: Console.WriteLine "B=False " & B & " " & Err.Number
End Sub
