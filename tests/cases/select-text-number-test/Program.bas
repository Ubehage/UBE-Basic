Option Explicit

Private Sub W(ByVal T As String)
  Console.WriteLine T & " err " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim I As Integer, L As Long, D As Double, C As Currency, Dt As Date, B As Boolean, S2 As String
  Dim Sg As Single, By As Byte, X As Long, Y As Long, Q As Long128
  On Error Resume Next
  L = 2
  Select Case L: Case "2.4": W "L2 2.4 match": Case Else: W "L2 2.4 else": End Select
  S2 = "2.4"
  Select Case L: Case S2: W "L2 S2 match": Case Else: W "L2 S2 else": End Select
  L = 3
  Select Case L: Case "2.5": W "L3 2.5 match": Case Else: W "L3 2.5 else": End Select
  I = 2
  Select Case I: Case "2.4": W "I2 2.4 match": Case Else: W "I2 2.4 else": End Select
  Select Case I: Case "40000": W "I2 40000 match": Case Else: W "I2 40000 else": End Select
  By = 2
  Select Case By: Case "-1": W "By -1 match": Case Else: W "By -1 else": End Select
  D = 2.5
  Select Case D: Case "2.5": W "D 2.5 match": Case Else: W "D 2.5 else": End Select
  Sg = 0.1
  Select Case Sg: Case "0.1": W "Sg 0.1 match": Case Else: W "Sg 0.1 else": End Select
  C = 0
  Select Case C: Case "0.00004": W "C 0.00004 match": Case Else: W "C 0.00004 else": End Select
  Dt = #1/2/2000#
  Select Case Dt: Case "2000-01-02": W "Dt iso match": Case Else: W "Dt iso else": End Select
  Select Case Dt: Case "36527": W "Dt 36527 match": Case Else: W "Dt 36527 else": End Select
  B = True
  Select Case B: Case "True": W "B True match": Case Else: W "B True else": End Select
  Select Case B: Case "5": W "B 5 match": Case Else: W "B 5 else": End Select
  X = 1: Y = 1
  Select Case (X = Y): Case "True": W "cmp True match": Case Else: W "cmp True else": End Select
  Select Case True: Case "-1": W "lit -1 match": Case Else: W "lit -1 else": End Select
  Q = 100000000000000000000
  Select Case Q: Case "1e20": W "Q 1e20 match": Case Else: W "Q 1e20 else": End Select
  L = 7
  Select Case L: Case "5" To "20": W "L7 5 To 20 match": Case Else: W "L7 5 To 20 else": End Select
  Select Case L: Case Is > "10": W "L7 Is > 10 match": Case Else: W "L7 Is > 10 else": End Select
  Select Case L: Case "1", "7": W "L7 list match": Case Else: W "L7 list else": End Select
  L = 2
  Select Case L: Case "abc": W "L abc match": Case 2: W "L abc then 2": Case Else: W "L abc else": End Select
  Select Case L: Case "abc", 2: W "L abc,2 match": Case Else: W "L abc,2 else": End Select
  Select Case L: Case "1e30": W "L 1e30 match": Case 2: W "L 1e30 then 2": Case Else: W "L 1e30 else": End Select
  Select Case L: Case "": W "L empty match": Case Else: W "L empty else": End Select
  Select Case L: Case "x" To 5: W "L bad low match": Case Else: W "L bad low else": End Select
End Sub
