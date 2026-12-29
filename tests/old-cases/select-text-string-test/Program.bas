Option Explicit

Private Sub W(ByVal T As String)
  Console.WriteLine T & " err " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim S As String, C As Currency, V As Variant, Z As Long, L As Long
  On Error Resume Next
  S = "12"
  Select Case S: Case 12: W "S12 12 match": Case Else: W "S12 12 else": End Select
  Select Case S: Case 5 To 20: W "S12 5 To 20 match": Case Else: W "S12 5 To 20 else": End Select
  Select Case S: Case Is < 5: W "S12 Is < 5 match": Case Else: W "S12 Is < 5 else": End Select
  Select Case S: Case 12.5: W "S12 12.5 match": Case Else: W "S12 12.5 else": End Select
  L = 6
  Select Case S: Case L * 2: W "S12 L * 2 match": Case Else: W "S12 L * 2 else": End Select
  S = "12.5"
  Select Case S: Case 12.5: W "S12.5 12.5 match": Case Else: W "S12.5 12.5 else": End Select
  S = "True"
  Select Case S: Case True: W "STrue True match": Case Else: W "STrue True else": End Select
  Select Case S: Case 1 = 1: W "STrue 1 = 1 match": Case Else: W "STrue 1 = 1 else": End Select
  S = "-1"
  Select Case S: Case True: W "S-1 True match": Case Else: W "S-1 True else": End Select
  S = "2000-01-02"
  Select Case S: Case #1/2/2000#: W "Siso date match": Case Else: W "Siso date else": End Select
  C = 1.5
  S = "1.5"
  Select Case S: Case C: W "S1.5 C match": Case Else: W "S1.5 C else": End Select
  S = "12": V = 12
  Select Case S: Case V: W "S12 V12 match": Case Else: W "S12 V12 else": End Select
  V = 5
  Select Case S: Case V To 20: W "S12 V5-20 match": Case Else: W "S12 V5-20 else": End Select
  Select Case S: Case "1", 12: W "S12 list match": Case Else: W "S12 list else": End Select
  S = "abc"
  Select Case S: Case 1 \ Z: W "Sabc div match": Case Else: W "Sabc div else": End Select
End Sub
