Private Passed As Long

Function Main() As Long
  On Error Resume Next
  Dim L As Long, I As Integer, B As Byte, T As Boolean
  Dim S As String
  S = "2147483647": L = S: If L = 2147483647 Then Passed = Passed + 1
  L = 5: S = "2147483648": Err.Clear: L = S: If Err.Number = 6 And L = 5 Then Passed = Passed + 1
  S = "&HFFFFFFFF": L = S: If L = -1 Then Passed = Passed + 1
  S = "32768": I = 5: Err.Clear: I = S: If Err.Number = 6 And I = 5 Then Passed = Passed + 1
  S = "&H8000": I = S: If I = -32768 Then Passed = Passed + 1
  S = "255": B = S: If B = 255 Then Passed = Passed + 1
  S = "256": B = 1: Err.Clear: B = S: If Err.Number = 6 And B = 1 Then Passed = Passed + 1
  S = "-1": B = 1: Err.Clear: B = S: If Err.Number = 6 Then Passed = Passed + 1
  S = "254.5": B = S: If B = 254 Then Passed = Passed + 1
  S = "255.5": B = 1: Err.Clear: B = S: If Err.Number = 6 And B = 1 Then Passed = Passed + 1
  S = "True": T = False: T = S: If T Then Passed = Passed + 1
  S = " false ": T = True: T = S: If Not T Then Passed = Passed + 1
  S = "TRUE": T = S: If T = True Then Passed = Passed + 1
  S = "0": T = S: If T = False Then Passed = Passed + 1
  S = "2": T = S: If T = True Then Passed = Passed + 1
  S = "yes": T = False: Err.Clear: T = S: If Err.Number = 13 And T = False Then Passed = Passed + 1
  S = "Sand": Err.Clear: T = S: If Err.Number = 13 Then Passed = Passed + 1
  S = "": Err.Clear: T = S: If Err.Number = 13 Then Passed = Passed + 1
  Main = Passed
End Function
