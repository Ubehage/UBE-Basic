Private Declare Function GetTickCount Lib "kernel32" () As Long

Sub Main()
  Dim P As LongPtr
  P = AddressOf GetTickCount
End Sub
