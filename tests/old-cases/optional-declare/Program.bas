Private Declare Function GetModuleHandleW Lib "kernel32" (Optional ByVal Name As LongPtr = 0) As LongPtr
Sub Main()
  Console.Show
  Console.WriteLine (GetModuleHandleW() <> 0) & " " & (GetModuleHandleW = GetModuleHandleW(0))
End Sub
