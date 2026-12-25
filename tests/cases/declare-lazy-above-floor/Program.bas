'Declares a function of kernel32 that came after Windows Vista, the oldest Windows a made program loads on
'(GetCurrentThreadStackLimits, Windows 8): it is found at its first call, so the program loads on Windows Vista and 7
'too, where the call gives error 453. Writes whether the limits came back and Err.Number.
Option Explicit

Private Declare PtrSafe Sub GetCurrentThreadStackLimits Lib "kernel32" (ByRef Low As LongPtr, ByRef High As LongPtr)

Sub Main()
  Dim Low As LongPtr
  Dim High As LongPtr

  Console.Show
  On Error Resume Next
  GetCurrentThreadStackLimits Low, High
  Console.WriteLine "limits " & CStr(High > Low) & " " & CStr(Err.Number)
End Sub
