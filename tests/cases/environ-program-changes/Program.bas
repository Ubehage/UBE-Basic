' Environ sees every change the program makes to its own environment through a Declare, at once: a new variable,
' its value overwritten (shorter and longer), a variable it started with overwritten, and a variable removed. By
' name and by number (Count: the number of variables Environ(N) gives).
Option Explicit
Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal Name As LongPtr, ByVal Value As LongPtr) As Long

Private Function Count() As Long
  Do While (Environ(Count + 1) <> "")
    Count = Count + 1
  Loop
End Function

'Returns Environ(N) for the variable whose text starts with Name and "=", "none" when none does.
Private Function ByNumber(ByVal Name As String) As String
  Dim N As Long
  ByNumber = "none"
  For N = 1 To Count()
    If (Left$(Environ(N), (Len(Name) + 1)) = (Name & "=")) Then ByNumber = Environ(N)
  Next N
End Function

Private Sub SetVariable(ByVal Name As String, ByVal Value As String)
  Call SetEnvironmentVariableW(StrPtr(Name), StrPtr(Value))
End Sub

Sub Main()
  Console.Show
  Dim N As Long
  N = Count()
  SetVariable "UBE_A", "one"
  Console.WriteLine "set [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
  SetVariable "UBE_A", "two"
  Console.WriteLine "overwrite [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
  SetVariable "UBE_A", "three and more"
  Console.WriteLine "longer [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
  SetVariable "UBE_A", "4"
  Console.WriteLine "shorter [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
  SetVariable "PATH", "/x"
  Console.WriteLine "existing [" & Environ("PATH") & "] " & CStr(Count() - N)
  Call SetEnvironmentVariableW(StrPtr("UBE_A"), 0)
  Console.WriteLine "unset [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
End Sub
