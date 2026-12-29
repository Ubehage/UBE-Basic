' Linux's version: setenv and unsetenv in SetEnvironmentVariableW's place (names and values as bytes, StrConv), then
' putenv, which puts the program's own text (Buf, "UBE_B=xx" and a 0) in the environment as it is: a change the
' program then makes in that text at the same address (yy, y, yyz) is the variable's new value, as libc's getenv sees
' it, and Environ must see it too; unsetenv removes it.
Option Explicit
Private Declare Function setenv Lib "libc.so.6" (ByVal Name As String, ByVal Value As String, ByVal Overwrite As Long) As Long
Private Declare Function unsetenv Lib "libc.so.6" (ByVal Name As String) As Long
Private Declare Function putenv Lib "libc.so.6" (ByVal Text As LongPtr) As Long
Private Buf(20) As Byte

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
  Call setenv(StrConv(Name, vbFromUnicode), StrConv(Value, vbFromUnicode), 1)
End Sub

Sub Main()
  Console.Show
  Dim N As Long
  Dim I As Long
  Dim T As String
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
  Call unsetenv(StrConv("UBE_A", vbFromUnicode))
  Console.WriteLine "unset [" & Environ("UBE_A") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_A")
  T = "UBE_B=xx"
  For I = 1 To Len(T)
    Buf(I - 1) = Asc(Mid$(T, I, 1))
  Next I
  Call putenv(VarPtr(Buf(0)))
  Console.WriteLine "putenv [" & Environ("UBE_B") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_B")
  Buf(7) = Asc("y")
  Buf(6) = Asc("y")
  Console.WriteLine "putenv changed [" & Environ("UBE_B") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_B")
  Buf(7) = 0
  Console.WriteLine "putenv shorter [" & Environ("UBE_B") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_B")
  Buf(7) = Asc("y")
  Buf(8) = Asc("z")
  Console.WriteLine "putenv longer [" & Environ("UBE_B") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_B")
  Call unsetenv(StrConv("UBE_B", vbFromUnicode))
  Console.WriteLine "putenv removed [" & Environ("UBE_B") & "] " & CStr(Count() - N) & " " & ByNumber("UBE_B")
End Sub
