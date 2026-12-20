Attribute VB_Name = "Program"
Option Explicit

Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal Name As String, ByVal Value As String) As Long
Private Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal Name As String, ByVal Buffer As String, ByVal Size As Long) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Sub SetLastError Lib "kernel32" (ByVal Code As Long)
Private Declare Function WritePrivateProfileStringW Lib "kernel32" (ByVal Section As String, ByVal Key As String, ByVal Value As String, ByVal File As String) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal Path As String) As Long

'Sets the variable UBEPROBE to Value and reads it back: its length and the last error (203: it is not there; 0
'before the call, as VB6 resets it).
Function Env(ByVal Value As String) As String
  Dim B As String, N As Long, E As Long
  Call SetEnvironmentVariableW("UBEPROBE", Value)
  B = String$(10, "x")
  SetLastError 0
  N = GetEnvironmentVariableW("UBEPROBE", B, 10)
  E = GetLastError()
  Env = "n " & CStr(N) & " lasterr " & CStr(E)
End Function

'Windows' functions tell "" from vbNullString as in VB6: SetEnvironmentVariable with "" keeps the variable with an
'empty value, with vbNullString deletes it; WritePrivateProfileString with "" writes K=, with vbNullString deletes
'the key.
Sub Main()
  Dim S As String, T As String, F As String, I As Integer, L As String
  Console.Show
  T = ""
  Console.WriteLine "env empty: " & Env("")
  Console.WriteLine "env null: " & Env(vbNullString)
  Console.WriteLine "env empty var: " & Env(T)
  Console.WriteLine "env never set var: " & Env(S)
  F = Environ$("TEMP") & "\ube-test-null-empty.ini"
  Call WritePrivateProfileStringW("S", "K", "v", F)
  Call WritePrivateProfileStringW("S", "J", "w", F)
  Call WritePrivateProfileStringW("S", "K", "", F)
  Call WritePrivateProfileStringW("S", "J", vbNullString, F)
  I = FreeFile
  Open F For Input As #I
  Do While Not EOF(I)
    Line Input #I, L
    Console.WriteLine "ini: " & L
  Loop
  Close #I
  'The file is not left behind.
  Call DeleteFileW(F)
End Sub
