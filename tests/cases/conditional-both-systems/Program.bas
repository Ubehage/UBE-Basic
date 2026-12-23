'One module for both systems: each system's Declare of the same procedure, chosen by the target.
Option Explicit
#If Win64 Then
Private Declare Function ProcessNumber Lib "kernel32" Alias "GetCurrentProcessId" () As Long
#ElseIf Linux Then
Private Declare Function ProcessNumber Lib "libc.so.6" Alias "getpid" () As Long
#Else
This line is no VB, and neither system compiles it
#End If

Sub Main()
  Console.Show
  If ProcessNumber() > 0 Then Console.WriteLine "process number read"
#If Win64 And Not Linux Then
  Console.WriteLine "Windows"
#ElseIf Linux And Not Win64 Then
  Console.WriteLine "Linux"
#End If
#If Win32 Then
  Console.WriteLine "Win32 is " & CStr(Win32Value())
#Else
  Console.WriteLine "Win32 is 0"
#End If
#If UBE And Not Mac Then
  Console.WriteLine "UBE"
#End If
End Sub

Private Function Win32Value() As Long
  Win32Value = 1
End Function
