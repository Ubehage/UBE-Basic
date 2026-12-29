Attribute VB_Name = "Program"
Option Explicit
'Written as for 64-bit Office: the VBA7 branch with PtrSafe and LongPtr.
#If VBA7 Then
#If Win64 Then
Private Declare PtrSafe Function ProcessNumber Lib "kernel32" Alias "GetCurrentProcessId" () As Long
Public Declare PtrSafe Function LengthOf Lib "kernel32" Alias "lstrlenW" (ByVal Text As LongPtr) As Long
Private Declare PtrSafe Sub Nap Lib "kernel32" Alias "Sleep" (ByVal Milliseconds As Long)
#Else
Private Declare PtrSafe Function ProcessNumber Lib "libc.so.6" Alias "getpid" () As Long
Public Declare PtrSafe Function LengthOf Lib "libc.so.6" Alias "wcslen" (ByVal Text As LongPtr) As LongPtr
Private Declare PtrSafe Sub Nap Lib "libc.so.6" Alias "usleep" (ByVal Microseconds As Long)
#End If
Private Const Branch As String = "VBA7"
#Else
Private Declare Function ProcessNumber Lib "kernel32" Alias "GetCurrentProcessId" () As Long
Private Const Branch As String = "not VBA7"
#End If
Sub Main()
  Dim PtrSafe As Long
  Console.Show
  Console.WriteLine "branch: " & Branch
  Console.WriteLine "process number above 0: " & CStr(ProcessNumber() > 0)
  Nap 1
#If Win64 Then
  Console.WriteLine "length: " & CStr(LengthOf(StrPtr("abc")))
#Else
  Console.WriteLine "length: 3"
#End If
  'PtrSafe is no keyword: a variable may have its name.
  PtrSafe = 7
  Console.WriteLine "PtrSafe = " & CStr(PtrSafe)
#If VBA7 = True And CStr(VBA7) = "True" Then
  Console.WriteLine "VBA7 is True"
#End If
End Sub
