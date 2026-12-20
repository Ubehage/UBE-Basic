Attribute VB_Name = "Program"
Option Explicit

Private Declare Function Echo Lib "msvcrt" Alias "memmove" (ByVal Dst As String, ByVal Src As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Sub CopyRef Lib "kernel32" Alias "RtlMoveMemory" (Dst As Any, Src As String, ByVal Length As LongPtr)

'The address a DLL is given for a String passed ByVal (memmove gives back its first argument; 0 bytes copied).
Function Given(ByVal S As String) As String
  If (Echo(S, 0, 0) = 0) Then Given = "0" Else Given = "address"
End Function

'"" goes to a DLL as an empty text (the address of a 0), vbNullString and a String never set as 0; ByRef, the
'variable holds 0 or the address of the empty text.
Sub Main()
  Dim S As String, T As String, P As LongPtr
  Console.Show
  Console.WriteLine "never set " & Given(S)
  T = ""
  Console.WriteLine "empty " & Given(T)
  Console.WriteLine "literal " & Given("")
  Console.WriteLine "vbNullString " & Given(vbNullString)
  Console.WriteLine "Left$ " & Given(Left$("abc", 0))
  P = -1
  CopyRef P, S, 8
  Console.WriteLine "byref never set " & CStr(P)
  P = 0
  CopyRef P, T, 8
  Console.WriteLine "byref empty " & CStr(P <> 0)
  Console.WriteLine "units " & CStr(PeekInteger(P)) & " length " & CStr(PeekLongLong(P - 8))
End Sub
