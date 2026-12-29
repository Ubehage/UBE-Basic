Attribute VB_Name = "Program"
Option Explicit

Private Declare Function FillBytes Lib "libc.so.6" Alias "memset" (ByVal Dst As String, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr

'Writes whether a String that was set to "" still reads as an empty text: Len 0, equal to "", its first unit the
'terminating 0 and its length 0.
Sub Check(ByVal What As String)
  Dim U As String
  U = ""
  Console.WriteLine What & " " & CStr(Len(U)) & " " & CStr(U = "") & " " & CStr(PeekInteger(StrPtr(U))) & " " & CStr(PeekLongLong(StrPtr(U) - 8))
End Sub

'Adds to a String passed by reference.
Sub Grow(X As String)
  X = (X & "a")
End Sub

'Every "" shares one empty text; nothing done to one empty String may change what another reads: a DLL writing the
'terminator of one given ByVal, a Mid statement on one (error 5, as VB6), and adding to one.
Sub Main()
  Dim S As String
  Dim T As String

  Console.Show
  Check "start"
  T = ""
  Call FillBytes(T, 0, 2)
  Check "DLL wrote the terminator"
  Call FillBytes("", 0, 2)
  Check "DLL wrote the terminator of a literal"
  On Error Resume Next
  S = ""
  Mid$(S, 1) = ""
  Console.WriteLine "Mid stmt on empty err " & CStr(Err.Number) & " [" & S & "]"
  Err.Clear
  S = ""
  Mid$(S, 1) = "x"
  Console.WriteLine "Mid stmt x on empty err " & CStr(Err.Number) & " [" & S & "]"
  Err.Clear
  On Error GoTo 0
  Check "Mid statements"
  S = ""
  Grow S
  S = (S & "bc")
  Console.WriteLine "grown [" & S & "]"
  Check "grown"
End Sub
