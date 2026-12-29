Attribute VB_Name = "Program"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As LongPtr, ByVal Length As LongPtr)

'A String, made new.
Function FS() As String
  FS = "hel" & "lo"
End Function

'The number of UTF-16 units at P up to a 0 (-1 for no address).
Function Units(ByVal P As LongPtr) As Long
  If (P = 0) Then
    Units = -1
    Exit Function
  End If
  Do While (PeekInteger(P + (Units * 2)) <> 0)
    Units = Units + 1
  Loop
End Function

'The first UTF-16 unit at P, read by the DLL.
Function First(ByVal P As LongPtr) As Integer
  Dim R As Integer
  CopyMemory R, P, 2
  First = R
End Function

'Writes z over the first unit at P.
Sub PutZ(ByVal P As LongPtr)
  PokeInteger P, 122
End Sub

'Counts the units at P, then raises error 5.
Function Boom(ByVal P As LongPtr) As Long
  Boom = Units(P)
  Err.Raise 5
End Function

Sub Main()
  Dim L As Long, S As String, R As Long
  Console.Show
  On Error Resume Next
  L = 41: S = "ab"
  Console.WriteLine "literal " & Units(StrPtr("abc")) & " " & First(StrPtr("abc"))
  Console.WriteLine "joined " & Units(StrPtr(S & "xyz")) & " " & First(StrPtr(S & "xyz"))
  Console.WriteLine "number " & Units(StrPtr(L)) & " " & First(StrPtr(L))
  Console.WriteLine "function " & Units(StrPtr(FS())) & " " & First(StrPtr(FS()))
  Console.WriteLine "double " & Units(StrPtr(2.5)) & " boolean " & Units(StrPtr(True)) & " empty " & Units(StrPtr(""))
  Console.WriteLine "parentheses " & Units(StrPtr((S))) & " " & First(StrPtr((S)))
  PutZ StrPtr("abc"): Console.WriteLine "literal after write " & "abc"
  PutZ StrPtr((S)): Console.WriteLine "copy written, S " & S
  PutZ StrPtr(S): Console.WriteLine "variable written, S " & S
  Console.WriteLine "nested " & Units(StrPtr(CStr(Units(StrPtr(S & "12345")))))
  Console.WriteLine "e " & Err.Number
  R = Boom(StrPtr(S & "q")): Console.WriteLine "raised " & Err.Number
End Sub
