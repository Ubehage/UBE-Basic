Attribute VB_Name = "Program"
Option Explicit

Private Declare Sub CopyL Lib "kernel32" Alias "RtlMoveMemory" (Dst As Long, Src As Long, ByVal Length As LongPtr)
Private Declare Sub CopyD Lib "kernel32" Alias "RtlMoveMemory" (Dst As Double, Src As Double, ByVal Length As LongPtr)
Private Declare Sub CopyI Lib "kernel32" Alias "RtlMoveMemory" (Dst As Integer, Src As Integer, ByVal Length As LongPtr)

'A String for a ByRef number parameter of a DLL goes as a converted copy; so does a number for another number type.
Sub Main()
  Dim DL As Long, DD As Double, DI As Integer, S As String
  Console.Show
  S = "12"
  CopyL DL, "9", 4
  Console.WriteLine "L " & CStr(DL)
  CopyL DL, S & "3", 4
  Console.WriteLine "L " & CStr(DL)
  CopyL DL, (S), 4
  Console.WriteLine "L " & CStr(DL) & " S " & S
  CopyD DD, "2.5", 8
  Console.WriteLine "D " & CStr(DD)
  CopyD DD, 5, 8
  Console.WriteLine "D " & CStr(DD)
  On Error Resume Next
  CopyI DI, "70000", 2
  Console.WriteLine "I " & CStr(Err.Number) & " " & CStr(DI)
End Sub
