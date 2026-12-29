' Strings go to a DLL as Unicode (the owner's decision, 2026-12-11): a variable as its own characters, so
' the DLL can change them (CharUpperW) or fill a buffer (GetModuleFileNameW); "" as 0; an expression as a
' new String freed after the call.
Option Explicit
Private Declare Function lstrlenW Lib "kernel32" (ByVal Text As String) As Long
Private Declare Function CharUpperW Lib "user32" (ByVal Text As String) As LongPtr
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal Module As LongPtr, ByVal Buffer As String, ByVal Size As Long) As Long

Sub Main()
  Console.Show
  Dim S As String
  Dim Buffer As String
  Dim N As Long
  S = "Ærø og Œuvre"
  Console.WriteLine "len" & Str$(lstrlenW(S)) & Str$(lstrlenW("abc")) & Str$(lstrlenW("")) & Str$(lstrlenW(S & "!"))
  Call CharUpperW(S)
  Console.WriteLine "upper " & S
  Buffer = String$(260, 0)
  N = GetModuleFileNameW(0, Buffer, 260)
  Console.WriteLine "name ends with program.exe: " & (Right$(Left$(Buffer, N), 12) = "\program.exe") & ", length" & Str$(Len(Buffer))
End Sub
