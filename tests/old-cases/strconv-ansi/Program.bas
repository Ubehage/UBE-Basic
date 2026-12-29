' StrConv (owner, 2026-12-11: Unicode to a DLL, and StrConv to convert): vbFromUnicode makes the PC's ANSI
' bytes for an "A" function, packed two to a character and ending in a 0; vbUnicode reads them back. Needs
' a Western code page (1252), as the test PC has: Omega is O, the euro sign 128, Zhe ? (VB6 the same).
Option Explicit
Private Declare Function lstrlenA Lib "kernel32" (ByVal Text As String) As Long
Private Declare Function CharUpperA Lib "user32" (ByVal Text As String) As LongPtr
Private Declare Function GetModuleFileNameA Lib "kernel32" (ByVal Module As LongPtr, ByVal Buffer As String, ByVal Size As Long) As Long

Sub Main()
  On Error Resume Next
  Console.Show
  Dim S As String
  Dim A As String
  Dim Buffer As String
  Dim N As Long
  S = "Ærø og Œuvre"
  A = StrConv(S, vbFromUnicode)
  Console.WriteLine "ansi len" & Str$(lstrlenA(A)) & ", chars" & Str$(Len(A)) & ", back [" & StrConv(A, vbUnicode) & "]"
  A = StrConv("abcd", vbFromUnicode)
  Console.WriteLine "even" & Str$(lstrlenA(A)) & Str$(Len(A)) & " [" & StrConv(A, vbUnicode) & "]"
  A = StrConv(S, vbFromUnicode)
  Call CharUpperA(A)
  Console.WriteLine "upper [" & StrConv(A, vbUnicode) & "]"
  Console.WriteLine "lacking [" & StrConv(StrConv(ChrW$(937) & "x", vbFromUnicode), vbUnicode) & "]"
  'VB6 (measured 2026-12-11): the bytes 79 120 128 63, LenB 4.
  A = StrConv(ChrW$(937) & "x" & ChrW$(8364) & ChrW$(1046), vbFromUnicode)
  Console.WriteLine "bytes" & Str$(AscW(Mid$(A, 1, 1)) And 255) & Str$(AscW(Mid$(A, 1, 1)) \ 256) & Str$(AscW(Mid$(A, 2, 1)) And 255) & Str$(AscW(Mid$(A, 2, 1)) \ 256)
  Buffer = String$(130, 0)
  N = GetModuleFileNameA(0, Buffer, 260)
  Console.WriteLine "name " & (Right$(Left$(StrConv(Buffer, vbUnicode), N), 12) = "\program.exe")
  Console.WriteLine "empty [" & StrConv("", vbFromUnicode) & "]" & Str$(vbUpperCase) & Str$(vbWide) & Str$(vbNarrow) & Str$(vbUnicode) & Str$(vbFromUnicode)
  A = StrConv(S, vbUpperCase)
  Console.WriteLine "upper case err" & Str$(Err.Number)
End Sub
