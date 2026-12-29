' Linux's version: StrConv with vbFromUnicode makes the PC's ANSI bytes (Windows-1252 on Linux, LANGUAGE.md "Linux"),
' packed two to a character and ending in a 0, for a C function that takes bytes; vbUnicode reads them back. libc's
' strlen counts them (lstrlenA's place). Linux's C library has no upper case for Windows-1252 bytes (the locale is
' UTF-8), so memmove writes the bytes of the upper-case text into the variable's own characters in place
' (CharUpperA's place), which StrConv then reads back. readlink of /proc/self/exe fills a buffer made with
' String$(130, 0) with the program's path as bytes (GetModuleFileNameA's place). Omega is O, the euro sign 128,
' Zhe ? (as on Windows with code page 1252, and VB6); the built-in constants; other conversions error 5.
Option Explicit
Private Declare Function strlen Lib "libc.so.6" (ByVal Text As String) As Long
Private Declare Function WriteBytes Lib "libc.so.6" Alias "memmove" (ByVal Text As String, ByVal Bytes As String, ByVal Count As LongPtr) As LongPtr
Private Declare Function ReadLink Lib "libc.so.6" Alias "readlink" (ByVal Path As String, ByVal Buffer As String, ByVal Size As LongPtr) As LongPtr

Sub Main()
  On Error Resume Next
  Console.Show
  Dim S As String
  Dim A As String
  Dim Buffer As String
  Dim N As Long
  S = ChrW$(198) & "r" & ChrW$(248) & " og " & ChrW$(338) & "uvre"
  A = StrConv(S, vbFromUnicode)
  Console.WriteLine "ansi len" & Str$(strlen(A)) & ", chars" & Str$(Len(A)) & ", back [" & StrConv(A, vbUnicode) & "]"
  A = StrConv("abcd", vbFromUnicode)
  Console.WriteLine "even" & Str$(strlen(A)) & Str$(Len(A)) & " [" & StrConv(A, vbUnicode) & "]"
  A = StrConv(S, vbFromUnicode)
  Call WriteBytes(A, StrConv(ChrW$(198) & "R" & ChrW$(216) & " OG " & ChrW$(338) & "UVRE", vbFromUnicode), 12)
  Console.WriteLine "upper [" & StrConv(A, vbUnicode) & "]"
  Console.WriteLine "lacking [" & StrConv(StrConv(ChrW$(937) & "x", vbFromUnicode), vbUnicode) & "]"
  'VB6 (measured 2026-12-11): the bytes 79 120 128 63, LenB 4.
  A = StrConv(ChrW$(937) & "x" & ChrW$(8364) & ChrW$(1046), vbFromUnicode)
  Console.WriteLine "bytes" & Str$(AscW(Mid$(A, 1, 1)) And 255) & Str$(AscW(Mid$(A, 1, 1)) \ 256) & Str$(AscW(Mid$(A, 2, 1)) And 255) & Str$(AscW(Mid$(A, 2, 1)) \ 256)
  Buffer = String$(130, 0)
  N = ReadLink(StrConv("/proc/self/exe", vbFromUnicode), Buffer, 260)
  Console.WriteLine "name " & (Right$(Left$(StrConv(Buffer, vbUnicode), N), 8) = "/program")
  Console.WriteLine "empty [" & StrConv("", vbFromUnicode) & "]" & Str$(vbUpperCase) & Str$(vbWide) & Str$(vbNarrow) & Str$(vbUnicode) & Str$(vbFromUnicode)
  A = StrConv(S, vbUpperCase)
  Console.WriteLine "upper case err" & Str$(Err.Number)
End Sub
