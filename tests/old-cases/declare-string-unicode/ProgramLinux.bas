' Linux's version: Strings go to a DLL as Unicode (UTF-16, a 0 after it; the owner's decision, 2026-12-11). Linux's C
' library has no UTF-16 functions (its wchar_t is 32 bits), so: memcmp in lstrlenW's place checks that the DLL sees
' exactly the text's UTF-16 units and the 0 after them; it gets the Strings straight from Main as the Windows version
' gives them to lstrlenW: the variable S, the literal "abc", "" (the address of a 0) and the expression S & "!" (a new
' String freed after the call). memmove in CharUpperW's place writes Linux's own upper case of the text (towupper,
' with the Unicode letters of the locale LANG names, set with setlocale) into the variable's own characters, which
' the variable then holds; readlink in GetModuleFileNameW's place fills a buffer made with String$(260, 0) with the
' program's path, as bytes (Linux's file names are bytes), read back with StrConv: it ends with "/program" and the
' buffer keeps its length.
Option Explicit
Private Declare Function SameUnits Lib "libc.so.6" Alias "memcmp" (ByVal Text As String, ByVal Units As LongPtr, ByVal Bytes As LongPtr) As Long
Private Declare Function WriteUnits Lib "libc.so.6" Alias "memmove" (ByVal Text As String, ByVal Units As String, ByVal Bytes As LongPtr) As LongPtr
Private Declare Function towupper Lib "libc.so.6" (ByVal Code As Long) As Long
Private Declare Function setlocale Lib "libc.so.6" (ByVal Category As Long, ByVal Name As String) As LongPtr
Private Declare Function ReadLink Lib "libc.so.6" Alias "readlink" (ByVal Path As String, ByVal Buffer As String, ByVal Size As LongPtr) As LongPtr

'Fills Units with the UTF-16 units of Expected, made from its character codes (not from the String the DLL gets, so
'a String passed in any other form differs), and a 0 unit after them. Returns the number of bytes to compare.
Function MakeUnits(Units() As Integer, ByVal Expected As String) As LongPtr
  Dim I As Long
  ReDim Units(0 To Len(Expected)) As Integer
  For I = 1 To Len(Expected)
    Units(I - 1) = AscW(Mid$(Expected, I, 1))
  Next I
  Units(Len(Expected)) = 0
  MakeUnits = ((Len(Expected) + 1) * 2)
End Function

Sub Main()
  Console.Show
  Dim S As String
  Dim U As String
  Dim Buffer As String
  Dim N As Long
  Dim I As Long
  Dim Bytes As LongPtr
  Dim T As String
  Dim A() As Integer
  Dim B() As Integer
  Dim C() As Integer
  Dim D() As Integer
  'towupper follows the C library's own locale, which a program sets from LANG (LC_CTYPE, 0) itself.
  Call setlocale(0, StrConv("", vbFromUnicode))
  S = ChrW$(198) & "r" & ChrW$(248) & " og " & ChrW$(338) & "uvre"
  T = "units"
  Bytes = MakeUnits(A, ChrW$(198) & "r" & ChrW$(248) & " og " & ChrW$(338) & "uvre")
  T = T & " " & CStr(SameUnits(S, VarPtr(A(0)), Bytes) = 0)
  Bytes = MakeUnits(B, "abc")
  T = T & " " & CStr(SameUnits("abc", VarPtr(B(0)), Bytes) = 0)
  Bytes = MakeUnits(C, "")
  T = T & " " & CStr(SameUnits("", VarPtr(C(0)), Bytes) = 0)
  Bytes = MakeUnits(D, ChrW$(198) & "r" & ChrW$(248) & " og " & ChrW$(338) & "uvre!")
  T = T & " " & CStr(SameUnits(S & "!", VarPtr(D(0)), Bytes) = 0)
  Console.WriteLine T
  For I = 1 To Len(S)
    U = U & ChrW$(towupper(AscW(Mid$(S, I, 1))))
  Next I
  Call WriteUnits(S, U, (Len(U) * 2))
  Console.WriteLine "upper " & S
  Buffer = String$(260, 0)
  N = ReadLink(StrConv("/proc/self/exe", vbFromUnicode), Buffer, 260)
  Console.WriteLine "name ends with /program: " & (Right$(Left$(StrConv(Buffer, vbUnicode), N), 8) = "/program") & ", length" & Str$(Len(Buffer))
End Sub
