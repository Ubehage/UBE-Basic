' Linux's version: a Declare that gives a String reads the UTF-16 text at the address the DLL returns and copies it.
' Linux has no GetCommandLineW and its C library no UTF-16 text of its own (wchar_t is 32 bits), so the program puts
' its own name (readlink of /proc/self/exe, Linux's GetModuleFileName) into memory the C library owns: wcsdup copies
' the UTF-16 text (ended by two 0 units, which hold a 32-bit 0) into a block of its own. memcpy with a length of 0
' returns its first argument, so declared As String it gives that block's text, copied by UBE. The block is then
' freed and overwritten: the String is the program's own copy, the DLL's memory was left alone.
Option Explicit
Private Declare Function ReadLink Lib "libc.so.6" Alias "readlink" (ByVal Path As String, ByVal Buffer As String, ByVal Size As LongPtr) As LongPtr
Private Declare Function WcsDup Lib "libc.so.6" Alias "wcsdup" (ByVal Text As String) As LongPtr
Private Declare Function TextAt Lib "libc.so.6" Alias "memcpy" (ByVal Address As LongPtr, ByVal Source As LongPtr, ByVal Bytes As LongPtr) As String
Private Declare Sub FillBlock Lib "libc.so.6" Alias "memset" (ByVal Address As LongPtr, ByVal Value As Long, ByVal Bytes As LongPtr)
Private Declare Sub FreeBlock Lib "libc.so.6" Alias "free" (ByVal Address As LongPtr)
Sub Main()
  Dim C As String, Buffer As String, Name As String, N As Long, Block As LongPtr
  Console.Show
  Buffer = String$(260, 0)
  N = ReadLink(StrConv("/proc/self/exe", vbFromUnicode), Buffer, 260)
  Name = Left$(StrConv(Buffer, vbUnicode), N)
  Block = WcsDup(Name & ChrW$(0) & ChrW$(0))
  C = TextAt(Block, Block, 0)
  FillBlock Block, 65, (Len(Name) * 2)
  FreeBlock Block
  Console.WriteLine CStr(Len(C) > 4) & " " & CStr(InStr(C, "/program") > 0) & " " & CStr(C = Name)
End Sub
