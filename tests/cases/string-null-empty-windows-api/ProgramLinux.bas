Attribute VB_Name = "Program"
Option Explicit

'Linux's version: Linux's own functions tell "" from vbNullString as Windows' do, since a DLL gets "" as the address
'of a 0 and vbNullString (or a String never set) as 0. Linux has no SetEnvironmentVariableW and no profile files, and
'its environment functions take no null value, so the system's calls stand in, with Err.LastDllError as errno (set to
'0 before each call through __errno_location, as SetLastError 0 did): access("") finds no file (ENOENT, 2), access of
'a null name gets a bad address (EFAULT, 14); setenv with "" keeps the variable with an empty value (getenv gives an
'address, its text empty), unsetenv deletes it (getenv gives 0); write of "" writes its 0 (the two bytes of the UTF-16
'0), write of vbNullString gets EFAULT and writes nothing, so the file holds 2 bytes (lseek to its end).
Private Declare Function access Lib "libc.so.6" (ByVal Path As String, ByVal Mode As Long) As Long
Private Declare Function setenv Lib "libc.so.6" (ByVal Name As String, ByVal Value As String, ByVal Overwrite As Long) As Long
Private Declare Function unsetenv Lib "libc.so.6" (ByVal Name As String) As Long
Private Declare Function getenv Lib "libc.so.6" (ByVal Name As String) As LongPtr
Private Declare Function strlen Lib "libc.so.6" (ByVal Text As LongPtr) As LongPtr
Private Declare Function ErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Function creat Lib "libc.so.6" (ByVal Path As String, ByVal Mode As Long) As Long
Private Declare Function WriteBytes Lib "libc.so.6" Alias "write" (ByVal Handle As Long, ByVal Bytes As String, ByVal Count As LongPtr) As LongPtr
Private Declare Function CloseHandle Lib "libc.so.6" Alias "close" (ByVal Handle As Long) As Long
Private Declare Function SeekEnd Lib "libc.so.6" Alias "lseek" (ByVal Handle As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Private Declare Function unlink Lib "libc.so.6" (ByVal Path As String) As Long

'Sets errno to 0, as Windows' SetLastError 0.
Sub ClearErrno()
  PokeLong ErrnoPlace(), 0
End Sub

'access(Path, F_OK): its result and errno.
Function Probe(ByVal Path As String) As String
  Dim R As Long
  ClearErrno
  R = access(Path, 0)
  Probe = "r " & CStr(R) & " lasterr " & CStr(Err.LastDllError)
End Function

'Sets UBEPROBE to Value and reads it back: whether it is there, the length of its text and errno.
Function Env(ByVal Value As String) As String
  Dim P As LongPtr, N As LongPtr, E As Long
  Call setenv(StrConv("UBEPROBE", vbFromUnicode), Value, 1)
  ClearErrno
  P = getenv(StrConv("UBEPROBE", vbFromUnicode))
  E = Err.LastDllError
  If (P <> 0) Then N = strlen(P)
  Env = "there " & CStr(P <> 0) & " n " & CStr(N) & " lasterr " & CStr(E)
End Function

Sub Main()
  Dim S As String, T As String, F As String, H As Long, R As LongPtr, E As Long
  Console.Show
  T = ""
  Console.WriteLine "access empty: " & Probe("")
  Console.WriteLine "access null: " & Probe(vbNullString)
  Console.WriteLine "access empty var: " & Probe(T)
  Console.WriteLine "access never set var: " & Probe(S)
  Console.WriteLine "env empty: " & Env("")
  Console.WriteLine "env empty var: " & Env(T)
  Call unsetenv(StrConv("UBEPROBE", vbFromUnicode))
  Console.WriteLine "env deleted: there " & CStr(getenv(StrConv("UBEPROBE", vbFromUnicode)) <> 0)
  F = "ube-test-null-empty.bin"
  H = creat(StrConv(F, vbFromUnicode), 438)
  ClearErrno
  R = WriteBytes(H, "", 2)
  E = Err.LastDllError
  Console.WriteLine "write empty: " & CStr(R) & " lasterr " & CStr(E)
  ClearErrno
  R = WriteBytes(H, vbNullString, 2)
  E = Err.LastDllError
  Console.WriteLine "write null: " & CStr(R) & " lasterr " & CStr(E)
  ClearErrno
  R = WriteBytes(H, S, 2)
  E = Err.LastDllError
  Console.WriteLine "write never set var: " & CStr(R) & " lasterr " & CStr(E)
  Console.WriteLine "file: " & CStr(SeekEnd(H, 0, 2)) & " bytes"
  Call CloseHandle(H)
  'The file is not left behind.
  Call unlink(StrConv(F, vbFromUnicode))
End Sub
