' Linux's version (Linux has no kernel32's GetModuleHandleW): the program's own image is found through libc:
' getauxval(AT_PHDR = 3) gives where the system put the program's headers in memory, and dladdr of that address
' gives the start of the object holding it (its second field, dli_fbase), the program's own file in memory. An
' ELF file starts with 127 and "ELF" (69, 76, 70) where a Windows one starts with MZ; shown, as 127069 is no 8-bit
' exit code.
Declare Function AuxValue Lib "libc.so.6" Alias "getauxval" (ByVal Kind As LongPtr) As LongPtr
Declare Function FindObject Lib "libc.so.6" Alias "dladdr" (ByVal Address As LongPtr, ByRef Info As LongPtr) As Long
Function ImageStart() As LongPtr
  Dim Info(3) As LongPtr
  If FindObject(AuxValue(3), Info(0)) <> 0 Then ImageStart = Info(1)
End Function
Sub Main()
  Dim B As LongPtr
  B = ImageStart()
  Console.Show
  Console.WriteLine CStr(PeekByte(B)) & " " & CStr(PeekByte(B + 1)) & " " & CStr(PeekByte(B + 2)) & " " & CStr(PeekByte(B + 3))
End Sub
