' Linux's version (Linux has no kernel32's GetModuleHandleW): the program's own image is found through libc as in
' peek-image (getauxval(AT_PHDR), then dladdr's dli_fbase). Its ELF header is mapped read-only, so writing there
' is error 5 and it is unchanged (127); shown, as 5127 is no 8-bit exit code.
Declare Function AuxValue Lib "libc.so.6" Alias "getauxval" (ByVal Kind As LongPtr) As LongPtr
Declare Function FindObject Lib "libc.so.6" Alias "dladdr" (ByVal Address As LongPtr, ByRef Info As LongPtr) As Long
Function ImageStart() As LongPtr
  On Error Resume Next
  Dim Info(3) As LongPtr
  If FindObject(AuxValue(3), Info(0)) <> 0 Then ImageStart = Info(1)
End Function
Sub Main()
  On Error Resume Next
  Dim B As LongPtr
  Dim Number As Long
  B = ImageStart()
  PokeByte B, 1
  Number = Err.Number
  Console.Show
  Console.WriteLine CStr(Number) & " " & CStr(PeekByte(B))
End Sub
