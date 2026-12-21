' Linux's version (Linux has no kernel32's GetModuleHandleW): libc's dlopen with its name left out (0) gives the
' program itself, and its mode left out is RTLD_NOW (2; dlopen refuses a mode of 0, so the default must arrive).
Private Declare Function OpenSelf Lib "libc.so.6" Alias "dlopen" (Optional ByVal Name As LongPtr = 0, Optional ByVal Mode As Long = 2) As LongPtr
Sub Main()
  Console.Show
  Console.WriteLine (OpenSelf() <> 0) & " " & (OpenSelf = OpenSelf(0))
End Sub
