Option Explicit
'A Public Declare with As Any, called from the module Program (Linux's version: libc's memmove).
Public Declare Sub PublicCopy Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As Any, ByVal Length As LongPtr)
