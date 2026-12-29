Option Explicit
'A Public Declare with As Any, called from the module Program.
Public Declare Sub PublicCopy Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As LongPtr)
