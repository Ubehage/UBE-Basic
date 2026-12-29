Option Explicit

'Linux's version: the C library's memset in RtlFillMemory's place (memset takes the fill byte before the length).
'A record of 100,004 bytes, over 64 KB, passed ByRef to a DLL (T26 made such records; memset fills it).
Private Type Big
  First As Long
  Bytes(99999) As Byte
End Type

Private Declare Sub FillBig Lib "libc.so.6" Alias "memset" (Destination As Big, ByVal Fill As Long, ByVal Length As LongPtr)

Function Main() As Long
  Dim B As Big
  Dim Local2 As Big
  Static Kept As Big

  FillBig B, 7, LenB(B)
  FillBig Kept, 9, LenB(Kept)
  Local2.First = 5
  If ((LenB(B) = 100004) And (B.First = &H7070707) And (B.Bytes(0) = 7) And (B.Bytes(99999) = 7)) Then Main = 1
  If ((Kept.Bytes(99999) = 9) And (Local2.First = 5) And (Local2.Bytes(99999) = 0)) Then Main = Main + 2
End Function
