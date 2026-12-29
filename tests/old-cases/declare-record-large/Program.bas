Option Explicit

'A record of 100,004 bytes, over 64 KB, passed ByRef to a DLL (T26 made such records; RtlFillMemory fills it).
Private Type Big
  First As Long
  Bytes(99999) As Byte
End Type

Private Declare Sub RtlFillMemory Lib "kernel32" (Destination As Big, ByVal Length As LongPtr, ByVal Fill As Byte)

Function Main() As Long
  Dim B As Big
  Dim Local2 As Big
  Static Kept As Big

  RtlFillMemory B, LenB(B), 7
  RtlFillMemory Kept, LenB(Kept), 9
  Local2.First = 5
  If ((LenB(B) = 100004) And (B.First = &H7070707) And (B.Bytes(0) = 7) And (B.Bytes(99999) = 7)) Then Main = 1
  If ((Kept.Bytes(99999) = 9) And (Local2.First = 5) And (Local2.Bytes(99999) = 0)) Then Main = Main + 2
End Function
