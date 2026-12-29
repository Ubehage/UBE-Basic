'A Declare that gives a Variant (0.0.274), Linux's version: the DLL fills a 24-byte Variant that UBE provides (on
'Linux, as SysV passes a 24-byte result, its address is the hidden first argument). libc's memcpy, declared with
'only its source and length and As Variant, copies the OLE VARIANT the program builds into it (memcpy's destination
'is the hidden argument), in oleaut32's VariantCopy's place: every number kind comes through as its value (a Long's
'4 bytes with their sign, a Single widened), OLE's other kinds as the smallest type that holds them, Empty, Null and
'Date as they are; a kind that holds an address (an error value, a ByRef) or an unknown kind is error 13 with the
'target kept. Linux has no OLE and no BSTR (LANGUAGE.md, 0.0.277): a String kind there is error 13 with the target
'kept, the null one, a short one, one with a 0 inside, an odd length and a long one alike. A Variant result that
'succeeds keeps Err. getpid, which never writes the hidden argument, declared As Variant or without As, gives Empty
'(GetTickCount's place).
Option Explicit

Private Declare Function VariantCopyV Lib "libc.so.6" Alias "memcpy" (ByVal Source As LongPtr, ByVal Bytes As LongPtr) As Variant
Private Declare Function GetPidV Lib "libc.so.6" Alias "getpid" () As Variant
Private Declare Function NoType Lib "libc.so.6" Alias "getpid" ()

Private B(23) As Byte

'Builds the OLE VARIANT in B: its kind, then Low at byte 8 (with Head's bytes 2 to 7 for a DECIMAL).
Sub Build(ByVal Kind As Long, ByVal Low As LongLong, Optional ByVal Head As Long = 0, Optional ByVal Scale As Long = 0)
  PokeLong VarPtr(B(0)), Kind
  PokeByte (VarPtr(B(0)) + 2), Scale
  PokeLong (VarPtr(B(0)) + 4), Head
  PokeLongLong (VarPtr(B(0)) + 8), Low
  PokeLongLong (VarPtr(B(0)) + 16), -1
End Sub

'Writes what the copy gives for the VARIANT in B: its VarType and value, or the error.
Sub Copy(ByVal Label As String)
  Dim V As Variant

  On Error Resume Next
  V = "kept"
  V = VariantCopyV(VarPtr(B(0)), 24)
  If (Err.Number <> 0) Then
    Console.WriteLine Label & ": err " & CStr(Err.Number) & ", " & CStr(V)
  ElseIf IsNull(V) Then
    Console.WriteLine Label & ": 1 Null"
  Else
    Console.WriteLine Label & ": " & CStr(VarType(V)) & " " & CStr(V)
  End If
End Sub

Sub Main()
  Dim V As Variant
  Dim Text As String

  Console.Show
  Build 2, &H7777FFFB: Copy "I2 -5"
  Build 3, 4294967291#: Copy "I4 -5"
  Build 4, 3223322624#: Copy "R4 -2.5"
  Build 5, 4609434218613702656: Copy "R8 1.5"
  Build 6, 12345: Copy "CY 1.2345"
  Build 11, &HFFFF&: Copy "BOOL true"
  Build 11, 0: Copy "BOOL false"
  Build 17, &H1FF: Copy "UI1 255"
  Build 16, &HFB: Copy "I1 -5"
  Build 18, &HFFFF&: Copy "UI2 65535"
  Build 19, 4294967295#: Copy "UI4 4294967295"
  Build 20, -5: Copy "I8 -5"
  Build 21, 5: Copy "UI8 5"
  Build 21, -1: Copy "UI8 max"
  Build 22, 4294967291#: Copy "INT -5"
  Build 23, 4294967291#: Copy "UINT 4294967291"
  Build 14, 0, 1, 2: PokeByte (VarPtr(B(0)) + 3), 128: Copy "DECIMAL -2^64/100"
  Build 0, 77: Copy "EMPTY"
  Build 1, 77: Copy "NULL"
  Build 7, 4676417635208921088: V = Empty
  On Error Resume Next
  V = VariantCopyV(VarPtr(B(0)), 24)
  Console.WriteLine "DATE 45000.5: " & CStr(VarType(V)) & " " & CStr(CDbl(V))
  On Error GoTo 0
  Build 10, 0: Copy "ERROR"
  'A String kind: Linux has no BSTR, so whatever the address, error 13 and the target kept.
  Build 8, 0: Copy "BSTR null"
  Text = "Hello"
  Build 8, StrPtr(Text): Copy "BSTR Hello"
  Text = "A" & ChrW$(0) & "B"
  Build 8, StrPtr(Text): Copy "BSTR with a 0"
  Text = "abc"
  Build 8, (StrPtr(Text) + 1): Copy "BSTR odd address"
  Text = String$(1000000, "x") & "end"
  Build 8, StrPtr(Text): Copy "BSTR of 1000003"
  'A Variant result that succeeds keeps Err; one that fails sets it.
  On Error Resume Next
  Err.Number = 5
  Build 3, 4294967291#
  V = VariantCopyV(VarPtr(B(0)), 24)
  Console.WriteLine "I4, err kept: " & CStr(Err.Number) & " " & CStr(V)
  Err.Number = 5
  Build 8, StrPtr(Text)
  V = VariantCopyV(VarPtr(B(0)), 24)
  Console.WriteLine "BSTR after err 5: " & CStr(Err.Number) & " " & CStr(V)
  Err.Clear
  On Error GoTo 0
  Build 13, 0: Copy "UNKNOWN null"
  Build &H4003&, VarPtr(B(0)): Copy "BYREF I4"
  V = GetPidV()
  Console.WriteLine "getpid as Variant: " & CStr(VarType(V))
  V = NoType()
  Console.WriteLine "no As: " & CStr(VarType(V))
End Sub
