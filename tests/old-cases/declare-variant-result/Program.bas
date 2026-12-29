'A Declare that gives a Variant (0.0.274): the DLL fills a 24-byte Variant that UBE provides. oleaut32's
'VariantCopy, declared so, copies an OLE VARIANT the program builds into it: every number kind comes through as its
'value (a Long's 4 bytes with their sign, a Single widened), OLE's other kinds as the smallest type that holds them,
'a String (an OLE BSTR, 0.0.277) as a copy of its text, all its characters, the BSTR freed; a kind that holds
'another address (an object, a ByRef, an error value) is error 13, the target kept.
Option Explicit

Private Declare Function VariantCopyV Lib "oleaut32" Alias "VariantCopy" (ByVal Source As LongPtr) As Variant
Private Declare Function GetTickCountV Lib "kernel32" Alias "GetTickCount" () As Variant
Private Declare Function NoType Lib "kernel32" Alias "GetTickCount" ()
Private Declare Function SysAllocStringLen Lib "oleaut32" (ByVal Text As String, ByVal Count As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal Text As LongPtr)
Private Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal Text As String, ByVal Count As Long) As LongPtr

Private B(23) As Byte

'Builds the OLE VARIANT in B: its kind, then Low at byte 8 (with Head's bytes 2 to 7 for a DECIMAL).
Sub Build(ByVal Kind As Long, ByVal Low As LongLong, Optional ByVal Head As Long = 0, Optional ByVal Scale As Long = 0)
  PokeLong VarPtr(B(0)), Kind
  PokeByte (VarPtr(B(0)) + 2), Scale
  PokeLong (VarPtr(B(0)) + 4), Head
  PokeLongLong (VarPtr(B(0)) + 8), Low
  PokeLongLong (VarPtr(B(0)) + 16), -1
End Sub

'Writes what VariantCopy gives for the VARIANT in B: its VarType and value, or the error.
Sub Copy(ByVal Label As String)
  Dim V As Variant

  On Error Resume Next
  V = "kept"
  V = VariantCopyV(VarPtr(B(0)))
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
  Dim Text As LongPtr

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
  V = VariantCopyV(VarPtr(B(0)))
  Console.WriteLine "DATE 45000.5: " & CStr(VarType(V)) & " " & CStr(CDbl(V))
  On Error GoTo 0
  Build 10, 0: Copy "ERROR"
  Build 8, 0: Copy "BSTR null"
  Text = SysAllocStringLen("Hello", 5)
  Build 8, Text: Copy "BSTR Hello"
  SysFreeString Text
  Text = SysAllocStringLen("A" & ChrW$(0) & "B", 3)
  Build 8, Text
  V = VariantCopyV(VarPtr(B(0)))
  Console.WriteLine "BSTR with a 0: " & CStr(VarType(V)) & " " & CStr(Len(V)) & " " & CStr(AscW(Mid$(V, 3, 1)))
  SysFreeString Text
  On Error Resume Next
  Err.Number = 5
  Text = SysAllocStringLen("Kept", 4)
  Build 8, Text
  V = VariantCopyV(VarPtr(B(0)))
  Console.WriteLine "BSTR, err kept: " & CStr(Err.Number) & " " & CStr(V)
  SysFreeString Text
  Err.Clear
  On Error GoTo 0
  'Three bytes ("a", 0, "b" of the UTF-16 "abc"): the odd last byte is a last character of its own.
  Text = SysAllocStringByteLen("abc", 3)
  Build 8, Text
  V = VariantCopyV(VarPtr(B(0)))
  Console.WriteLine "BSTR of 3 bytes: " & CStr(Len(V)) & " " & CStr(AscW(Mid$(V, 1, 1))) & " " & CStr(AscW(Mid$(V, 2, 1)))
  SysFreeString Text
  Text = SysAllocStringLen(String$(1000000, "x") & "end", 1000003)
  Build 8, Text
  V = VariantCopyV(VarPtr(B(0)))
  Console.WriteLine "BSTR of 1000003: " & CStr(Len(V)) & " " & Right$(V, 4) & " " & CStr(InStr(V, "e"))
  SysFreeString Text
  Build 13, 0: Copy "UNKNOWN null"
  Build &H4003&, VarPtr(B(0)): Copy "BYREF I4"
  V = GetTickCountV()
  Console.WriteLine "GetTickCount as Variant: " & CStr(VarType(V))
  V = NoType()
  Console.WriteLine "no As: " & CStr(VarType(V))
End Sub
