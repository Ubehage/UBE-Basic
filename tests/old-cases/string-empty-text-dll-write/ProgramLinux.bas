Attribute VB_Name = "Program"
Option Explicit

Private Declare Function Fill Lib "libc.so.6" Alias "memset" (ByVal Dst As String, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function FillAny Lib "libc.so.6" Alias "memset" (ByVal Dst As Any, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function FillAt Lib "libc.so.6" Alias "memset" (ByVal Dst As LongPtr, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function FillEach Lib "libc.so.6" Alias "memset" (ParamArray Args() As Variant) As LongPtr
Private Declare Function Bytes Lib "libc.so.6" Alias "strlen" (ByVal Text As String) As LongPtr
Private Declare Function Given Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As String, ByVal Length As LongPtr) As LongPtr

'Writes what a new "" reads: the bytes before a 0 for a DLL, its first unit and length word, and Len.
Sub Check(ByVal What As String)
  Dim U As String
  U = ""
  Console.WriteLine What & ": DLL " & CStr(Bytes(U)) & ", literal " & CStr(Bytes("")) & ", first " & _
    CStr(PeekInteger(StrPtr(U))) & ", length " & CStr(PeekLongLong(StrPtr(U) - 8)) & ", Len " & CStr(Len(U))
End Sub

'A DLL that writes past the end of an empty String (6 bytes of "x", where only its 0 is) damages no other String:
'given ByVal, ByVal As Any or in a ParamArray it gets an empty text of the call's own; given ByRef, its variable
'holds one during the call and the shared one again after it; given its address as a number, the shared text is
'made whole again after the call.
Sub Main()
  Dim S As String, P As LongPtr
  Console.Show
  Check "start"
  S = ""
  Call Fill(S, 120, 6)
  Check "ByVal"
  Console.WriteLine "S [" & S & "] " & CStr(StrPtr(S) = StrPtr(""))
  Call FillAny(S, 120, 6)
  Check "ByVal As Any"
  Call Fill("", 120, 6)
  Check "ByVal literal"
  Call FillEach(S, 120, 6)
  Check "ParamArray"
  Call Given(VarPtr(P), S, 8)
  Console.WriteLine "ByRef: the DLL got its own " & CStr((P <> 0) And (P <> StrPtr(""))) & ", S after " & CStr(StrPtr(S) = StrPtr(""))
  Call FillAt(StrPtr(S), 120, 6)
  Check "as a number"
  Call Fill(S, 0, 2)
  Check "terminator only"
End Sub
