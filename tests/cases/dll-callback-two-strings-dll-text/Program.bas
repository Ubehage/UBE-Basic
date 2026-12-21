Attribute VB_Name = "Program"
Option Explicit

'One DLL call holds two Strings G and H ByRef; the DLL points both at text of its own (no UBE length before it), then
'calls back. The callback still sees the program's Strings (300 characters each); after the call G and H are copies of
'the DLL's texts, not its memory, and the program's old Strings are given back: 100000 rounds in 32 MB. Exit 1 when all
'rounds were right.

Private Declare Function CallSS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, T As String) As LongPtr
Private Declare Sub PokePtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr)

Private G As String
Private H As String
Private Buf1(0 To 23) As Byte
Private Buf2(0 To 23) As Byte
Private Seen As String

Function DllText(Buf() As Byte, ByVal Low1 As Long, ByVal Low2 As Long) As LongPtr
  Buf(0) = 4
  Buf(8) = Low1
  Buf(10) = Low2
  DllText = VarPtr(Buf(8))
End Function

Sub Act(ByVal AtG As LongPtr, ByVal AtH As LongPtr)
  Call PokePtr(AtG, DllText(Buf1, 100, 108), 8)
  Call PokePtr(AtH, DllText(Buf2, 116, 119), 8)
  Seen = G & "," & H
End Sub

Function Main() As Long
  Dim I As Long
  Dim Bad As Long
  Dim Kept As Boolean
  For I = 1 To 100000
    G = String$(300, "g")
    H = String$(300, "h")
    Call CallSS(AddressOf Proc, 0, 1, G, H)
    If (G <> "dl") Then Bad = (Bad + 1)
    If (H <> "tw") Then Bad = (Bad + 1)
    If (StrPtr(G) = VarPtr(Buf1(8))) Then Bad = (Bad + 1)
    If (StrPtr(H) = VarPtr(Buf2(8))) Then Bad = (Bad + 1)
    If (Len(Seen) <> 601) Then Bad = (Bad + 1)
  Next I
  Buf1(8) = 120
  Buf2(8) = 120
  Kept = ((G = "dl") And (H = "tw"))
  If ((Bad = 0) And Kept) Then Main = 1
End Function

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Act WParam, LParam
  Proc = 1
End Function
