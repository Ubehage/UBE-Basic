Attribute VB_Name = "Program"
Option Explicit

'A DLL that gets a whole String array and one of its elements in the same call (`F D, D(1)`, either order) and
'replaces the array (empties it, or puts a SAFEARRAY of its own there) while it points the element at a text of its
'own (0.0.288). The element keeps the array locked through the call, as a ReDim in a callback would find it, so the
'DLL's array is refused: error 10, D keeps its block and its bounds, the DLL's own array is given back, and the
'element gets the DLL's text. Nothing leaks: 100000 rounds of each kind with a 1000-character text and a DLL array of
'1000 Strings, for a module's array and a local one, in 32 MB (each kept text 2 KB, each DLL array 8 KB). msvcrt's
'sscanf is the DLL: "%p %p" writes the two addresses it reads into the array variable and the element's String.
'Exit 1 when every round gave error 10 and that result.

Private Declare Function ScanAS Lib "msvcrt" Alias "sscanf" (ByVal Text As LongPtr, ByVal Fmt As LongPtr, A() As String, S As String) As Long
Private Declare Function ScanSA Lib "msvcrt" Alias "sscanf" (ByVal Text As LongPtr, ByVal Fmt As LongPtr, S As String, A() As String) As Long
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr

Private Fmt() As Byte
Private Text() As Byte
Private W() As Integer
Private D() As String
Private Expected As String

'Puts T's characters into B as bytes, with a 0 after them.
Sub ToBytes(B() As Byte, ByVal T As String)
  Dim I As Long
  ReDim B(0 To Len(T))
  For I = 1 To Len(T)
    B(I - 1) = Asc(Mid$(T, I, 1))
  Next I
  B(Len(T)) = 0
End Sub

'Gives the address of a new SAFEARRAY of 1000 Strings (VT_BSTR, all null), as a DLL would make one.
Function DllArray() As LongPtr
  Dim B(0 To 1) As Long
  B(0) = 1000
  B(1) = 0
  DllArray = SafeArrayCreate(8, 1, B(0))
End Function

'Tells whether X still has its bounds 0 to 2, X(0) "a", X(2) "c" and X(1) the DLL's text.
Function Kept(X() As String) As Boolean
  Kept = ((LBound(X) = 0) And (UBound(X) = 2) And (X(0) = "a") And (X(2) = "c") And (X(1) = Expected))
End Function

'One round on the module's array (Order 0: array first, 1: element first; Replacement 0 empties it, else a DLL array).
Function OnModule(ByVal Order As Long, ByVal Replacement As Long) As Boolean
  Dim P As String
  On Error Resume Next
  ReDim D(0 To 2)
  D(0) = "a"
  D(1) = "old"
  D(2) = "c"
  P = "0"
  If (Replacement <> 0) Then P = Hex$(DllArray())
  If (Order = 0) Then
    Call ToBytes(Text, P & " " & Hex$(VarPtr(W(0))))
    Call ScanAS(VarPtr(Text(0)), VarPtr(Fmt(0)), D, D(1))
  Else
    Call ToBytes(Text, Hex$(VarPtr(W(0))) & " " & P)
    Call ScanSA(VarPtr(Text(0)), VarPtr(Fmt(0)), D(1), D)
  End If
  If (Err.Number <> 10) Then Exit Function
  Err.Clear
  OnModule = Kept(D)
End Function

'The same on a local array.
Function OnLocal(ByVal Order As Long, ByVal Replacement As Long) As Boolean
  Dim L() As String
  Dim P As String
  On Error Resume Next
  ReDim L(0 To 2)
  L(0) = "a"
  L(1) = "old"
  L(2) = "c"
  P = "0"
  If (Replacement <> 0) Then P = Hex$(DllArray())
  If (Order = 0) Then
    Call ToBytes(Text, P & " " & Hex$(VarPtr(W(0))))
    Call ScanAS(VarPtr(Text(0)), VarPtr(Fmt(0)), L, L(1))
  Else
    Call ToBytes(Text, Hex$(VarPtr(W(0))) & " " & P)
    Call ScanSA(VarPtr(Text(0)), VarPtr(Fmt(0)), L(1), L)
  End If
  If (Err.Number <> 10) Then Exit Function
  Err.Clear
  OnLocal = Kept(L)
End Function

Function Main() As Long
  Dim I As Long
  Dim K As Long
  ReDim W(0 To 1000)
  For I = 0 To 999
    W(I) = 65 + (I Mod 26)
  Next I
  W(1000) = 0
  Expected = String$(1000, " ")
  For I = 0 To 999
    Mid$(Expected, I + 1, 1) = ChrW$(W(I))
  Next I
  Call ToBytes(Fmt, "%p %p")
  Main = 1
  For K = 0 To 7
    For I = 1 To 100000
      If (K < 4) Then
        If Not OnModule(K Mod 2, K \ 2) Then Main = (10 + K)
      Else
        If Not OnLocal(K Mod 2, (K - 4) \ 2) Then Main = (10 + K)
      End If
      If (Main <> 1) Then Exit Function
    Next I
  Next K
End Function
