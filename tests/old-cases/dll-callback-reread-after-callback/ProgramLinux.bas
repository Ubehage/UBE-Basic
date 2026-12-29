Attribute VB_Name = "Program"
Option Explicit

'A DLL that calls back and then reads its ByRef String again and changes its first character, as C code that
're-reads *s does (0.0.288). The callback first replaces the String (an assignment, a record copied over the record,
'a nested DLL call pointing it at text of its own) and makes a new String of the old size (H). The DLL works on a copy
'of its own for the whole call, so it never writes into text the callback freed: H stays whole, and the DLL's change
'wins (the place gets the DLL's copy, changed). A String variable, a dynamic array given whole, a record's member,
'the record copied over, and the nested call; then 2000 rounds of each. bsearch stands in for the DLL.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PokeUnit Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private G As String
Private H As String
Private D() As String
Private R As Pair
Private R2 As Pair
Private Mode As Long
Private Nested As Boolean
Private Texts(0 To 15) As Byte

'Called back by bsearch with what it got (Key).
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Called Key
  Proc = 0
End Function

'Makes the DLL call of a mode: 1 and 5 G, 2 D whole, 3 and 4 R.
Sub CallDll()
  Select Case Mode
    Case 2
      Call CallA(D, 0, 1, 8, AddressOf Proc)
    Case 3, 4
      Call CallR(R, 0, 1, 8, AddressOf Proc)
    Case Else
      Call CallS(G, 0, 1, 8, AddressOf Proc)
  End Select
End Sub

'Called back while the DLL holds what it got (Got): the program's part (by Mode), a new String H of the old size, then
'the DLL's part: it reads its String again and changes the first character of the text it finds there.
Sub Called(ByVal Got As LongPtr)
  Dim Where As LongPtr
  Dim Text As LongPtr
  Dim Block As LongPtr
  If Nested Then
    'The nested call's DLL points its String at text of its own ("dll").
    Call PokePtr(Got, VarPtr(Texts(8)), 8)
    Exit Sub
  End If
  Select Case Mode
    Case 1
      G = "abc"
    Case 2
      D(1) = "abc"
    Case 3
      R.S = "abc"
    Case 4
      R = R2
    Case 5
      Nested = True
      Call CallS(G, 0, 1, 8, AddressOf Proc)
      Nested = False
  End Select
  H = String$(20, "h")
  Select Case Mode
    Case 2
      'The variable holds the array's SAFEARRAY; its elements' address is 16 bytes into it.
      Call PeekPtr(Block, Got, 8)
      Call PeekPtr(Where, (Block + 16), 8)
      Where = (Where + 8)
    Case 3, 4
      Where = (Got + 8)
    Case Else
      Where = Got
  End Select
  Call PeekPtr(Text, Where, 8)
  If (Text <> 0) Then Call PokeUnit(Text, 88, 2)
End Sub

'Sets the Strings as each round starts.
Sub Fresh()
  G = String$(20, "g")
  D(1) = String$(20, "d")
  R.N = 1
  R.S = String$(20, "r")
  R2.N = 2
  R2.S = "xyz"
  H = ""
End Sub

'Returns the String of a mode's place.
Function Place() As String
  Select Case Mode
    Case 2
      Place = D(1)
    Case 3, 4
      Place = R.S
    Case Else
      Place = G
  End Select
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim Want As String
  Console.Show
  Texts(8) = 100
  Texts(10) = 108
  Texts(12) = 108
  ReDim D(0 To 2)
  For Mode = 1 To 5
    Fresh
    CallDll
    Console.WriteLine CStr(Mode) & " [" & Place() & "] H [" & H & "] R.N " & CStr(R.N)
  Next Mode
  For I = 1 To 2000
    For Mode = 1 To 5
      Fresh
      Want = Place()
      Want = "X" & Mid$(Want, 2)
      CallDll
      If (Place() <> Want) Then Bad = (Bad + 1)
      If (H <> String$(20, "h")) Then Bad = (Bad + 1)
    Next Mode
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad)
End Sub
