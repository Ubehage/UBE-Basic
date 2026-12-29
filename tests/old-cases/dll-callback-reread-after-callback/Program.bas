Attribute VB_Name = "Program"
Option Explicit

'A DLL that calls back and then reads its ByRef String again and changes its first character, as C code that
're-reads *s does (0.0.288). The callback first replaces the String (an assignment, a record copied over the record,
'a nested DLL call pointing it at text of its own) and makes a new String of the old size (H). The DLL works on a copy
'of its own for the whole call, so it never writes into text the callback freed: H stays whole, and the DLL's change
'wins (the place gets the DLL's copy, changed). A String variable, a dynamic array given whole, a record's member,
'the record copied over, and the nested call; then 2000 rounds of each. CallWindowProcW stands in for the DLL.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Sub PokePtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr)
Private Declare Sub PokeUnit Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr)
Private Declare Sub PeekPtr Lib "kernel32" Alias "RtlMoveMemory" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr)

Private G As String
Private H As String
Private D() As String
Private R As Pair
Private R2 As Pair
Private Mode As Long
Private Nested As Boolean
Private Texts(0 To 15) As Byte

'Called back by CallWindowProcW with what it got.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Called WParam
  Proc = 1
End Function

'Makes the DLL call of a mode: 1 and 5 G, 2 D whole, 3 and 4 R.
Sub CallDll()
  Select Case Mode
    Case 2
      Call CallA(AddressOf Proc, 0, 1, D, 0)
    Case 3, 4
      Call CallR(AddressOf Proc, 0, 1, R, 0)
    Case Else
      Call CallS(AddressOf Proc, 0, 1, G, 0)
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
      Call CallS(AddressOf Proc, 0, 1, G, 0)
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
