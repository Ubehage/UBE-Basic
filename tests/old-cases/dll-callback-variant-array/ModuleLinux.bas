Attribute VB_Name = "Module1"
Option Explicit

'A Variant that holds an array or an object, given ByRef to a DLL that keeps an address into it across a callback
'(0.0.288, review rev288e fault 1). The Variant's array is locked for the call, and when its elements are Strings or
'Variants the DLL gets a stage of it with copies of their texts, so the DLL reads the text it was given ("gg"), never
'freed memory, whatever the callback does: V(0) = "new", V = 5 and ReDim V (error 10: the array is locked), for an array
'of Strings, of Variants holding Strings, and for a String array that a ByRef Variant parameter passes on (S(0) = "new"
'stays; Erase S is error 10). An array of Longs stays the program's own: V = 5 is refused, and the DLL's write lands in
'that array, never in another variable's. An object in the Variant gets a reference for
'the call: Set V = Nothing in the callback ends it only after the call. What the DLL writes into a text of the array
'goes into the program's element after the call. 300 rounds, then the heap is checked. libc's bsearch stands in for the
'DLL: its compare callback does the DLL's part on the key it got.

Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (V As Variant, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekUnit Lib "libc.so.6" Alias "memmove" (Dst As Integer, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PokeUnit Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekLong Lib "libc.so.6" Alias "memmove" (Dst As Long, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PokeLong Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As Long, ByVal N As LongPtr) As LongPtr

Public Ended As Long
Private V As Variant
Private S() As String
Private H(0 To 50) As String
Private L(0 To 50) As Variant
Private Mode As Long
Private Seen As String
Private Code As Long
Private Got As Long
Private Hit As Long

'Called back by bsearch with the key (the Variant) and the element.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Called Key
  Proc = 0
End Function

'Returns the first two characters of the text at an address, as a DLL reads them.
Function Two(ByVal Text As LongPtr) As String
  Dim Unit As Integer
  Call PeekUnit(Unit, Text, 2)
  Two = ChrW(Unit)
  Call PeekUnit(Unit, (Text + 2), 2)
  Two = Two & ChrW(Unit)
End Function

'Returns the address of the elements of the array in the Variant at Place: its SAFEARRAY is 8 bytes in (ByRef,
'Linked: the address of a place that holds it), the elements' address 16 bytes into the SAFEARRAY.
Function DataOf(ByVal Place As LongPtr, ByVal Linked As Boolean) As LongPtr
  Dim Block As LongPtr
  Call PeekPtr(Block, (Place + 8), 8)
  If Linked Then Call PeekPtr(Block, Block, 8)
  Call PeekPtr(DataOf, (Block + 16), 8)
End Function

'The DLL's part on its Variant (At), by Mode: it keeps the address of element 0's text (of the Variant in element 0:
'16 bytes in; of a Long array: the element), lets the program run (the callback's part, then new texts and arrays that
'would reuse freed memory), and reads the text again; 7 writes 7 into the Long; 9 and 10 write an X into the text.
Sub Called(ByVal At As LongPtr)
  Dim Text As LongPtr
  Dim Data As LongPtr
  Dim I As Long
  Dim A() As Long
  On Error Resume Next
  If (Mode <> 8) Then
    Data = DataOf(At, (Mode = 6))
    Select Case Mode
      Case 4, 5, 10
        Call PeekPtr(Text, (Data + 16), 8)
      Case 7
        Text = Data
      Case Else
        Call PeekPtr(Text, Data, 8)
    End Select
  End If
  Err.Clear
  Select Case Mode
    Case 1, 4, 7
      V = 5
    Case 2, 5
      V(0) = "new"
    Case 3
      ReDim V(0 To 3)
    Case 6
      S(0) = "new"
      Erase S
    Case 8
      Set V = Nothing
      Got = Ended
  End Select
  Code = Err.Number
  For I = 0 To 50
    H(I) = String$(20, "h")
  Next I
  Select Case Mode
    Case 7
      For I = 0 To 50
        ReDim A(0 To 3)
        A(0) = 999
        L(I) = A
      Next I
      Call PeekLong(Got, Text, 4)
      Call PokeLong(Text, 7, 4)
    Case 8
    Case 9, 10
      Call PokeUnit(Text, 88, 2)
    Case Else
      Seen = Two(Text)
  End Select
End Sub

'Gives a ByRef Variant parameter (the String array S passed itself) to the DLL.
Sub Pass(X As Variant)
  Call CallV(X, 0, 1, 8, AddressOf Proc)
End Sub

'Runs a mode; returns what the DLL saw and what the places hold after the call.
Function Run(ByVal Which As Long) As String
  Dim W() As Variant
  Dim A() As Long
  Dim I As Long
  Mode = Which
  Seen = ""
  Code = 0
  Got = 0
  Select Case Mode
    Case 4, 5, 10
      ReDim W(0 To 1)
      W(0) = String$(20, "g")
      V = W
    Case 6
      ReDim S(0 To 1)
      S(0) = String$(20, "g")
    Case 7
      ReDim A(0 To 3)
      A(0) = 42
      V = A
    Case 8
      Ended = 0
      Set V = New Class1
    Case Else
      ReDim S(0 To 1)
      S(0) = String$(20, "g")
      V = S
  End Select
  If (Mode = 6) Then
    Pass S
  Else
    Call CallV(V, 0, 1, 8, AddressOf Proc)
  End If
  Select Case Mode
    Case 1, 4
      Run = Seen & " " & CStr(Code) & " " & Left$(V(0), 2)
    Case 2, 5
      Run = Seen & " " & V(0)
    Case 3
      Run = Seen & " " & CStr(Code) & " " & CStr(UBound(V)) & " " & Left$(V(0), 2)
    Case 6
      Run = Seen & " " & CStr(Code) & " " & S(0)
    Case 7
      Hit = 0
      For I = 0 To 50
        If (L(I)(0) <> 999) Then Hit = (Hit + 1)
      Next I
      Run = CStr(Got) & " " & CStr(Code) & " " & CStr(V(0)) & " others hit " & CStr(Hit)
    Case 8
      Run = "ended in the callback " & CStr(Got) & ", after " & CStr(Ended)
    Case Else
      Run = Left$(V(0), 3)
  End Select
End Function

Sub Main()
  Dim Turn As Long
  Dim Which As Long
  Dim Bad As Long
  Dim First(1 To 10) As String
  Dim T1 As String
  Dim T2 As String
  Dim I As Long
  Console.Show
  For Which = 1 To 10
    First(Which) = Run(Which)
    Console.WriteLine CStr(Which) & ": " & First(Which)
  Next Which
  For Turn = 1 To 300
    For Which = 1 To 10
      If (Run(Which) <> First(Which)) Then Bad = (Bad + 1)
    Next Which
  Next Turn
  Console.WriteLine "rounds wrong " & CStr(Bad)
  'The heap is whole: Strings made now do not share blocks, and many more are made and freed.
  T1 = String$(5, "a")
  T2 = String$(5, "b")
  For I = 1 To 100000
    T1 = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "shared " & CStr(StrPtr(T1) = StrPtr(T2)) & " " & CStr(Len(T1)) & " [" & T2 & "]"
End Sub
