Attribute VB_Name = "Program"
Option Explicit

'An element of an array given ByRef to a DLL gives the DLL that one element, a copy of the call's own, merged back
'into the element after the call; the array stays locked through the call (the owner's decision, 2026-12-20: "To me
'it sounds wrong that passing a single index from an array, sends the whole array."). A fixed and a dynamic array of
'Strings, a callback assigning the element (the DLL reads the copy it got, the callback's value stays), the DLL
'changing its copy in place or pointing it at text of its own (the other elements keep theirs), an element of a record
'array, a callback's ReDim of the array (error 10), "" in an element (an empty text of the call's own) and an element
'given ByVal (its characters). bsearch stands in for the DLL: the callback does its part.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (ByVal S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PokeUnit Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekUnit Lib "libc.so.6" Alias "memmove" (Dst As Integer, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekLong Lib "libc.so.6" Alias "memmove" (Dst As Long, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private F(0 To 2) As String
Private D() As String
Private P(0 To 2) As Pair
Private Mode As Long
Private Seen As String
Private Texts(0 To 15) As Byte

'Called back by bsearch with what it got (Key).
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Called Key
  Proc = 0
End Function

'Returns the length of the text at an address (up to its 0), as a DLL counts it.
Function TextLen(ByVal Text As LongPtr) As Long
  Dim Unit As Integer
  If (Text = 0) Then
    TextLen = -1
    Exit Function
  End If
  Do
    Call PeekUnit(Unit, (Text + (TextLen * 2)), 2)
    If (Unit = 0) Then Exit Function
    TextLen = (TextLen + 1)
  Loop
End Function

'The DLL's part (by Mode) on what it got (Got: the address of its String, or of its record, or the characters).
Sub Called(ByVal Got As LongPtr)
  Dim Text As LongPtr
  Dim N As Long
  Seen = ""
  Select Case Mode
    Case 1
      Call PeekPtr(Text, Got, 8)
      Seen = CStr(TextLen(Text))
      Call PokeUnit(Text, 88, 2)
    Case 2
      D(1) = "new"
      Call PeekPtr(Text, Got, 8)
      Seen = CStr(TextLen(Text))
    Case 3
      Call PokePtr(Got, VarPtr(Texts(8)), 8)
    Case 4
      Call PeekLong(N, Got, 4)
      Call PeekPtr(Text, (Got + 8), 8)
      Seen = CStr(N) & " " & CStr(TextLen(Text))
      Call PokeUnit(Text, 88, 2)
    Case 5
      On Error Resume Next
      ReDim Preserve D(0 To 9)
      Seen = CStr(Err.Number) & " " & CStr(UBound(D))
    Case 6
      Call PeekPtr(Text, Got, 8)
      Seen = CStr(Text <> 0) & " " & CStr(Text <> StrPtr("")) & " " & CStr(TextLen(Text))
    Case Else
      Seen = CStr(TextLen(Got))
      Call PokeUnit(Got, 88, 2)
  End Select
End Sub

'Gives the arrays their texts.
Sub Fresh()
  F(0) = "abc"
  F(1) = "defg"
  F(2) = "hi"
  D(0) = "a"
  D(1) = "bb"
  D(2) = "ccc"
  D(3) = "dddd"
  P(1).N = 5
  P(1).S = "pp"
  P(2).N = 7
  P(2).S = "qqqqq"
End Sub

Sub Main()
  Console.Show
  Texts(8) = 100
  Texts(10) = 108
  Texts(12) = 108
  ReDim D(0 To 3)
  Fresh
  Mode = 1
  Call CallS(F(1), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "fixed, in place: " & Seen & " [" & F(0) & "] [" & F(1) & "] [" & F(2) & "]"
  Mode = 2
  Call CallS(D(1), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "callback assigns: " & Seen & " [" & D(0) & "] [" & D(1) & "] [" & D(2) & "]"
  Mode = 3
  Call CallS(D(2), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "pointed: [" & D(1) & "] [" & D(2) & "] [" & D(3) & "]"
  Mode = 4
  Call CallR(P(1), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "record: " & Seen & " [" & P(1).S & "] [" & P(2).S & "] " & CStr(P(2).N)
  Mode = 5
  Call CallS(D(3), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "redim in callback: " & Seen & " [" & D(3) & "]"
  Mode = 6
  D(0) = ""
  Call CallS(D(0), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "empty element: " & Seen & " [" & D(0) & "]"
  Mode = 7
  Call CallV(D(3), 0, 1, 8, AddressOf Proc)
  Console.WriteLine "ByVal element: " & Seen & " [" & D(2) & "] [" & D(3) & "]"
End Sub
