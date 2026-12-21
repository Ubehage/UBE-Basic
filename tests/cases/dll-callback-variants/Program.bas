Attribute VB_Name = "Program"
Option Explicit

'The texts in Variants a DLL gets are copies of the call's own (0.0.288): a dynamic Variant array in a record, a
'Variant array parameter, a Variant in a record and a ByRef Variant. The DLL keeps the address of its text across a
'callback that assigns the Variant and makes new text (which would reuse freed memory): it still reads its copy, and
'the callback's assignment stays. Then the DLL changes the text in place: the Variant gets it. 0.0.287 gave the DLL
'the program's own texts, freed by the callback (it read "hh"). CallWindowProcW stands in for the DLL: the callback
'does its part.

Private Type VR
  Vs() As Variant
End Type

Private Type VM
  N As LongLong
  V As Variant
End Type

Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As VR, ByVal W As LongPtr) As LongPtr
Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, Vs() As Variant, ByVal W As LongPtr) As LongPtr
Private Declare Function CallM Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, M As VM, ByVal W As LongPtr) As LongPtr
Private Declare Function CallV Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, V As Variant, ByVal W As LongPtr) As LongPtr
Private Declare Sub PokeUnit Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr)
Private Declare Sub PeekPtr Lib "kernel32" Alias "RtlMoveMemory" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr)
Private Declare Sub PeekUnit Lib "kernel32" Alias "RtlMoveMemory" (Dst As Integer, ByVal Src As LongPtr, ByVal N As LongPtr)

Private R As VR
Private A() As Variant
Private M As VM
Private V As Variant
Private H As String
Private Mode As Long
Private Changes As Boolean
Private Seen As String

'Called back by CallWindowProcW with what it got.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Called WParam
  Proc = 1
End Function

'Returns the first two characters of the text at an address, as a DLL reads them.
Function Two(ByVal Text As LongPtr) As String
  Dim Unit As Integer
  Call PeekUnit(Unit, Text, 2)
  Two = ChrW(Unit)
  Call PeekUnit(Unit, (Text + 2), 2)
  Two = Two & ChrW(Unit)
End Function

'Returns the address of the text of the Variant at Place (24 bytes: its text 16 bytes in).
Function TextOf(ByVal Place As LongPtr) As LongPtr
  Call PeekPtr(TextOf, (Place + 16), 8)
End Function

'Returns the address of the first element of the array whose SAFEARRAY's address is at Slot (its data 16 bytes in).
Function FirstOf(ByVal Slot As LongPtr) As LongPtr
  Dim Block As LongPtr
  Call PeekPtr(Block, Slot, 8)
  Call PeekPtr(FirstOf, (Block + 16), 8)
End Function

'The DLL's part on what it got (Got): it finds its Variant's text by Mode, lets the program run (the callback's
'assignment and new text), reads the text again, and when Changes, writes an X into it.
Sub Called(ByVal Got As LongPtr)
  Dim Text As LongPtr
  Select Case Mode
    Case 1
      Text = TextOf(FirstOf(Got))
      R.Vs(0) = "abc"
    Case 2
      Text = TextOf(FirstOf(Got))
      A(0) = "abc"
    Case 3
      Text = TextOf(Got + 8)
      M.V = "abc"
    Case Else
      Text = TextOf(Got)
      V = "abc"
  End Select
  H = String$(20, "h")
  Seen = Two(Text)
  If Changes Then Call PokeUnit(Text, 88, 2)
End Sub

'Gives the Variants their texts.
Sub Fresh()
  R.Vs(0) = String$(20, "g")
  A(0) = String$(20, "g")
  M.V = String$(20, "g")
  V = String$(20, "g")
End Sub

Sub Main()
  Console.Show
  ReDim R.Vs(0 To 1)
  ReDim A(0 To 1)
  Fresh
  Mode = 1
  Call CallR(AddressOf Proc, 0, 1, R, 0)
  Console.WriteLine "array in a record: " & Seen & " " & R.Vs(0)
  Mode = 2
  Call CallA(AddressOf Proc, 0, 1, A, 0)
  Console.WriteLine "array: " & Seen & " " & A(0)
  Mode = 3
  Call CallM(AddressOf Proc, 0, 1, M, 0)
  Console.WriteLine "member: " & Seen & " " & M.V
  Mode = 4
  Call CallV(AddressOf Proc, 0, 1, V, 0)
  Console.WriteLine "ByRef: " & Seen & " " & V
  Fresh
  Changes = True
  Mode = 1
  Call CallR(AddressOf Proc, 0, 1, R, 0)
  Console.WriteLine "array in a record, changed: " & Seen & " " & R.Vs(0)
  Mode = 2
  Call CallA(AddressOf Proc, 0, 1, A, 0)
  Console.WriteLine "array, changed: " & Seen & " " & A(0)
  Mode = 3
  Call CallM(AddressOf Proc, 0, 1, M, 0)
  Console.WriteLine "member, changed: " & Seen & " " & M.V
  Mode = 4
  Call CallV(AddressOf Proc, 0, 1, V, 0)
  Console.WriteLine "ByRef, changed: " & Seen & " " & V
End Sub
