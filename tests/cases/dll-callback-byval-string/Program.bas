Attribute VB_Name = "Program"
Option Explicit

'A String variable, element or member given ByVal to a DLL (also ByVal for As Any) gives the DLL a copy of the call's
'own; after the call, what the DLL wrote into it goes into the String (VB6 copies a ByVal String for a DLL and back,
'0.0.288). The DLL keeps its characters' address across a callback that assigns the String and makes new text (which
'would reuse freed memory): it still reads its copy, and the callback's value stays; when the DLL writes into its copy
'too, its change wins. A change in place keeps the String itself (StrPtr), as a buffer filled by an API does; "" goes
'as an empty text of the call's own. 0.0.287 gave the DLL the program's own text: it read "hh", and its write went
'into H. CallWindowProcW stands in for the DLL: the callback does its part.

Private Type Named
  N As Long
  S As String
End Type

Private Declare Function CallV Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallAny Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As Any, ByVal W As LongPtr) As LongPtr
Private Declare Sub CopyText Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As String, ByVal Src As String, ByVal N As LongPtr)
Private Declare Sub PokeUnit Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr)
Private Declare Sub PeekUnit Lib "kernel32" Alias "RtlMoveMemory" (Dst As Integer, ByVal Src As LongPtr, ByVal N As LongPtr)

Private G As String
Private H As String
Private E(0 To 2) As String
Private R As Named
Private Mode As Long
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

'The DLL's part on the characters it got (Text), by Mode.
Sub Called(ByVal Text As LongPtr)
  Select Case Mode
    Case 1
      'Reads after a callback that assigns G.
      G = "abc"
      H = String$(20, "h")
      Seen = Two(Text)
    Case 2
      'Writes after a callback that assigns G.
      G = "abc"
      H = String$(20, "h")
      Call PokeUnit(Text, 87, 2)
      Seen = Two(Text)
    Case 3
      'Writes in place, no callback's assignment.
      Call PokeUnit(Text, 88, 2)
      Seen = Two(Text)
    Case 4
      'Reads the empty text: its 0, and whether it is the program's shared one.
      Seen = CStr(AscW(Two(Text))) & " " & CStr(Text <> StrPtr(""))
  End Select
End Sub

Sub Main()
  Dim Before As LongPtr
  Console.Show
  G = String$(20, "g")
  Mode = 1
  Call CallV(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "read: " & Seen & " [" & G & "]"
  G = String$(20, "g")
  Mode = 2
  Call CallV(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "write: " & Seen & " [" & G & "] H [" & H & "]"
  G = String$(20, "g")
  Mode = 1
  Call CallAny(AddressOf Proc, 0, 1, ByVal G, 0)
  Console.WriteLine "As Any: " & Seen & " [" & G & "]"
  G = "ggg"
  Before = StrPtr(G)
  Mode = 3
  Call CallV(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "in place: " & Seen & " [" & G & "] same String: " & CStr(StrPtr(G) = Before)
  E(1) = "eee"
  Call CallV(AddressOf Proc, 0, 1, E(1), 0)
  Console.WriteLine "element: " & Seen & " [" & E(0) & "] [" & E(1) & "] [" & E(2) & "]"
  R.S = "rrr"
  Call CallAny(AddressOf Proc, 0, 1, ByVal R.S, 0)
  Console.WriteLine "member: " & Seen & " [" & R.S & "]"
  G = "ppp"
  Call CallV(AddressOf Proc, 0, 1, (G), 0)
  Console.WriteLine "in parentheses (a copy): " & Seen & " [" & G & "]"
  G = ""
  Mode = 4
  Call CallV(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "empty: " & Seen & " [" & G & "]"
  G = String$(8, 0)
  Before = StrPtr(G)
  Call CopyText(G, "hello", 10)
  Console.WriteLine "filled: [" & Replace(G, ChrW(0), ".") & "] " & CStr(Len(G)) & " same String: " & CStr(StrPtr(G) = Before)
End Sub
