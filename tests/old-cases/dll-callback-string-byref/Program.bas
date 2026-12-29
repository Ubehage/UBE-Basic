Attribute VB_Name = "Program"
Option Explicit

'A callback assigns to a String that the running DLL call holds ByRef (0.0.288): the variable keeps what the
'callback assigned (VB6 passes a copy and keeps what it held), nothing is freed twice or leaked. A module
'String, one from "" and from vbNullString, vbNullString and "" assigned, a String the callback only reads, a
'record's member, a fixed and a dynamic array's element, and a nested call of the DLL with the same String.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr

Private G As String
Private R As Pair
Private A(0 To 3) As String
Private D() As String
Private Mode As Long
Private Seen As String
Private Depth As Long

'Called back while CallWindowProcW holds a String ByRef: what it does depends on Mode.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If (Mode = 1) Then
    Seen = G
    G = "abc"
  ElseIf (Mode = 2) Then
    G = vbNullString
  ElseIf (Mode = 3) Then
    G = ""
  ElseIf (Mode = 4) Then
    Seen = G
  ElseIf (Mode = 5) Then
    R.S = "rec" & R.S
  ElseIf (Mode = 6) Then
    A(2) = "elem" & A(2)
  ElseIf (Mode = 7) Then
    D(1) = "dyn" & D(1)
  ElseIf (Mode = 8) Then
    If (Depth = 0) Then
      Depth = 1
      G = "outer"
      Call CallS(AddressOf Proc, 0, 1, G, 0)
      Seen = G
      G = G & "+"
    Else
      G = "inner"
    End If
  ElseIf (Mode = 9) Then
    G = String$(300, "z")
  End If
  Proc = 1
End Function

Sub Main()
  Dim I As Long
  Dim T As String
  Console.Show
  Mode = 1
  G = "q1"
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "one [" & G & "] seen [" & Seen & "]"
  G = ""
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "from empty [" & G & "] seen [" & Seen & "]"
  G = vbNullString
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "from null [" & G & "] seen [" & Seen & "]"
  Mode = 2
  G = "q2"
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "null [" & G & "] " & CStr(StrPtr(G) = 0)
  Mode = 3
  G = "q3"
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "empty [" & G & "] " & CStr(StrPtr(G) = 0)
  Mode = 4
  G = "q4"
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "read [" & G & "] seen [" & Seen & "]"
  Mode = 5
  R.S = "r0"
  Call CallS(AddressOf Proc, 0, 1, R.S, 0)
  Console.WriteLine "member [" & R.S & "]"
  Mode = 6
  A(2) = "a0"
  Call CallS(AddressOf Proc, 0, 1, A(2), 0)
  Console.WriteLine "element [" & A(2) & "]"
  Mode = 7
  ReDim D(0 To 2)
  D(1) = "d0"
  Call CallS(AddressOf Proc, 0, 1, D(1), 0)
  Console.WriteLine "dynamic [" & D(1) & "]"
  Mode = 8
  G = "q8"
  Call CallS(AddressOf Proc, 0, 1, G, 0)
  Console.WriteLine "nested [" & G & "] seen [" & Seen & "]"
  Mode = 9
  For I = 1 To 2000
    G = String$((I Mod 7), "q")
    Call CallS(AddressOf Proc, 0, 1, G, 0)
  Next I
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "rounds " & CStr(Len(G)) & " " & CStr(Len(T))
End Sub
