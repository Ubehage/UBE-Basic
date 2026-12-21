Attribute VB_Name = "Program"
Option Explicit

'A callback on a thread of its own assigns to a String that the running DLL call holds ByRef (0.0.288): three
'threads one after the other on the same String, then two at once, each on a String of its own.
'Linux's version: the C library's bsearch calls the procedure back, the String's address its key and the
'round's number its element; pthread_create starts the threads.

Private Declare Function Find Lib "libc.so.6" Alias "bsearch" (Key As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private G As String
Private G1 As String
Private G2 As String
Private Wrong1 As Long
Private Wrong2 As Long

'Called back while bsearch holds G ByRef.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  G = "abc"
End Function

'Called back while bsearch holds G1 ByRef (Element: the round's length): counts a G1 that is not the String the
'round gave it.
Function Proc1(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  If (G1 <> String$(Element, "a")) Then Wrong1 = (Wrong1 + 1)
  G1 = String$((Element + 1), "b")
End Function

'Called back while bsearch holds G2 ByRef: as Proc1.
Function Proc2(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  If (G2 <> String$(Element, "c")) Then Wrong2 = (Wrong2 + 1)
  G2 = String$((Element + 1), "d")
End Function

'Twenty rounds on G.
Function Worker(ByVal P As LongPtr) As LongPtr
  Dim I As Long
  For I = 1 To 20
    G = String$(I, "q")
    Call Find(G, 0, 1, 8, AddressOf Proc)
  Next I
End Function

'Rounds on G1 (P 1) or G2 (P 2): it gives the rounds whose callback or result was wrong.
Function Pair(ByVal P As LongPtr) As LongPtr
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 3000
    If (P = 1) Then
      G1 = String$((I Mod 9), "a")
      Call Find(G1, (I Mod 9), 1, 8, AddressOf Proc1)
      If (G1 <> String$(((I Mod 9) + 1), "b")) Then Bad = (Bad + 1)
    Else
      G2 = String$((I Mod 9), "c")
      Call Find(G2, (I Mod 9), 1, 8, AddressOf Proc2)
      If (G2 <> String$(((I Mod 9) + 1), "d")) Then Bad = (Bad + 1)
    End If
  Next I
  If (P = 1) Then Pair = (Bad + Wrong1) Else Pair = (Bad + Wrong2)
End Function

Sub Main()
  Dim H As LongPtr
  Dim H1 As LongPtr
  Dim H2 As LongPtr
  Dim I As Long
  Dim C1 As LongPtr
  Dim C2 As LongPtr
  Dim T As String
  Console.Show
  For I = 1 To 3
    Call pthread_create(H, 0, AddressOf Worker, 0)
    Console.WriteLine "wait " & CStr(pthread_join(H, C1))
  Next I
  Console.WriteLine "one after the other [" & G & "]"
  Call pthread_create(H1, 0, AddressOf Pair, 1)
  Call pthread_create(H2, 0, AddressOf Pair, 2)
  C1 = 99
  C2 = 99
  Console.WriteLine "wait " & CStr(pthread_join(H1, C1)) & " " & CStr(pthread_join(H2, C2))
  Console.WriteLine "at once wrong " & CStr(C1) & " " & CStr(C2) & " [" & G1 & "] [" & G2 & "]"
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "end [" & G & "]"
End Sub
