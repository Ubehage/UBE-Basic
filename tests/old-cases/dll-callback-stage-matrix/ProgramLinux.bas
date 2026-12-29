Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch stands in for the DLL and calls the procedure back with its key (what it
'got); it takes one argument ByRef, so the kinds that give the same String twice in one call (13, 14) are left out.
'DLL calls that hold Strings ByRef while callbacks run (0.0.288), checked against a model of the rule: the DLL gets a
'copy of each String for the call, as in VB6; after the call, a String the DLL pointed at text of its own or changed
'in place is the DLL's change and goes into the program's place (the DLL wins, even over a callback's assignment);
'else the place keeps what the program left there (a callback's assignment stays: the owner's decision,
'2026-12-20). Places: a String variable, a record's
'member, a fixed and a dynamic array's element, a member of an array's record, an element of a record's array, a
'Variant (its String a copy of the call's own too: its callback only assigns), each given itself or inside its record or
'array. Per depth (1 to 3, each kind of place under any other): nothing, an assignment, the DLL pointing the String
'at text of its own, both in either order, or the DLL changing the text in place; before or after the deeper call; an
'error raised as the callback ends; from text, "" and vbNullString. The callbacks call the library (Format$). Then
'the heap is checked.

Private Type Pair
  N As Long
  S As String
End Type

Private Type Box
  S As String
  L() As String
End Type

Private Type VPair
  N As Long
  V As Variant
End Type

Private Const ArgumentKinds As Long = 12

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallP Lib "libc.so.6" Alias "bsearch" (P() As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallB Lib "libc.so.6" Alias "bsearch" (B As Box, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (V As Variant, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallRv Lib "libc.so.6" Alias "bsearch" (R As VPair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PokeUnit Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As Integer, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr


Private G As String
Private R As Pair
Private F(0 To 2) As String
Private D() As String
Private P() As Pair
Private B As Box
Private V As Variant
Private Rv As VPair

'The scenario: per depth (1 to 3) the kind of place the DLL call gets, what its callback does, whether it acts before
'or after the deeper call, and whether it raises an error as it ends.
Private Kinds(1 To 3) As Long
Private Acts(1 To 3) As Long
Private Before(1 To 3) As Boolean
Private Raises(1 To 3) As Boolean
Private MaxDepth As Long
Private Depth As Long
Private GotFirst(1 To 3) As LongPtr
Private GotSecond(1 To 3) As LongPtr
Private Counter As Long

'The model: each place's String, and per running call its place and whether its DLL pointed the String at text of
'its own.
Private Model(1 To 8) As String
Private LevelSlot(1 To 3) As Long
Private LevelPointed(1 To 3) As Boolean
Private LevelStart(1 To 3) As String
Private LevelEdited(1 To 3) As Boolean
Private Texts(0 To 95) As Byte
Private Seed As LongLong

'Called back by bsearch with its key (what it got): 0, found.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  On Error Resume Next
  Called Key, 0
  Proc = 0
End Function

'Makes the DLL call for a kind of argument (SlotOf).
Sub CallDll(ByVal Kind As Long)
  On Error Resume Next
  Select Case Kind
    Case 1
      Call CallS(G, 0, 1, 8, AddressOf Proc)
    Case 2
      Call CallS(R.S, 0, 1, 8, AddressOf Proc)
    Case 3
      Call CallS(F(1), 0, 1, 8, AddressOf Proc)
    Case 4
      Call CallS(D(1), 0, 1, 8, AddressOf Proc)
    Case 5
      Call CallS(P(1).S, 0, 1, 8, AddressOf Proc)
    Case 6
      Call CallR(R, 0, 1, 8, AddressOf Proc)
    Case 7
      Call CallA(D, 0, 1, 8, AddressOf Proc)
    Case 8
      Call CallP(P, 0, 1, 8, AddressOf Proc)
    Case 9
      Call CallB(B, 0, 1, 8, AddressOf Proc)
    Case 10
      Call CallS(B.L(1), 0, 1, 8, AddressOf Proc)
    Case 11
      Call CallV(V, 0, 1, 8, AddressOf Proc)
    Case Else
      Call CallRv(Rv, 0, 1, 8, AddressOf Proc)
  End Select
End Sub

'Returns the place (1 G, 2 R.S, 3 F(1), 4 D(1), 5 P(1).S, 6 B.L(1), 7 V, 8 Rv.V) a kind of argument holds (1 to 5 and
'10 the String itself, 6 R, 7 D, 8 P, 9 B whole, 11 V, 12 Rv, 13 and 14 G twice in one call; ArgumentKinds).
Function SlotOf(ByVal Kind As Long) As Long
  On Error Resume Next
  Select Case Kind
    Case 1, 13, 14
      SlotOf = 1
    Case 2, 6
      SlotOf = 2
    Case 3
      SlotOf = 3
    Case 4, 7
      SlotOf = 4
    Case 5, 8
      SlotOf = 5
    Case 9, 10
      SlotOf = 6
    Case 11
      SlotOf = 7
    Case Else
      SlotOf = 8
  End Select
End Function

'Returns the String a place holds now.
Function GetSlot(ByVal Slot As Long) As String
  On Error Resume Next
  Select Case Slot
    Case 1
      GetSlot = G
    Case 2
      GetSlot = R.S
    Case 3
      GetSlot = F(1)
    Case 4
      GetSlot = D(1)
    Case 5
      GetSlot = P(1).S
    Case 6
      GetSlot = B.L(1)
    Case 7
      GetSlot = V
    Case Else
      GetSlot = Rv.V
  End Select
End Function

'Assigns a String to a place.
Sub SetSlot(ByVal Slot As Long, ByVal Text As String)
  On Error Resume Next
  Select Case Slot
    Case 1
      G = Text
    Case 2
      R.S = Text
    Case 3
      F(1) = Text
    Case 4
      D(1) = Text
    Case 5
      P(1).S = Text
    Case 6
      B.L(1) = Text
    Case 7
      V = Text
    Case Else
      Rv.V = Text
  End Select
End Sub

'Returns the address of element Index (Size bytes each) of the array a DLL got as the address of its variable
'(Held): the variable holds the array's SAFEARRAY, whose elements' address is 16 bytes into it.
Function ElementOf(ByVal Held As LongPtr, ByVal Index As Long, ByVal Size As Long) As LongPtr
  On Error Resume Next
  Dim Block As LongPtr
  Dim Data As LongPtr
  Call PeekPtr(Block, Held, 8)
  Call PeekPtr(Data, (Block + 16), 8)
  ElementOf = (Data + (Index * Size))
End Function

'Returns the address, in what the DLL of depth Level got, of the String it holds (as the DLL sees it).
Function StageString(ByVal Level As Long) As LongPtr
  On Error Resume Next
  Select Case Kinds(Level)
    Case 6
      StageString = (GotFirst(Level) + 8)
    Case 7
      StageString = ElementOf(GotFirst(Level), 1, 8)
    Case 8
      StageString = (ElementOf(GotFirst(Level), 1, 16) + 8)
    Case 9
      StageString = ElementOf((GotFirst(Level) + 8), 1, 8)
    Case 14
      StageString = GotSecond(Level)
    Case Else
      StageString = GotFirst(Level)
  End Select
End Function

'Does what the callback of depth Level does (Acts): 1 assigns, 2 the DLL points the String at its own text, 3 both
'(the DLL first), 4 both (the assignment first), 5 the DLL changes the text in place; and the same in the model.
Sub Act(ByVal Level As Long)
  On Error Resume Next
  Dim Slot As Long
  Dim Text As String
  Dim Address As LongPtr
  Slot = SlotOf(Kinds(Level))
  Select Case Acts(Level)
    Case 1
      Assign Level, Slot
    Case 2
      Point Level
    Case 3
      Point Level
      Assign Level, Slot
    Case 4
      Assign Level, Slot
      Point Level
    Case 5
      If (Len(LevelStart(Level)) > 0) Then
        Call PeekPtr(Address, StageString(Level), 8)
        Call PokeUnit(Address, 35, 2)
        LevelEdited(Level) = True
      End If
  End Select
End Sub

'Assigns a new String to the place of depth Level, in the program and the model.
Sub Assign(ByVal Level As Long, ByVal Slot As Long)
  On Error Resume Next
  Dim Text As String
  Counter = (Counter + 1)
  Text = "assigned" & CStr(Level) & "-" & Format$(Counter, "000000")
  SetSlot Slot, Text
  Model(Slot) = Text
End Sub

'The DLL of depth Level points its String at text of its own ("dll1" and on), in what it got and in the model.
Sub Point(ByVal Level As Long)
  On Error Resume Next
  Call PokePtr(StageString(Level), VarPtr(Texts(((Level - 1) * 32) + 8)), 8)
  LevelPointed(Level) = True
End Sub

'Called back by the DLL of the innermost running call (Depth), with what it got (Got1, Got2).
Sub Called(ByVal Got1 As LongPtr, ByVal Got2 As LongPtr)
  Dim Level As Long
  Level = Depth
  GotFirst(Level) = Got1
  GotSecond(Level) = Got2
  If Before(Level) Then
    Act Level
    If (Level < MaxDepth) Then CallLevel (Level + 1)
  Else
    If (Level < MaxDepth) Then CallLevel (Level + 1)
    If (Acts(Level) <> 5) Then Act Level
  End If
  If Raises(Level) Then Err.Raise (1000 + Level)
End Sub

'Makes the DLL call of depth Level and, after it, the model's merge: the DLL's text goes into the place when the DLL
'pointed it there or changed its copy in place (whatever the program assigned meanwhile); else the place keeps what
'the program left there.
Sub CallLevel(ByVal Level As Long)
  On Error Resume Next
  Dim Slot As Long
  Slot = SlotOf(Kinds(Level))
  Depth = Level
  LevelSlot(Level) = Slot
  LevelPointed(Level) = False
  LevelEdited(Level) = False
  LevelStart(Level) = Model(Slot)
  CallDll Kinds(Level)
  If LevelPointed(Level) Then
    Model(Slot) = "dll" & CStr(Level)
  ElseIf LevelEdited(Level) Then
    Model(Slot) = "#" & Mid$(LevelStart(Level), 2)
  End If
  LevelSlot(Level) = 0
  Depth = (Level - 1)
End Sub

'Returns the next number of a fixed sequence (a scenario chosen at random, the same each run).
Function NextRandom(ByVal Below As Long) As Long
  On Error Resume Next
  Seed = (((Seed * 69069) + 1) Mod 1000003)
  NextRandom = CLng((Seed \ 7) Mod Below)
End Function

'Runs one scenario from fresh Strings (Start: 0 text, 1 "", 2 vbNullString); returns whether every place holds what
'the model says.
Function Scenario(ByVal Start As Long) As Boolean
  Dim Slot As Long
  Dim Text As String
  Dim Good As Boolean
  For Slot = 1 To 8
    If (Start = 0) Then
      Text = "s" & CStr(Slot) & String$((20 + Slot), "x")
      SetSlot Slot, Text
      Model(Slot) = Text
    ElseIf (Start = 1) Then
      SetSlot Slot, ""
      Model(Slot) = ""
    Else
      SetSlot Slot, vbNullString
      Model(Slot) = ""
    End If
  Next Slot
  Depth = 0
  CallLevel 1
  Err.Clear
  Good = True
  For Slot = 1 To 8
    If (GetSlot(Slot) <> Model(Slot)) Then Good = False
  Next Slot
  Scenario = Good
End Function

'Gives the acts a kind allows: a Variant takes nothing back from a DLL, so its callback only assigns.
Function Allowed(ByVal Kind As Long, ByVal Which As Long) As Long
  On Error Resume Next
  If ((Kind = 11) Or (Kind = 12)) Then
    Allowed = (Which Mod 2)
  Else
    Allowed = Which
  End If
End Function

Sub Main()
  On Error Resume Next
  Dim I As Long
  Dim J As Long
  Dim K As Long
  Dim L As Long
  Dim Wrong(1 To 3) As Long
  Dim Count(1 To 3) As Long
  Dim T1 As String
  Dim T2 As String
  Console.Show
  For I = 1 To 3
    J = ((I - 1) * 32)
    Texts(J) = 8
    Texts(J + 8) = 100
    Texts(J + 10) = 108
    Texts(J + 12) = 108
    Texts(J + 14) = (48 + I)
  Next I
  ReDim D(0 To 2)
  ReDim P(0 To 2)
  ReDim B.L(0 To 2)
  Seed = 7
  'Depth 1: every kind, act and start.
  MaxDepth = 1
  For K = 1 To ArgumentKinds
    For J = 0 To 5
      For I = 0 To 2
        Kinds(1) = K
        Acts(1) = Allowed(K, J)
        Before(1) = True
        Raises(1) = (((K + J + I) Mod 4) = 0)
        Count(1) = (Count(1) + 1)
        If Not Scenario(I) Then
          Wrong(1) = (Wrong(1) + 1)
          If (Wrong(1) < 5) Then Console.WriteLine "wrong 1: kind " & CStr(K) & " act " & CStr(J) & " start " & CStr(I)
        End If
      Next I
    Next J
  Next K
  'Depth 2: every pair of kinds and acts, both orders.
  MaxDepth = 2
  For K = 1 To ArgumentKinds
    For L = 1 To ArgumentKinds
      For J = 0 To 35
        For I = 0 To 1
          Kinds(1) = K
          Kinds(2) = L
          Acts(1) = Allowed(K, J Mod 6)
          Acts(2) = Allowed(L, J \ 6)
          Before(1) = (I = 0)
          Before(2) = True
          Raises(1) = (((K + J) Mod 5) = 0)
          Raises(2) = (((L + J) Mod 7) = 0)
          Count(2) = (Count(2) + 1)
          If Not Scenario((K + L + J) Mod 3) Then
            Wrong(2) = (Wrong(2) + 1)
            If (Wrong(2) < 5) Then Console.WriteLine "wrong 2: kinds " & CStr(K) & " " & CStr(L) & " acts " & CStr(Acts(1)) & " " & CStr(Acts(2)) & " before " & CStr(Before(1))
          End If
        Next I
      Next J
    Next L
  Next K
  'Depth 3: 30000 chosen at random.
  MaxDepth = 3
  For I = 1 To 30000
    For L = 1 To 3
      Kinds(L) = (NextRandom(ArgumentKinds) + 1)
      Acts(L) = Allowed(Kinds(L), NextRandom(6))
      Before(L) = (NextRandom(2) = 0)
      Raises(L) = (NextRandom(5) = 0)
    Next L
    Count(3) = (Count(3) + 1)
    If Not Scenario(NextRandom(3)) Then
      Wrong(3) = (Wrong(3) + 1)
      If (Wrong(3) < 5) Then Console.WriteLine "wrong 3: kinds " & CStr(Kinds(1)) & " " & CStr(Kinds(2)) & " " & CStr(Kinds(3)) & " acts " & CStr(Acts(1)) & " " & CStr(Acts(2)) & " " & CStr(Acts(3))
    End If
  Next I
  For I = 1 To 3
    Console.WriteLine "depth " & CStr(I) & " wrong " & CStr(Wrong(I)) & " ran " & CStr(Count(I) >= 100)
  Next I
  'The heap is whole: Strings made now do not share blocks, and many more are made and freed.
  T1 = String$(5, "a")
  T2 = String$(5, "b")
  For I = 1 To 100000
    T1 = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "shared " & CStr(StrPtr(T1) = StrPtr(T2)) & " " & CStr(Len(T1)) & " [" & T2 & "]"
End Sub
