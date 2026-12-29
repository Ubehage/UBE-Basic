'Wides, whose Class_Terminate (640 KB as UBE counts it) runs under On Error Resume Next and raises an error with a text
'of 200 characters, are released at the bottom of dives of two procedures of different frames, so that the room above
'the stack limit steps by a few bytes around the point where the frame just fits: each one ends at once or waits, and
'none ends the program with error 28 (0.0.300 fix round 7: with 224 bytes kept for the routines that run
'Class_Terminate, LLVM's frames for this program were larger, and a Wide that fitted by less ended the program with
'error 28 in about 4 of 10 runs). Main reads LastError. Then Plains, without a Class_Terminate,
'are emptied at the bottom of the deepest dives. "verbose" prints the steps; "main" sweeps on the main thread instead.
'The same as case class-terminate-fits-barely-raises, but Wide's frame is real on the stack (its records' addresses are
'read), so that the 4 KB margin is proven on real stack too.
'Linux's version: a thread of pthread_create with 1 MB of stack.
Option Explicit

Public Type TB
  A As LongLong
  B As LongLong
End Type
Public Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Public Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Public Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Public Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Public Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type

Private Declare Function pthread_attr_init Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByRef Attributes As LongLong, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByRef Attributes As LongLong, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Public Ended As Long
Public Made As Long
Public SmallEnded As Long
Public SmallMade As Long
Public Bad As Long
Public Sink As Long
Public Loud As Boolean
Public AtOnce As Long
Public Waited As Long
Public Failed As Long
Public PlainDone As Long
Public PlainFailed As Long
Public Verbose As Boolean

'Releases a Wide at the bottom of a dive; True when its Class_Terminate ran at once.
Function WideLeaf() As Boolean
  Dim W As Wide
  Dim Before As Long
  Before = Ended
  Set W = New Wide
  Made = Made + 1
  W.Loud = Loud
  W.Text = "ok"
  Set W.Inner = New Small
  SmallMade = SmallMade + 1
  Set W = Nothing
  WideLeaf = (Ended > Before)
End Function

'Releases a Plain, whose fields are emptied at the bottom of a dive.
Function PlainLeaf() As Boolean
  Dim P As Plain
  Dim Names(0 To 2) As String
  Names(0) = "a" & CStr(Sink)
  Names(1) = "b"
  Names(2) = String$(40, "c")
  Set P = New Plain
  P.Text = "plain " & CStr(Sink)
  P.Values = Names
  Set P.One = New Small
  P.Fill
  SmallMade = SmallMade + 4
  Set P = Nothing
  PlainLeaf = True
End Function

Function DiveB(ByVal N As Long, ByVal Kind As Long, ByVal P As Long, ByVal Q As Long) As Boolean
  If N > 0 Then
    DiveB = DiveB(N - 1, Kind, P + 1, Q + 2)
    Sink = Sink + P + Q
  ElseIf Kind = 1 Then
    DiveB = WideLeaf()
  Else
    DiveB = PlainLeaf()
  End If
End Function

Function DiveA(ByVal N As Long, ByVal M As Long, ByVal Kind As Long) As Boolean
  If N > 0 Then
    DiveA = DiveA(N - 1, M, Kind)
  Else
    DiveA = DiveB(M, Kind, 0, 0)
  End If
End Function

'0: the object ended at once (Kind 1, a Wide) or its dive got to the bottom (Kind 2, a Plain), 1: the Wide waited,
'2: the dive failed with error 28 before the bottom.
Function Try(ByVal N As Long, ByVal M As Long, ByVal Kind As Long) As Long
  Dim R As Boolean
  On Error Resume Next
  R = False
  Err.Clear
  R = DiveA(N, M, Kind)
  If Err.Number <> 0 Then
    Try = 2
  ElseIf R Then
    Try = 0
  Else
    Try = 1
  End If
End Function

'Finds the deepest dive whose Wide still ends at once, then releases Wides around it, 16 bytes or so apart; then
'finds the deepest dive that gets to its bottom and empties Plains there.
Sub Sweep()
  Dim Lo As Long
  Dim Hi As Long
  Dim Middle As Long
  Dim I As Long
  Dim J As Long
  Dim R As Long
  Dim Line As String
  Lo = 0
  Hi = 100000000
  Do While Hi - Lo > 1
    Middle = (Lo + Hi) \ 2
    If Try(Middle, 0, 1) = 0 Then Lo = Middle Else Hi = Middle
  Loop
  Loud = True
  For I = Lo - 6 To Lo + 2
    Line = "i " & CStr(I) & ":"
    For J = 0 To 15
      R = Try(I, J, 1)
      If R = 0 Then AtOnce = AtOnce + 1
      If R = 1 Then Waited = Waited + 1
      If R = 2 Then Failed = Failed + 1
      Line = Line & " " & CStr(R)
    Next J
    If Verbose Then Console.WriteLine "wide " & Line
  Next I
  Loud = False
  Lo = 0
  Hi = 100000000
  Do While Hi - Lo > 1
    Middle = (Lo + Hi) \ 2
    If Try(Middle, 0, 2) = 0 Then Lo = Middle Else Hi = Middle
  Loop
  For I = Lo - 2 To Lo + 1
    Line = "i " & CStr(I) & ":"
    For J = 0 To 15
      R = Try(I, J, 2)
      If R = 0 Then PlainDone = PlainDone + 1 Else PlainFailed = PlainFailed + 1
      Line = Line & " " & CStr(R)
    Next J
    If Verbose Then Console.WriteLine "plain " & Line
  Next I
End Sub

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Sweep
  Worker = 0
End Function

Sub Report()
  Console.WriteLine "at once: " & IIf(AtOnce > 0, "yes", "no")
  Console.WriteLine "waited: " & IIf(Waited > 0, "yes", "no")
  Console.WriteLine "dives failed: " & CStr(Failed)
  Console.WriteLine "plains emptied at the limit: " & IIf((PlainDone > 0) And (PlainFailed > 0), "yes", "no")
  Console.WriteLine "wides ended: " & IIf(Ended = Made, "all", CStr(Made - Ended) & " missing")
  Console.WriteLine "smalls ended: " & IIf(SmallEnded = SmallMade, "all", CStr(SmallMade - SmallEnded) & " missing")
  Console.WriteLine "wrong texts: " & CStr(Bad)
  If Verbose Then Console.WriteLine "counts " & CStr(AtOnce) & " " & CStr(Waited) & " " & CStr(PlainDone) & " " & CStr(PlainFailed) & " " & CStr(Made)
End Sub

Sub Main()
  Dim T As LongPtr
  Dim Code As LongPtr
  Dim Attributes(0 To 15) As LongLong
  Console.Show
  Verbose = (InStr(Command$, "verbose") > 0)
  If InStr(Command$, "main") > 0 Then
    Sweep
  Else
    Console.WriteLine "init " & CStr(pthread_attr_init(Attributes(0)))
    Console.WriteLine "size " & CStr(pthread_attr_setstacksize(Attributes(0), 1048576))
    Console.WriteLine "create " & CStr(pthread_create(T, Attributes(0), AddressOf Worker, 1))
    Call pthread_join(T, Code)
    Call pthread_attr_destroy(Attributes(0))
  End If
  If LastError.Number = 12345 Then Console.WriteLine "never"
  Report
End Sub
