Attribute VB_Name = "Module1"
'Objects on 8 threads at once (T43): each thread makes 25,000 objects, 5,000 of them in pairs that hold each other
'(cycles), and all threads hold and let go of one shared object (the main thread's) at once, so its count goes up
'and down from every thread. While other threads run the program the cycle collector waits (owner, 2026-12-18), so
'after the threads exactly the 120,000 objects outside cycles have ended, and the shared object ends at the main
'thread's Set Nothing (no count lost). Then the main thread makes cycles of its own, the collector runs, and the threads'
'cycles end too.
Option Explicit

Private Const THREADS As Long = 8

Public Made As Long
Public Ended As Long
Private Common As Kid

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim A As Kid
  Dim B As Kid
  Dim C As Kid

  For Turn = 1 To 20000
    Set A = New Kid
    A.Name = "k" & Param & "-" & Turn
    Set B = Common
    If ((Turn Mod 4) = 0) Then
      'A cycle holds no shared object, so the shared object ends as soon as the threads and Main let it go.
      Set C = New Kid
      Set A.Partner = C
      Set C.Partner = A
      Set C = Nothing
    Else
      Set A.Held = Common
    End If
    Set A = Nothing
    Set B = Nothing
  Next Turn
End Function

Private Sub MakeCycle()
  Dim A As Kid
  Dim B As Kid

  Set A = New Kid
  Set B = New Kid
  Set A.Partner = B
  Set B.Partner = A
End Sub

Sub Main()
  Dim Index As Long
  Dim Before As Long

  Console.Show
  Set Common = New Kid
  If Not RunThreads(AddressOf Work, THREADS) Then
    Console.WriteLine "threads did not run"
    Exit Sub
  End If
  Console.WriteLine "made " & Made & " ended " & Ended
  Set Common = Nothing
  Console.WriteLine "shared ended " & Ended
  Before = Made
  For Index = 1 To 300000
    MakeCycle
  Next Index
  Console.WriteLine "made " & (Made - Before) & " collected " & (Ended >= (Made - 20000))
End Sub
