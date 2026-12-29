Attribute VB_Name = "Module1"
'Console output on 8 threads at once (T43): each thread writes 300 lines, the same text in pieces and whole
'lines. ConsoleStream's lock keeps each statement's text whole, so the output is 2,400 copies of one line between
'the main thread's first and last, whatever order the threads take.
Option Explicit

Private Const THREADS As Long = 8

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long

  For Turn = 1 To 300
    If ((Turn Mod 2) = 0) Then
      Console.WriteLine "the same line from every thread: " & String$(60, "x") & " 0123456789"
    Else
      Console.WriteLine "the same line from every thread: " & String$(60, "x") & " " & "0123456789"
    End If
  Next Turn
End Function

Sub Main()
  Console.Show
  Console.WriteLine "first"
  If Not RunThreads(AddressOf Work, THREADS) Then Console.WriteLine "threads did not run"
  Console.WriteLine "last"
End Sub
