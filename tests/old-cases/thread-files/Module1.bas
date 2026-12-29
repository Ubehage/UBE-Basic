Attribute VB_Name = "Module1"
'Files on 8 threads at once (T43): each thread opens, writes, closes, opens again and reads back a file of its own
'under a number of its own, 20 times, while the others take and free their numbers (Files' lock). Each thread
'counts the lines it read back that are right; a file another thread's Open saw half made, or a number freed
'twice, would break that or crash.
Option Explicit

Private Const THREADS As Long = 8
Private Const LINES As Long = 500

Private Good(0 To 7) As Long

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim Index As Long
  Dim Number As Long
  Dim Name As String
  Dim Line As String

  Number = CLng(Param) + 1
  Name = "thread" & Param & ".txt"
  For Turn = 1 To 20
    Open Name For Output As #Number
    For Index = 1 To LINES
      Print #Number, "thread " & Param & " round " & Turn & " line " & Index
    Next Index
    Close #Number
    Open Name For Input As #Number
    Index = 0
    Do While Not EOF(Number)
      Line Input #Number, Line
      Index = Index + 1
      If (Line = ("thread " & Param & " round " & Turn & " line " & Index)) Then Good(Param) = Good(Param) + 1
    Loop
    Close #Number
  Next Turn
End Function

Sub Main()
  Dim Index As Long
  Dim Total As Long

  Console.Show
  If Not RunThreads(AddressOf Work, THREADS) Then
    Console.WriteLine "threads did not run"
    Exit Sub
  End If
  For Index = 0 To (THREADS - 1)
    Total = Total + Good(Index)
  Next Index
  Console.WriteLine "good lines " & Total & " of " & (THREADS * 20 * LINES)
  Console.WriteLine "free " & FreeFile()
End Sub
