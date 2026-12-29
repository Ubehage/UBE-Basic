Attribute VB_Name = "Module1"
'Linux's Module1 of perthread-threads (see Module1.bas): pthread_create and pthread_join.
Option Explicit

Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private Sub RunThread(ByVal Param As Long, ByVal Name As String)
  Dim Thread As LongPtr
  Dim Code As LongPtr
  Call pthread_create(Thread, 0, AddressOf Work, Param)
  Call pthread_join(Thread, Code)
  Console.WriteLine Name & " " & Code & " seen " & Seen & " " & Report & " ended " & Ended
End Sub

Sub Main()
  Console.Show
  Count = 100
  Text = "main"
  Console.WriteLine "main " & Count & " " & Text & " " & Err.Number
  RunThread 7, "first"
  RunThread 9, "second"
  Console.WriteLine "main " & Count & " " & Text & " " & Err.Number & " " & LastError.Number
End Sub
