Attribute VB_Name = "Module1"
Option Explicit

'The Class_Initialize of an As New element of a dynamic array fails (Err.Raise 5) while the array is locked for it
'(0.0.288): the statement fails with error 5, the array is unlocked again (a ReDim after it works) and nothing else
'is touched. 0.0.287 and the reviewed 0.0.288 left the array locked (the error
'exit did not know the lock's slot), so every later ReDim of it failed. 1000 rounds, then the heap is checked.

Public Fail As Boolean
Public A() As New Kid

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim Code As Long
  Dim Got As String
  Dim T1 As String
  Dim T2 As String
  Console.Show
  For I = 1 To 1000
    ReDim A(1 To 2)
    Fail = True
    On Error Resume Next
    Got = "none"
    Got = A(1).Name
    Code = Err.Number
    Err.Clear
    ReDim A(1 To 3)
    If (Err.Number <> 0) Then Code = (Code + 100)
    On Error GoTo 0
    Fail = False
    If (Code <> 5) Or (Got <> "none") Or (A(2).Name <> "kid") Or (UBound(A) <> 3) Then Bad = (Bad + 1)
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad) & ", last " & CStr(Code)
  'The heap is whole: Strings made now do not share blocks, and many more are made and freed.
  T1 = String$(5, "a")
  T2 = String$(5, "b")
  For I = 1 To 100000
    T1 = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "shared " & CStr(StrPtr(T1) = StrPtr(T2)) & " " & CStr(Len(T1)) & " [" & T2 & "]"
End Sub
