'AddressOf (T42), Linux's version (Linux has no user32): callbacks from the C library. qsort sorts with the
'program's compare procedure (ByRef parameters: the addresses of two elements), up and down; bsearch finds with it.
Option Explicit

Private Declare Sub qsort Lib "libc.so.6" (ByRef First As Long, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
Private Declare Function bsearch Lib "libc.so.6" (ByRef Key As Long, ByRef First As Long, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private Compares As Long

Private Function Upward(ByRef A As Long, ByRef B As Long) As Long
  Compares = Compares + 1
  If A < B Then
    Upward = -1
  ElseIf A > B Then
    Upward = 1
  End If
End Function

Private Function Downward(ByRef A As Long, ByRef B As Long) As Long
  Downward = B - A
End Function

Private Function Listed(Values() As Long) As String
  Dim I As Long
  For I = 0 To 9
    Listed = Listed & " " & Values(I)
  Next I
End Function

Function Main() As Long
  Dim Values(0 To 9) As Long
  Dim I As Long
  Dim Key As Long
  Dim Found As LongPtr
  Console.Show
  For I = 0 To 9
    Values(I) = ((I * 7) Mod 10) * 3
  Next I
  Call qsort(Values(0), 10, 4, AddressOf Upward)
  Console.WriteLine "up" & Listed(Values) & " " & (Compares > 0)
  Key = 21
  Found = bsearch(Key, Values(0), 10, 4, AddressOf Upward)
  Console.WriteLine "found " & ((Found - VarPtr(Values(0))) \ 4)
  Key = 22
  Console.WriteLine "missing " & bsearch(Key, Values(0), 10, 4, AddressOf Upward)
  Call qsort(Values(0), 10, 4, AddressOf Downward)
  Console.WriteLine "down" & Listed(Values) & " " & Err.Number
End Function
