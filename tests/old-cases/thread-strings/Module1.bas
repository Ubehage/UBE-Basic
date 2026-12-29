Attribute VB_Name = "Module1"
'Strings on 8 threads at once (T43): each thread joins, cuts, searches and replaces Strings of its own, which
'come from and go back to its own lists of free blocks (PerThread in Strings.bas) or the system's heap. Each
'thread's result must be the one the main thread gets when it runs the same work alone.
Option Explicit

Private Const THREADS As Long = 8

Private Results(0 To 7) As String

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim Text As String
  Dim Piece As String
  Dim Sum As LongLong
  Dim Parts() As String

  For Turn = 1 To 20000
    Piece = "t" & Param & "-" & Turn & String$((Turn Mod 40), "x")
    Text = Text & Piece
    If (Len(Text) > 3000) Then Text = Mid$(Text, 1500)
    Sum = Sum + Len(Replace(Piece, "-", "--")) + InStr(1, Text, Piece) + Asc(UCase$(Right$(Piece, 1)))
    If ((Turn Mod 100) = 0) Then
      Parts = Split(Text, "-")
      Sum = Sum + UBound(Parts) + Len(Join(Parts, "+"))
    End If
  Next Turn
  Results(Param) = CStr(Sum) & " " & Len(Text) & " " & Right$(Text, 12)
End Function

Function Main() As Long
  Dim Expected(0 To 7) As String
  Dim Index As Long
  Dim Same As Long

  For Index = 0 To (THREADS - 1)
    Call Work(Index)
    Expected(Index) = Results(Index)
    Results(Index) = ""
  Next Index
  If Not RunThreads(AddressOf Work, THREADS) Then
    Main = 1
    Exit Function
  End If
  For Index = 0 To (THREADS - 1)
    If (Results(Index) = Expected(Index)) And (Len(Expected(Index)) > 0) Then Same = Same + 1
  Next Index
  If (Same <> THREADS) Then Main = 2
End Function
