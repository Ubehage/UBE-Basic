Attribute VB_Name = "Module1"
'Format, CStr and dates on 8 threads at once (T43): each thread reads the regional settings itself and keeps its
'own caches (PerThread in Formatting.bas, Strings.bas' tables of powers). Each thread's result must be the one the
'main thread gets when it runs the same work alone.
Option Explicit

Private Const THREADS As Long = 8

Private Results(0 To 7) As String

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim Sum As LongLong
  Dim Text As String
  Dim Style As String

  For Turn = 1 To 4000
    Select Case (Turn Mod 4)
      Case 0
        Style = "#,##0.00"
      Case 1
        Style = "0.000E+00"
      Case 2
        Style = "Percent"
      Case Else
        Style = "dddd d mmmm yyyy hh:nn:ss"
    End Select
    If ((Turn Mod 4) = 3) Then
      Text = Format(DateSerial(1990 + (Turn Mod 50), 1 + (Turn Mod 12), 1 + (Turn Mod 28)) + ((Turn * Param) Mod 1000) / 1000, Style)
    Else
      Text = Format((Turn * 1.37) + (Param * 1000.25), Style)
    End If
    Text = Text & "|" & CStr((Turn + Param) / 7) & "|" & CStr(CDbl(Turn) * 1E+300) & "|" & Hex$(Turn * Param)
    Sum = Sum + Len(Text) + AscW(Mid$(Text, 1 + (Turn Mod Len(Text)), 1))
  Next Turn
  Results(Param) = CStr(Sum) & " " & Text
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
