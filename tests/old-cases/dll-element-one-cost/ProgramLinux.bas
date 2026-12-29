Attribute VB_Name = "Program"
Option Explicit

'An element of an array of a million Strings (and of a million records with a String) given ByRef to a DLL costs
'the same as a lone String: the DLL gets that one element (the owner's decision, 2026-12-20). An earlier 0.0.288
'copied the elements from it to the array's end for each call (about 60 ms each here). The program uses AddressOf,
'as a program with callbacks does. bsearch stands in for the DLL; with no elements it calls nothing back.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private Seen As Long

'Called back by bsearch.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Seen = (Seen + 1)
End Function

Sub Main()
  Dim D() As String
  Dim P() As Pair
  Dim I As Long
  Dim Started As Double
  Dim Took As Double

  Console.Show
  ReDim D(0 To 999999)
  ReDim P(0 To 999999)
  For I = 0 To 999999
    D(I) = "x"
    P(I).S = "y"
  Next I
  Call CallS(D(5), 0, 1, 8, AddressOf Proc)
  Started = Timer
  For I = 1 To 20
    Call CallS(D(0), 0, 0, 8, AddressOf Proc)
    Call CallR(P(0), 0, 0, 8, AddressOf Proc)
  Next I
  Took = (Timer - Started)
  If (Took < 0.2) Then Console.WriteLine "fast" Else Console.WriteLine "slow: " & Format$(Took, "0.000") & " s for 40 calls"
  Console.WriteLine CStr(Seen) & " [" & D(0) & "] [" & P(0).S & "]"
End Sub
