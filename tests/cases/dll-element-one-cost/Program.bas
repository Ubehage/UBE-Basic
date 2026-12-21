Attribute VB_Name = "Program"
Option Explicit

'An element of an array of a million Strings (and of a million records with a String) given ByRef to a DLL costs
'the same as a lone String: the DLL gets that one element (the owner's decision, 2026-12-20). An earlier 0.0.288
'copied the elements from it to the array's end for each call (about 60 ms each here). The program uses AddressOf,
'as a program with callbacks does. CallWindowProcW stands in for the DLL; DefWindowProcW does nothing with it.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal Module As LongPtr, ByVal Name As String) As LongPtr

Private Seen As Long

'Called back by CallWindowProcW.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Seen = (Seen + 1)
End Function

Sub Main()
  Dim D() As String
  Dim P() As Pair
  Dim I As Long
  Dim Started As Double
  Dim Took As Double
  Dim Idle As LongPtr
  Dim Name As String

  Console.Show
  ReDim D(0 To 999999)
  ReDim P(0 To 999999)
  For I = 0 To 999999
    D(I) = "x"
    P(I).S = "y"
  Next I
  'A procedure that does nothing with what it gets: DefWindowProcW with message 0 (WM_NULL).
  Name = StrConv("DefWindowProcW", vbFromUnicode)
  Idle = GetProcAddress(GetModuleHandleW(StrPtr("user32")), Name)
  Call CallS(AddressOf Proc, 0, 1, D(5), 0)
  Started = Timer
  For I = 1 To 20
    Call CallS(Idle, 0, 0, D(0), 0)
    Call CallR(Idle, 0, 0, P(0), 0)
  Next I
  Took = (Timer - Started)
  If (Took < 0.2) Then Console.WriteLine "fast" Else Console.WriteLine "slow: " & Format$(Took, "0.000") & " s for 40 calls"
  Console.WriteLine CStr(Seen) & " [" & D(0) & "] [" & P(0).S & "]"
End Sub
