Attribute VB_Name = "Program"
Option Explicit

'An array in a record that an element of a dynamic array gives (P(1).Items), passed to an array parameter, locks that
'array during the call: ReDim P is error 10 and A stays valid (0.0.288; until then P was given back under A). A record
'copied over the record holding the array, or Erase of a fixed array of such records, is no error (as VB6 for a
'ByRef element, dyn-type-lock): A then is the place's new array, which has no element 2.

Private Type Box
  N As Long
  S As String
  Items() As String
End Type

Private P() As Box
Private B As Box
Private Other As Box
Private F(0 To 2) As Box

Sub X(A() As String, ByVal K As Long)
  On Error Resume Next
  If (K = 1) Then ReDim P(0 To 3)
  If (K = 2) Then B = Other
  If (K = 3) Then Erase F
  If (K = 4) Then P(1) = Other
  Console.WriteLine CStr(K) & " err " & CStr(Err.Number)
  A(2) = String$(3, "x")
  Console.WriteLine CStr(K) & " [" & A(2) & "]"
End Sub

Sub Main()
  Dim I As Long
  Console.Show
  ReDim Other.Items(0 To 0)
  For I = 1 To 4
    ReDim P(0 To 2)
    ReDim P(1).Items(0 To 9)
    ReDim B.Items(0 To 9)
    ReDim F(1).Items(0 To 9)
    If (I = 1) Or (I = 4) Then X P(1).Items, I
    If (I = 2) Then X B.Items, I
    If (I = 3) Then X F(1).Items, I
  Next I
  Console.WriteLine "end"
End Sub
