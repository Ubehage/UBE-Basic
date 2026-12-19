Attribute VB_Name = "Program"
'Arguments for a Declare's ParamArray 1000000 times leave no memory behind (0.0.275): a new String, a Variant
'holding a String, and a call that fails (Null after a new String: error 94, the String freed by the statement's
'error exit). Exit 7: every call gave the length expected (strlen sees the first UTF-16 unit only).
Option Explicit

Private Declare Function LengthAny Lib "libc.so.6" Alias "strlen" (ParamArray Args()) As Long

Function Main() As Long
  Dim I As Long
  Dim V As Variant
  Dim N As Long
  Dim Wrong As Long

  On Error Resume Next
  For I = 1 To 1000000
    If (LengthAny("x" & CStr(I)) <> (1)) Then Wrong = (Wrong + 1)
    V = "yy" & CStr(I)
    If (LengthAny(V) <> (1)) Then Wrong = (Wrong + 1)
    V = Null
    N = LengthAny("z" & CStr(I), V)
    If (Err.Number <> 94) Then Wrong = (Wrong + 1)
    Err.Clear
  Next I
  If (Wrong = 0) Then Main = 7
End Function
