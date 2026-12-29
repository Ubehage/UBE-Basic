Attribute VB_Name = "Probe"
'A test library: procedures that read Err on every way through a handler or Resume Next. Each read must give what
'the same code gives in VB6; a library procedure is a built-in for library code too, so one that recovers keeps its
'caller's Err (PrNestedInHandler).
Option Explicit

'Raises error N.
Private Function Fails(ByVal N As Long) As Long
  Err.Raise N
End Function

'Raises error N one call further down.
Private Function DeepFails(ByVal N As Long) As Long
  DeepFails = Fails(N)
End Function

'Success, the handler never used: 1.
Public Function PrSuccess() As Long
  On Error GoTo Failed
  PrSuccess = 1
  Exit Function
Failed:
  PrSuccess = -1
End Function

'An error recovered by falling to the end of the handler: 2.
Public Function PrFallOut() As Long
  On Error GoTo Failed
  PrFallOut = Fails(9)
  Exit Function
Failed:
  PrFallOut = 2
End Function

'Exit Function in the handler: 3.
Public Function PrExitInHandler() As Long
  On Error GoTo Failed
  PrExitInHandler = Fails(9)
  Exit Function
Failed:
  PrExitInHandler = 3
  Exit Function
End Function

'Err read in the handler, then after Resume Next: 9 * 10 + 1000 = 1090.
Public Function PrResumeNext() As Long
  Dim Seen As Long
  On Error GoTo Failed
  PrResumeNext = Fails(9)
  PrResumeNext = ((Seen * 10) + 1000 + Err.Number)
  Exit Function
Failed:
  Seen = Err.Number
  Resume Next
End Function

'Err read after Resume label: 2000.
Public Function PrResumeLabel() As Long
  On Error GoTo Failed
  PrResumeLabel = Fails(9)
Again:
  PrResumeLabel = (2000 + Err.Number)
  Exit Function
Failed:
  Resume Again
End Function

'Err read after a second On Error, after a recovered error: 3000.
Public Function PrSecondOnError() As Long
  On Error GoTo Failed
  PrSecondOnError = Fails(9)
Again:
  On Error GoTo Other
  PrSecondOnError = (3000 + Err.Number)
  Exit Function
Failed:
  Resume Again
Other:
  PrSecondOnError = -3
End Function

'On Error GoTo 0, then an error that goes up: error 11, the result stays 4.
Public Function PrGoToZero() As Long
  On Error GoTo Failed
  PrGoToZero = 4
  On Error GoTo 0
  PrGoToZero = Fails(11)
  Exit Function
Failed:
  PrGoToZero = -4
End Function

'An error while the handler runs goes up: error 13.
Public Function PrErrorInHandler() As Long
  On Error GoTo Failed
  PrErrorInHandler = Fails(9)
  Exit Function
Failed:
  PrErrorInHandler = Fails(13)
End Function

'Passes a callee's error up whole: error 6.
Public Function PrPassOn() As Long
  On Error GoTo Failed
  PrPassOn = DeepFails(6)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Reaches its handler by GoTo, without an error, and raises Err.Number there: 0, so error 5 (VB6).
Public Function PrPassOnNoError() As Long
  On Error GoTo Failed
  GoTo Failed
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Two nested, both with handlers: the inner recovers, the outer succeeds and reads Err: 2.
Public Function PrNested() As Long
  On Error GoTo Failed
  PrNested = PrFallOut()
  PrNested = (PrNested + (Err.Number * 100))
  Exit Function
Failed:
  PrNested = -5
End Function

'The inner recovers inside the outer's handler, which then reads its own error 9: 902 (VB6, where PrFallOut is no
'built-in and its On Error clears Err: 2).
Public Function PrNestedInHandler() As Long
  On Error GoTo Failed
  PrNestedInHandler = Fails(9)
  Exit Function
Failed:
  PrNestedInHandler = PrFallOut()
  PrNestedInHandler = (PrNestedInHandler + (Err.Number * 100))
End Function

'Resume Next always on: a callee that raises, read after it: 9 * 10 + 7 = 97.
Public Function PrAlways() As Long
  On Error Resume Next
  PrAlways = Fails(9)
  PrAlways = ((Err.Number * 10) + 7)
End Function

'Resume Next always on: its own error (division by zero), read after it: 11.
Public Function PrAlwaysOwn(ByVal Zero As Long) As Long
  On Error Resume Next
  PrAlwaysOwn = (1 \ Zero)
  PrAlwaysOwn = Err.Number
End Function

'Resume Next always on: its own Err.Raise, read after it: 17.
Public Function PrAlwaysRaise() As Long
  On Error Resume Next
  Err.Raise 17
  PrAlwaysRaise = Err.Number
End Function

'Resume Next always on, read before any error: 100.
Public Function PrAlwaysFirst() As Long
  On Error Resume Next
  PrAlwaysFirst = (100 + Err.Number)
End Function

'Resume Next always on, a second On Error Resume Next after an error, then read: 200.
Public Function PrAlwaysAgain() As Long
  On Error Resume Next
  PrAlwaysAgain = Fails(9)
  On Error Resume Next
  PrAlwaysAgain = (200 + Err.Number)
End Function

'Resume Next always on, calling one with a handler after a callee raised: 2 + 900 = 902.
Public Function PrAlwaysThenHandler() As Long
  On Error Resume Next
  PrAlwaysThenHandler = Fails(9)
  PrAlwaysThenHandler = (PrFallOut() + (Err.Number * 100))
End Function

'A handler and Resume Next: success (4000), recovered first (4000), and an error that goes up (14, result 4000).
Public Function PrMixed(ByVal Mode As Long) As Long
  On Error GoTo Failed
  If (Mode = 1) Then PrMixed = Fails(9)
  On Error Resume Next
  PrMixed = Fails(9)
  PrMixed = (4000 + Err.Number - 9)
  On Error GoTo 0
  If (Mode = 2) Then PrMixed = Fails(14)
  Exit Function
Failed:
  PrMixed = -6
  Resume Next
End Function

'A handler, read before any error: 300.
Public Function PrReadFirst() As Long
  On Error GoTo Failed
  PrReadFirst = (300 + Err.Number)
  Exit Function
Failed:
  PrReadFirst = -7
End Function

'Reaches its handler label by GoTo, without an error, and reads Err there: 0.
Public Function PrReadWithoutError() As Long
  On Error GoTo Failed
  GoTo Failed
  Exit Function
Failed:
  PrReadWithoutError = Err.Number
End Function

'Resume without an error being handled is error 20, which reaches the handler: 20.
Public Function PrResumeWithoutError() As Long
  On Error GoTo Failed
  Resume Next
  Exit Function
Failed:
  PrResumeWithoutError = Err.Number
End Function
