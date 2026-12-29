'Reads Err after each library procedure of the test library (lib\Probe.bas), with the program's error 1234 (help
'context 77) in Err before each call: line, result, Err.Number, Err.HelpContext. Written with the system's own call,
'as the test library has no Strings.
Option Explicit

Private Declare PtrSafe Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare PtrSafe Function WriteFile Lib "kernel32" (ByVal File As LongPtr, ByVal Data As LongPtr, ByVal Count As Long, ByRef Written As Long, ByVal Overlapped As LongPtr) As Long

Private Bytes(0 To 99) As Byte
Private Used As Long
Private Line As Long

'Puts one character code.
Private Sub PutCode(ByVal Code As Long)
  Bytes(Used) = Code
  Used = (Used + 1)
End Sub

'Puts a whole number in digits, then a space.
Private Sub PutNumber(ByVal N As Long)
  Dim Digits(0 To 11) As Byte
  Dim Count As Long

  If (N < 0) Then
    PutCode 45
    N = (-N)
  End If
  Do
    Digits(Count) = (48 + (N Mod 10))
    Count = (Count + 1)
    N = (N \ 10)
  Loop While (N > 0)
  Do While (Count > 0)
    Count = (Count - 1)
    PutCode Digits(Count)
  Loop
  PutCode 32
End Sub

'Writes the line for result R: its number, R, Err.Number and Err.HelpContext.
Private Sub Report(ByVal R As Long)
  Dim Number As Long
  Dim Context As Long

  Number = Err.Number
  Context = Err.HelpContext
  Line = (Line + 1)
  Used = 0
  PutNumber Line
  PutNumber R
  PutNumber Number
  PutNumber Context
  PutCode 13
  PutCode 10
  Dim Written As Long
  Call WriteFile(GetStdHandle(-11), VarPtr(Bytes(0)), Used, Written, 0)
End Sub

Sub Main()
  Dim R As Long

  On Error Resume Next
  Err.Raise 1234: Err.HelpContext = 77: R = PrSuccess(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrFallOut(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrExitInHandler(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrResumeNext(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrResumeLabel(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrSecondOnError(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = 0: R = PrGoToZero(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = 0: R = PrErrorInHandler(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = 0: R = PrPassOn(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = 0: R = PrPassOnNoError(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrNested(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrNestedInHandler(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlways(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlwaysOwn(0): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlwaysRaise(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlwaysFirst(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlwaysAgain(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrAlwaysThenHandler(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrMixed(0): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrMixed(1): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = 0: R = PrMixed(2): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrReadFirst(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrReadWithoutError(): Report R
  Err.Raise 1234: Err.HelpContext = 77: R = PrResumeWithoutError(): Report R
  Err.Clear
  R = PrReadWithoutError(): Report R
  R = PrAlwaysOwn(0): Report R
End Sub
