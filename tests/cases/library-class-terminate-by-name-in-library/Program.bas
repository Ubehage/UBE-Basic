'Calls Keeper's Class_Terminate by name (the library's KeepEndKeeper does) with the program's error 1234 (help context 77) in Err, then
'releases the object (its Class_Terminate runs as it ends), then calls it once more with Err clear: line, what
'Class_Terminate read, Err.Number, Err.HelpContext. Written with the system's own call, as the test library has no Strings.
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
  Dim K As Keeper

  On Error Resume Next
  Set K = New Keeper
  Err.Raise 1234: Err.HelpContext = 77
  KeepEndKeeper K
  Report KeeperSeen
  KeeperSeen = 0
  Err.Raise 1234: Err.HelpContext = 77
  Set K = Nothing
  Report KeeperSeen
  Err.Clear
  KeeperSeen = 0
  Set K = New Keeper
  KeepEndKeeper K
  Report KeeperSeen
  Set K = Nothing
End Sub
