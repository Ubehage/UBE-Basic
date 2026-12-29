Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal Name As LongPtr, ByVal Value As LongPtr) As Long
Private Declare Function GetEnvironmentStringsW Lib "kernel32" () As LongPtr
Private Declare Function FreeEnvironmentStringsW Lib "kernel32" (ByVal Block As LongPtr) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal Text As LongPtr) As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Target As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

Private Sub Try(ByVal Title As String, V As Variant)
  Dim T As String
  On Error Resume Next
  T = Environ(V)
  If (Err.Number <> 0) Then
    Console.WriteLine Title & " err " & CStr(Err.Number)
  Else
    Console.WriteLine Title & " [" & T & "] " & CStr(VarType(Environ(V)))
  End If
End Sub

Private Sub SetVariable(ByVal Name As String, ByVal Value As String)
  Call SetEnvironmentVariableW(StrPtr(Name), StrPtr(Value))
End Sub

Sub Main()
  Dim Block As LongPtr
  Dim Start As LongPtr
  Dim Length As Long
  Dim Text As String
  Dim Count As Long
  Dim Hidden As Long
  Dim Wrong As Long

  Console.Show
  SetVariable "UBE_TEST_ONE", "first value"
  SetVariable "UBE_TEST_EMPTY", ""
  SetVariable "UBE_TEST_WIDE", "a" & ChrW$(&H3B1) & ChrW$(&H4E2D) & "b"
  SetVariable "=UBE:", "hidden"
  'Environ(N) is the N-th variable of the block, Windows' hidden ones (=...) left out.
  Block = GetEnvironmentStringsW()
  Start = Block
  Do
    Length = lstrlenW(Start)
    If (Length = 0) Then Exit Do
    Text = String$(Length, 0)
    RtlMoveMemory StrPtr(Text), Start, Length * 2
    Start = Start + (Length + 1) * 2
    If (Left$(Text, 1) = "=") Then
      Hidden = Hidden + 1
    Else
      Count = Count + 1
      If (Environ(Count) <> Text) Then Wrong = Wrong + 1
    End If
  Loop
  Call FreeEnvironmentStringsW(Block)
  Console.WriteLine "numbers " & (Count > 3) & " " & (Hidden > 0) & " " & CStr(Wrong) & " [" & Environ(Count + 1) & "] [" & Environ(100000) & "]"
  Try "name", "UBE_TEST_ONE"
  Try "lower", "ube_test_one"
  Try "spaced", "  UBE_TEST_ONE  "
  Try "tab", vbTab & "UBE_TEST_ONE"
  Try "empty value", "UBE_TEST_EMPTY"
  Try "missing", "UBE_NO_SUCH_THING"
  Try "prefix", "UBE_TEST"
  Try "hidden", "=UBE:"
  Try "blank", ""
  Try "spaces", "   "
  Try "zero", 0
  Try "minus", -1
  Try "null", Null
  Try "emptyvar", Empty
  Try "equals", "UBE_TEST_ONE=x"
  Try "numtext", "1"
  Console.WriteLine "half " & (Environ(1.5) = Environ(2)) & " " & (Environ(2.5) = Environ(2))
  Console.WriteLine "dollar [" & Environ$("UBE_TEST_ONE") & "]"
  Console.WriteLine "wide " & (Environ("UBE_TEST_WIDE") = "a" & ChrW$(&H3B1) & ChrW$(&H4E2D) & "b")
End Sub
