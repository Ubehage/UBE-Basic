'Linux's version. Linux has no SetEnvironmentVariableW: the program starts itself again (execve of /proc/self/exe,
'with the argument "child") with its own environment plus the test's variables, UTF-8 as Linux has them, and a
'hidden name "=UBE:" (Linux allows any text in the environment it gives a program). The child checks Environ as the
'Windows version does: by name (spaces around it not counted, a tab is part of it, "" when none, an empty name error
'5, hidden names =... never found), by number (rounded half to even, hidden ones left out, "" past the last, 0 or
'below error 5; compared with libc's environ list, found with dlsym, in GetEnvironmentStringsW's place), Null error
'94, Unicode text. Linux's own: names differ in upper and lower case (LANGUAGE.md "Linux"), so "lower" finds nothing.
'Last, a variable the program sets itself with setenv (SetEnvironmentVariableW's place) is found by Environ, as on
'Windows.
Option Explicit

Private Declare Function execve Lib "libc.so.6" (ByVal Path As String, ByVal Arguments As LongPtr, ByVal Environment As LongPtr) As Long
Private Declare Function dlsym Lib "libc.so.6" (ByVal Library As LongPtr, ByVal Name As String) As LongPtr
Private Declare Function strlen Lib "libc.so.6" (ByVal Text As LongPtr) As LongPtr
Private Declare Function setenv Lib "libc.so.6" (ByVal Name As String, ByVal Value As String, ByVal Overwrite As Long) As Long
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Target As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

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

'Returns Text's UTF-8 bytes, one byte to a character (characters of the Basic Multilingual Plane).
Private Function Utf8(ByVal Text As String) As String
  Dim I As Long
  Dim Code As Long
  For I = 1 To Len(Text)
    Code = (AscW(Mid$(Text, I, 1)) And &HFFFF&)
    If (Code < &H80&) Then
      Utf8 = Utf8 & ChrW$(Code)
    ElseIf (Code < &H800&) Then
      Utf8 = Utf8 & ChrW$(&HC0& Or (Code \ 64)) & ChrW$(&H80& Or (Code And 63))
    Else
      Utf8 = Utf8 & ChrW$(&HE0& Or (Code \ 4096)) & ChrW$(&H80& Or ((Code \ 64) And 63)) & ChrW$(&H80& Or (Code And 63))
    End If
  Next I
End Function

'Returns the C text (bytes up to a 0) at Address, one byte to a character.
Private Function BytesAt(ByVal Address As LongPtr) As String
  Dim Length As LongPtr
  Dim B() As Byte
  Dim I As Long
  Length = strlen(Address)
  If (Length = 0) Then Exit Function
  ReDim B(0 To (Length - 1)) As Byte
  CopyBytes VarPtr(B(0)), Address, Length
  For I = 0 To (Length - 1)
    BytesAt = BytesAt & ChrW$(B(I))
  Next I
End Function

'Starts the program again with the argument "child" and the program's environment plus the test's variables.
Private Sub StartChild()
  Dim Texts() As String
  Dim Count As Long
  Dim Total As Long
  Dim Block() As Byte
  Dim Pointers() As LongPtr
  Dim Arguments(0 To 2) As LongPtr
  Dim Path As String
  Dim Child As String
  Dim I As Long
  Dim J As Long
  Dim Place As Long

  Do While (Environ(Count + 1) <> "")
    Count = (Count + 1)
  Loop
  ReDim Texts(0 To (Count + 3)) As String
  For I = 1 To Count
    Texts(I - 1) = Utf8(Environ(I))
  Next I
  Texts(Count) = "UBE_TEST_ONE=first value"
  Texts(Count + 1) = "UBE_TEST_EMPTY="
  Texts(Count + 2) = Utf8("UBE_TEST_WIDE=a" & ChrW$(&H3B1) & ChrW$(&H4E2D) & "b")
  Texts(Count + 3) = "=UBE:=hidden"
  For I = 0 To (Count + 3)
    Total = (Total + Len(Texts(I)) + 1)
  Next I
  ReDim Block(0 To Total) As Byte
  ReDim Pointers(0 To (Count + 4)) As LongPtr
  For I = 0 To (Count + 3)
    Pointers(I) = (VarPtr(Block(0)) + Place)
    For J = 1 To Len(Texts(I))
      Block(Place) = AscW(Mid$(Texts(I), J, 1))
      Place = (Place + 1)
    Next J
    Place = (Place + 1)
  Next I
  Path = StrConv("/proc/self/exe", vbFromUnicode)
  Child = StrConv("child", vbFromUnicode)
  Arguments(0) = StrPtr(Path)
  Arguments(1) = StrPtr(Child)
  Call execve(Path, VarPtr(Arguments(0)), VarPtr(Pointers(0)))
  Console.WriteLine "execve failed: " & CStr(Err.LastDllError)
End Sub

Sub Main()
  Dim List As LongPtr
  Dim Entry As LongPtr
  Dim Text As String
  Dim Count As Long
  Dim Hidden As Long
  Dim Wrong As Long
  Dim Index As Long

  Console.Show
  If (Command$ <> "child") Then
    StartChild
    Exit Sub
  End If
  'Environ(N) is the N-th variable of libc's environ list, the hidden ones (=...) left out.
  List = PeekLongLong(dlsym(0, StrConv("environ", vbFromUnicode)))
  Do
    Entry = PeekLongLong(List + (Index * 8))
    If (Entry = 0) Then Exit Do
    Index = (Index + 1)
    Text = BytesAt(Entry)
    If (Left$(Text, 1) = "=") Then
      Hidden = Hidden + 1
    Else
      Count = Count + 1
      If (Utf8(Environ(Count)) <> Text) Then Wrong = Wrong + 1
    End If
  Loop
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
  Call setenv(StrConv("UBE_TEST_LATER", vbFromUnicode), StrConv("set later", vbFromUnicode), 1)
  Console.WriteLine "set by the program [" & Environ("UBE_TEST_LATER") & "]"
End Sub
