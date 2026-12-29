Attribute VB_Name = "Console"
'Writing to and reading from the console (owner, 2026-12-09: a library module Console). Text goes to standard
'output: to a console as it is (UTF-16, through Platform), to a pipe or a file as UTF-8 made here. It comes
'from standard input in the same two ways (the UTF-8 read here).
Option Explicit

'Input read and not used yet: UTF-16 units from a console (InUnits) or UTF-8 bytes from a pipe or a file
'(InBytes), InCount of them, the next at InPlace. InKind is 0 before the first read, 1 for a console, 2 for
'bytes. InEnded: nothing more can be read. InStarted: the first character was read (a byte-order mark there is
'skipped). A byte read ahead that belongs to the next character waits in InBack (InHasBack).
Private InUnits(0 To 4095) As Integer
Private InBytes(0 To 16383) As Byte
Private InCount As Long
Private InPlace As Long
Private InKind As Long
Private InEnded As Boolean
Private InStarted As Boolean
Private InBack As Long
Private InHasBack As Boolean

'Writes Text to standard output, without a line end.
Public Sub WriteText(ByVal Text As String)
  Call ConsoleWrite(Text, False)
End Sub

'Writes Text and a line end (CR LF on Windows) to standard output.
Public Sub WriteLine(ByVal Text As String)
  Call ConsoleWrite(Text, True)
End Sub

'Writes Text, and the system's line end when LineEnd is True. Output that cannot be written (a closed pipe,
'no standard output) is dropped.
Private Sub ConsoleWrite(ByRef Text As String, ByVal LineEnd As Boolean)
  Dim Ending As String

  If PlatformOutputIsConsole() Then
    Call PlatformWriteConsole(ConsoleAddress(Text), Len(Text))
    If LineEnd Then
      Ending = PlatformLineEnd()
      Call PlatformWriteConsole(ConsoleAddress(Ending), Len(Ending))
    End If
  Else
    Call ConsoleWriteUtf8(Text, LineEnd)
  End If
End Sub

'Returns the address of Text's characters (0 when it is empty).
Private Function ConsoleAddress(ByRef Text As String) As LongPtr
  Dim Address As LongPtr

  Call PlatformCopy(VarPtr(Address), VarPtr(Text), LenB(Address))
  ConsoleAddress = Address
End Function

'Writes Text (and the line end) as UTF-8, a piece at a time. A surrogate pair becomes one character of four
'bytes; a surrogate without its other half becomes U+FFFD, the replacement character.
Private Sub ConsoleWriteUtf8(ByRef Text As String, ByVal LineEnd As Boolean)
  Dim Units(0 To 4095) As Integer
  Dim Bytes(0 To 12299) As Byte
  Dim Ending As String
  Dim Part As Long
  Dim Address As LongPtr
  Dim Total As LongLong
  Dim Done As LongLong
  Dim Count As LongLong
  Dim Index As LongLong
  Dim Unit As Long
  Dim High As Long
  Dim Which As Long
  Dim Code As Long
  Dim First As Long
  Dim Second As Long
  Dim Used As Long

  For Part = 1 To 2
    If (Part = 1) Then
      Address = ConsoleAddress(Text)
      Total = Len(Text)
    Else
      If Not LineEnd Then Exit For
      Ending = PlatformLineEnd()
      Address = ConsoleAddress(Ending)
      Total = Len(Ending)
    End If
    Done = 0
    Do While (Done < Total)
      Count = (Total - Done)
      If (Count > 4096) Then Count = 4096
      Call PlatformCopy(VarPtr(Units(0)), (Address + (Done * 2)), (Count * 2))
      For Index = 0 To (Count - 1)
        Unit = (Units(Index) And &HFFFF&)
        'At most two characters come of one unit: a lone high surrogate before it, and the unit itself.
        First = -1
        Second = -1
        If (High <> 0) And (Unit >= &HDC00&) And (Unit <= &HDFFF&) Then
          First = (&H10000 + ((High - &HD800&) * 1024) + (Unit - &HDC00&))
          High = 0
        Else
          If (High <> 0) Then First = &HFFFD&
          High = 0
          If (Unit >= &HD800&) And (Unit <= &HDBFF&) Then
            High = Unit
          ElseIf (Unit >= &HDC00&) And (Unit <= &HDFFF&) Then
            Second = &HFFFD&
          Else
            Second = Unit
          End If
        End If
        For Which = 1 To 2
          If (Which = 1) Then Code = First Else Code = Second
          If (Code >= 0) Then
            If (Code < &H80&) Then
              Bytes(Used) = Code
              Used = (Used + 1)
            ElseIf (Code < &H800&) Then
              Bytes(Used) = (&HC0& Or (Code \ 64))
              Bytes(Used + 1) = (&H80& Or (Code And 63))
              Used = (Used + 2)
            ElseIf (Code < &H10000) Then
              Bytes(Used) = (&HE0& Or (Code \ 4096))
              Bytes(Used + 1) = (&H80& Or ((Code \ 64) And 63))
              Bytes(Used + 2) = (&H80& Or (Code And 63))
              Used = (Used + 3)
            Else
              Bytes(Used) = (&HF0& Or (Code \ 262144))
              Bytes(Used + 1) = (&H80& Or ((Code \ 4096) And 63))
              Bytes(Used + 2) = (&H80& Or ((Code \ 64) And 63))
              Bytes(Used + 3) = (&H80& Or (Code And 63))
              Used = (Used + 4)
            End If
          End If
        Next Which
        If (Used > 12288) Then
          Call PlatformWriteBytes(VarPtr(Bytes(0)), Used)
          Used = 0
        End If
      Next Index
      Done = (Done + Count)
    Loop
  Next Part
  If (High <> 0) Then
    Bytes(Used) = &HEF&
    Bytes(Used + 1) = &HBF&
    Bytes(Used + 2) = &HBD&
    Used = (Used + 3)
  End If
  If (Used > 0) Then Call PlatformWriteBytes(VarPtr(Bytes(0)), Used)
End Sub

'Reads a line from standard input and returns it without its line end (LF, or CR LF; a CR without an LF after
'it is part of the line). The last line may have no line end. Past the end of the input it is error 62 (VB6:
'Input past end of file).
Public Function ReadLine() As String
  Dim Units(0 To 4095) As Integer
  Dim Used As Long
  Dim Line As String
  Dim Piece As String
  Dim Code As Long
  Dim Got As Boolean
  Dim Finished As Boolean
  Dim PendingReturn As Boolean

  Do
    Code = ConsoleNextCode()
    If (Code < 0) And (Not Got) Then Err.Raise 62
    Finished = ((Code < 0) Or (Code = 10))
    If Not Finished Then
      Got = True
      If PendingReturn Then
        Units(Used) = 13
        Used = (Used + 1)
        PendingReturn = False
      End If
      If (Code = 13) Then
        PendingReturn = True
      ElseIf (Code >= &H10000) Then
        Code = (Code - &H10000)
        Units(Used) = ((&HD800& + (Code \ 1024)) - 65536)
        Units(Used + 1) = ((&HDC00& + (Code And 1023)) - 65536)
        Used = (Used + 2)
      ElseIf (Code >= 32768) Then
        Units(Used) = (Code - 65536)
        Used = (Used + 1)
      Else
        Units(Used) = Code
        Used = (Used + 1)
      End If
    End If
    If Finished Or (Used > 4090) Then
      If Finished And PendingReturn And (Code < 0) Then
        Units(Used) = 13
        Used = (Used + 1)
      End If
      If (Used > 0) Then
        Piece = String$(Used, 0)
        Call PlatformCopy(ConsoleAddress(Piece), VarPtr(Units(0)), (Used * 2))
        Line = Line & Piece
        Used = 0
      End If
    End If
  Loop Until Finished
  ReadLine = Line
End Function

'Returns True when standard input has nothing more to read. From a console it waits until a line is typed;
'Ctrl+Z at the start of a line ends the input there.
Public Function AtEnd() As Boolean
  If InHasBack Then Exit Function
  If (InPlace < InCount) Then Exit Function
  AtEnd = Not ConsoleFill()
End Function

'Returns the next character of standard input (a code point; from a console a UTF-16 unit), or -1 at the end.
'Broken UTF-8 gives U+FFFD: a byte that cannot start a character, a lead byte whose followers are missing (the
'byte that is not a follower is read again as the next character), and a sequence for a surrogate, an
'overlong form or a code above U+10FFFF.
Private Function ConsoleNextCode() As Long
  Dim First As Long
  Dim Following As Long
  Dim Count As Long
  Dim Least As Long
  Dim Code As Long
  Dim Index As Long

  If (InKind = 0) Then
    If PlatformInputIsConsole() Then InKind = 1 Else InKind = 2
  End If
  If (InKind = 1) Then
    If (InPlace >= InCount) Then
      If Not ConsoleFill() Then
        ConsoleNextCode = -1
        Exit Function
      End If
    End If
    ConsoleNextCode = (InUnits(InPlace) And &HFFFF&)
    InPlace = (InPlace + 1)
    Exit Function
  End If
  Do
    First = ConsoleNextByte()
    If (First < 0) Then
      ConsoleNextCode = -1
      Exit Function
    End If
    Count = 0
    Least = 0
    If (First < &H80&) Then
      Code = First
    ElseIf (First >= &HC2&) And (First <= &HDF&) Then
      Code = (First And &H1F&)
      Count = 1
      Least = &H80&
    ElseIf (First >= &HE0&) And (First <= &HEF&) Then
      Code = (First And &HF&)
      Count = 2
      Least = &H800&
    ElseIf (First >= &HF0&) And (First <= &HF4&) Then
      Code = (First And 7)
      Count = 3
      Least = &H10000
    Else
      Code = &HFFFD&
    End If
    For Index = 1 To Count
      Following = ConsoleNextByte()
      If (Following < 0) Or ((Following And &HC0&) <> &H80&) Then
        If (Following >= 0) Then
          InBack = Following
          InHasBack = True
        End If
        Code = &HFFFD&
        Least = 0
        Exit For
      End If
      Code = ((Code * 64) Or (Following And 63))
    Next Index
    If (Code < Least) Or ((Code >= &HD800&) And (Code <= &HDFFF&)) Or (Code > &H10FFFF) Then Code = &HFFFD&
    If InStarted Or (Code <> &HFEFF&) Then Exit Do
    InStarted = True
  Loop
  InStarted = True
  ConsoleNextCode = Code
End Function

'Returns the next byte of standard input, or -1 at the end.
Private Function ConsoleNextByte() As Long
  If InHasBack Then
    InHasBack = False
    ConsoleNextByte = InBack
    Exit Function
  End If
  If (InPlace >= InCount) Then
    If Not ConsoleFill() Then
      ConsoleNextByte = -1
      Exit Function
    End If
  End If
  ConsoleNextByte = InBytes(InPlace)
  InPlace = (InPlace + 1)
End Function

'Reads the next piece of standard input; returns False when there is none (and never reads again).
Private Function ConsoleFill() As Boolean
  If InEnded Then Exit Function
  If (InKind = 0) Then
    If PlatformInputIsConsole() Then InKind = 1 Else InKind = 2
  End If
  If (InKind = 1) Then
    InCount = PlatformReadConsole(VarPtr(InUnits(0)), 4096)
    If (InCount > 0) Then
      If (InUnits(0) = 26) Then InCount = 0
    End If
  Else
    InCount = PlatformReadBytes(VarPtr(InBytes(0)), 16384)
  End If
  InPlace = 0
  If (InCount <= 0) Then
    InCount = 0
    InEnded = True
  Else
    ConsoleFill = True
  End If
End Function

'Returns the last key pressed, or "" when none is waiting; it never waits (owner, 2026-12-09; QBasic's INKEY$).
'A key without a character (an arrow, F1) is ChrW$(0) and its scan code, as in QBasic (up is ChrW$(0) & "H").
'From a pipe or a file each character is a key, and "" is the end.
Public Function InKey() As String
  Dim Ended As Boolean

  InKey = ConsoleKey(False, Ended)
End Function

'Waits for a key and returns it, as InKey does. Past the end of the input it is error 62.
Public Function ReadKey() As String
  Dim Ended As Boolean
  Dim Key As String

  Key = ConsoleKey(True, Ended)
  If Ended Then Err.Raise 62
  ReadKey = Key
End Function

'Returns the next key (for InKey and ReadKey): from the console's keys, or the next character of a pipe, a
'file or a console line read before. Ended is True when there is none and none can come.
Private Function ConsoleKey(ByVal Wait As Boolean, ByRef Ended As Boolean) As String
  Dim Code As Long

  If (InKind = 0) Then
    If PlatformInputIsConsole() Then InKind = 1 Else InKind = 2
  End If
  If (InKind = 1) And (InPlace >= InCount) Then
    Code = PlatformReadKey(Wait)
    If (Code < 0) Then
      Ended = Wait
    ElseIf (Code >= &H10000) Then
      ConsoleKey = ChrW$(0) & ChrW$(Code - &H10000)
    Else
      ConsoleKey = ChrW$(Code)
    End If
    Exit Function
  End If
  Code = ConsoleNextCode()
  If (Code < 0) Then
    Ended = True
  ElseIf (Code >= &H10000) Then
    Code = (Code - &H10000)
    ConsoleKey = ChrW$(&HD800& + (Code \ 1024)) & ChrW$(&HDC00& + (Code And 1023))
  Else
    ConsoleKey = ChrW$(Code)
  End If
End Function

'Sets the colors of the text written from now on (owner, 2026-12-09; QBasic's COLOR): Fore for the text, Back
'for the background, each one of QBasic's 16 numbers: 0 black, 1 blue, 2 green, 3 cyan, 4 red, 5 magenta, 6
'brown, 7 white, and 8 to 15 their bright forms (8 gray, 14 yellow, 15 bright white). Another number is
'error 5. Output to a pipe or a file gets no colors.
Public Sub Color(ByVal Fore As Long, ByVal Back As Long)
  If (Fore < 0) Or (Fore > 15) Or (Back < 0) Or (Back > 15) Then Err.Raise 5
  Call PlatformSetColors(Fore, Back)
End Sub

'Goes back to the colors the console had before the first Color.
Public Sub ResetColor()
  Call PlatformResetColors
End Sub
