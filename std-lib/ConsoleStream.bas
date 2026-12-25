Attribute VB_Name = "ConsoleStream"
'Standard output and standard input, for the Console class (Console.cls), whose objects all share them, on every
'thread. Text goes to standard output: to a console as it is (UTF-16, through Platform), to a pipe or a file as
'UTF-8 made here. It comes from standard input in the same two ways (the UTF-8 read here). Two locks keep threads
'apart (T43): OutputLock for the output, its colors and the console's opening and closing, InputLock for the
'input, so a thread waiting for a line does not stop another's output. A locked part never raises an error: it is left first (StreamReadLine's
'handler, ConsoleKey makes its String after it). StreamOpen and StreamClose take OutputLock, then InputLock, when
'the console comes or goes; nothing takes them the other way round.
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

'How many Console objects are shown (StreamOpen), and whether the console window was opened for them.
Private ShownCount As Long
Private Opened As Boolean

'The colors of the text written from now on (StreamColor): -1 the terminal's own (Linux does not say which),
'QBasic's 0 to 15, or COLOR_RGB plus an RGB value. Read from the system (PlatformCurrentColors) at the first
'color, and again after StreamResetColor or when the console came anew (ColorsKnown False).
Private ForeNow As Long
Private BackNow As Long
Private ColorsKnown As Boolean

'The system's line end (PlatformLineEnd), read at the first line written and kept, so writing a line makes no
'String.
Private LineEndText As String

'True while StreamUnhandledError writes, under OutputLock: ConsoleWriteUtf8 then writes to standard error.
Private ToStandardError As Boolean

'Marks a color that is an RGB value, for PlatformSetColors (bit 24, above every RGB value).
Private Const COLOR_RGB As Long = &H1000000

'The locks (LockEnter): 0 free, 1 taken.
Private OutputLock As Long
Private InputLock As Long

'A Console object is shown: the first makes sure there is a console (PlatformOpenConsole), which in a windowed
'program started on its own opens a window.
Public Sub StreamOpen()
  'Resume Next: OutputLock and InputLock are always left, whatever fails between.
  On Error Resume Next
  LockEnter VarPtr(OutputLock)
  If (ShownCount = 0) Then
    'A new console changes the input too; no thread reads now, as no Console is shown.
    LockEnter VarPtr(InputLock)
    Opened = PlatformOpenConsole()
    ColorsKnown = False
    LockLeave VarPtr(InputLock)
  End If
  ShownCount = (ShownCount + 1)
  LockLeave VarPtr(OutputLock)
End Sub

'A Console object is closed (or ends): after the last, a window opened for them closes, and what was read from
'it is forgotten.
Public Sub StreamClose()
  'Resume Next: OutputLock and InputLock are always left, whatever fails between.
  On Error Resume Next
  LockEnter VarPtr(OutputLock)
  If (ShownCount = 0) Then
    LockLeave VarPtr(OutputLock)
    Exit Sub
  End If
  ShownCount = (ShownCount - 1)
  If ((ShownCount = 0) And Opened) Then
    LockEnter VarPtr(InputLock)
    Call PlatformCloseConsole
    Opened = False
    InCount = 0
    InPlace = 0
    InKind = 0
    InEnded = False
    InStarted = False
    InHasBack = False
    LockLeave VarPtr(InputLock)
  End If
  LockLeave VarPtr(OutputLock)
End Sub

'Writes Text, and the system's line end when LineEnd is True, and returns 0. Output that cannot be written (a
'closed pipe, no standard output) is dropped. Without memory for the line end, the first time: returns 7, and
'nothing is written. It returns the error instead of raising it, and its first statement is On Error Resume Next,
'which in the library keeps the caller's Err when it succeeds, so Console's members can pass the error up and
'leave Err alone when they succeed.
Public Function StreamWrite(ByRef Text As String, ByVal LineEnd As Boolean) As Long
  'Resume Next: OutputLock is always left; a line end that could not be made (no memory) is 7, returned.
  On Error Resume Next
  LockEnter VarPtr(OutputLock)
  If LineEnd Then
    If (Len(LineEndText) = 0) Then LineEndText = PlatformLineEnd()
    If (Len(LineEndText) = 0) Then
      LockLeave VarPtr(OutputLock)
      StreamWrite = 7
      Exit Function
    End If
  End If
  If PlatformOutputIsConsole() Then
    Call PlatformWriteConsole(ConsoleAddress(Text), Len(Text))
    If LineEnd Then Call PlatformWriteConsole(ConsoleAddress(LineEndText), Len(LineEndText))
  Else
    Call ConsoleWriteUtf8(Text, LineEnd)
  End If
  LockLeave VarPtr(OutputLock)
End Function

'Returns the address of Text's characters (0 when it is empty).
Private Function ConsoleAddress(ByRef Text As String) As LongPtr
  Dim Address As LongPtr

  Call PlatformCopy(VarPtr(Address), VarPtr(Text), LenB(Address))
  ConsoleAddress = Address
End Function

'Writes Text (and the line end, LineEndText) as UTF-8, a piece at a time. A surrogate pair becomes one character
'of four bytes; a surrogate without its other half becomes U+FFFD, the replacement character.
Private Sub ConsoleWriteUtf8(ByRef Text As String, ByVal LineEnd As Boolean)
  Dim Units(0 To 4095) As Integer
  Dim Bytes(0 To 12299) As Byte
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
  Dim Other As Long
  Dim Used As Long

  For Part = 1 To 2
    If (Part = 1) Then
      Address = ConsoleAddress(Text)
      Total = Len(Text)
    Else
      If Not LineEnd Then Exit For
      Address = ConsoleAddress(LineEndText)
      Total = Len(LineEndText)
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
        Other = -1
        If (High <> 0) And (Unit >= &HDC00&) And (Unit <= &HDFFF&) Then
          First = (&H10000 + ((High - &HD800&) * 1024) + (Unit - &HDC00&))
          High = 0
        Else
          If (High <> 0) Then First = &HFFFD&
          High = 0
          If (Unit >= &HD800&) And (Unit <= &HDBFF&) Then
            High = Unit
          ElseIf (Unit >= &HDC00&) And (Unit <= &HDFFF&) Then
            Other = &HFFFD&
          Else
            Other = Unit
          End If
        End If
        For Which = 1 To 2
          If (Which = 1) Then Code = First Else Code = Other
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
          ConsoleWriteBytes VarPtr(Bytes(0)), Used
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
  If (Used > 0) Then ConsoleWriteBytes VarPtr(Bytes(0)), Used
End Sub

'Writes Count bytes from Address made by ConsoleWriteUtf8: to standard error while ToStandardError is True, else to
'standard output.
Private Sub ConsoleWriteBytes(ByVal Address As LongPtr, ByVal Count As LongLong)
  If ToStandardError Then
    PlatformWriteErrorBytes Address, Count
  Else
    PlatformWriteBytes Address, Count
  End If
End Sub

'Writes "Run-time error <number>: <description>" and the line end to standard error as UTF-8, for an error that
'nothing handled: one that left Main, a callback or a Class_Terminate (the compiler's @ube.unhandled calls it before
'the program ends with exit code 1; 0.0.300). Err is as the error left it. Title is the address of the program's name
'(its characters and a 0, a constant of the program; 0 when it has none). Windowed: the program is a windowed one (the
'compiler gives it as a constant, so a console program carries no code for the box). Number and OwnText: the error, as
'@ube.unhandled reads it from Err (Err itself reads 0 here after the On Error, as in VB6): its number and the address
'of the program's own description, or 0 for none (then the standard text of the number). A windowed program with no standard
'error (started on its own), or whose standard error is a console window it opened itself (Console.Show: that window
'closes as the program ends), shows the message in a box instead, as VB6 does (ConsoleErrorBox; PlatformErrorShowsBox).
'Nothing here makes a String, so the message comes also with the memory full: the fixed texts are put together from
'their character codes (ConsolePutCodes; a literal would be copied), the number's digits are made here, and the line
'end is written by Platform. The program's own description is used where it is (Text borrows it, and lets go of it
'before it ends); the standard text is a copy, and without memory for it the line is "Run-time error <number>" alone,
'except for error 7, whose own text "Out of memory" is made from its codes too. It never raises an error and keeps Err
'(Resume Next is always on).
Public Sub StreamUnhandledError(ByVal Title As LongPtr, ByVal Windowed As Boolean, ByVal Number As Long, ByVal OwnText As LongPtr)
  On Error Resume Next
  Dim Text As String
  Dim Digits(0 To 31) As Byte
  Dim DigitCount As Long
  Dim Units(0 To 63) As Integer
  Dim Bytes(0 To 63) As Byte
  Dim Used As Long
  Dim Index As Long
  Dim Value As LongLong
  Dim Boxed As Boolean

  If (OwnText <> 0) Then
    PokeLongLong VarPtr(Text), OwnText
  Else
    Text = StringErrorText(Number)
  End If
  Value = Number
  If (Value < 0) Then
    Digits(DigitCount) = 45
    DigitCount = (DigitCount + 1)
    Value = (-Value)
  End If
  Index = DigitCount
  Do
    Digits(DigitCount) = (48 + (Value Mod 10))
    DigitCount = (DigitCount + 1)
    Value = (Value \ 10)
  Loop While (Value > 0)
  ConsoleReverseBytes Digits, Index, (DigitCount - 1)
  LockEnter VarPtr(OutputLock)
  If Windowed Then Boxed = PlatformErrorShowsBox()
  If Boxed Then
    ConsoleErrorBox Number, Text, Title, Digits, DigitCount
  Else
    'Run-time error
    ConsolePutCodes VarPtr(Units(0)), Used, 82, 117, 110, 45, 116, 105, 109, 101
    ConsolePutCodes VarPtr(Units(0)), Used, 32, 101, 114, 114, 111, 114, 32, -1
    For Index = 0 To (DigitCount - 1)
      ConsolePutUnit VarPtr(Units(0)), Used, Digits(Index)
    Next Index
    If ((Len(Text) > 0) Or (Number = 7)) Then ConsolePutCodes VarPtr(Units(0)), Used, 58, 32, -1, -1, -1, -1, -1, -1
    If ((Len(Text) = 0) And (Number = 7)) Then ConsolePutOutOfMemory VarPtr(Units(0)), Used
    For Index = 0 To (Used - 1)
      Bytes(Index) = Units(Index)
    Next Index
    PlatformWriteErrorBytes VarPtr(Bytes(0)), Used
    If (Len(Text) > 0) Then
      ToStandardError = True
      Call ConsoleWriteUtf8(Text, False)
      ToStandardError = False
    End If
    PlatformWriteErrorLineEnd
  End If
  LockLeave VarPtr(OutputLock)
  If (OwnText <> 0) Then PokeLongLong VarPtr(Text), 0
End Sub

'Shows the message of an error that ends the program in a box, as VB6 does (StreamUnhandledError): the program's name
'(Title) as its title, "Run-time error '<number>':", an empty line and the description (Text; error 7's own text when
'Text is empty, else the number alone). The digits are Digits(0) to Digits(DigitCount - 1). The text is put together
'in Units, with no String; a description too long for it gets a block of its own (PlatformAllocate), and is left out
'when there is no memory for that. On Linux PlatformErrorBox does nothing (StreamUnhandledError never comes here).
Private Sub ConsoleErrorBox(ByVal Number As Long, ByRef Text As String, ByVal Title As LongPtr, Digits() As Byte, ByVal DigitCount As Long)
  On Error Resume Next
  Dim Units(0 To 4199) As Integer
  Dim Address As LongPtr
  Dim Own As LongPtr
  Dim Used As Long
  Dim Length As Long
  Dim Index As Long

  Address = VarPtr(Units(0))
  Length = Len(Text)
  If (Length > 4096) Then
    Own = PlatformAllocate((Length + 64) * 2)
    If (Own = 0) Then Length = 0 Else Address = Own
  End If
  'Run-time error '
  ConsolePutCodes Address, Used, 82, 117, 110, 45, 116, 105, 109, 101
  ConsolePutCodes Address, Used, 32, 101, 114, 114, 111, 114, 32, 39
  For Index = 0 To (DigitCount - 1)
    ConsolePutUnit Address, Used, Digits(Index)
  Next Index
  'The closing quote and the colon, then an empty line (CR LF CR LF)
  ConsolePutCodes Address, Used, 39, 58, -1, -1, -1, -1, -1, -1
  If ((Length > 0) Or (Number = 7)) Then ConsolePutCodes Address, Used, 13, 10, 13, 10, -1, -1, -1, -1
  If (Length > 0) Then
    Call PlatformCopy((Address + (Used * 2)), ConsoleAddress(Text), (Length * 2))
    Used = (Used + Length)
  ElseIf (Number = 7) Then
    ConsolePutOutOfMemory Address, Used
  End If
  ConsolePutUnit Address, Used, 0
  PlatformErrorBox Address, Title
  If (Own <> 0) Then PlatformFree Own
End Sub

'Puts "Out of memory", error 7's text, at Address, Used units in, from its character codes (no String: the memory is
'full), and counts them in Used.
Private Sub ConsolePutOutOfMemory(ByVal Address As LongPtr, ByRef Used As Long)
  On Error Resume Next
  ConsolePutCodes Address, Used, 79, 117, 116, 32, 111, 102, 32, 109
  ConsolePutCodes Address, Used, 101, 109, 111, 114, 121, -1, -1, -1
End Sub

'Puts up to eight UTF-16 units (character codes; -1 is none, and ends them) at Address, Used units in, and counts them
'in Used: the fixed texts of StreamUnhandledError and ConsoleErrorBox, made without a String.
Private Sub ConsolePutCodes(ByVal Address As LongPtr, ByRef Used As Long, ByVal C1 As Long, ByVal C2 As Long, ByVal C3 As Long, ByVal C4 As Long, ByVal C5 As Long, ByVal C6 As Long, ByVal C7 As Long, ByVal C8 As Long)
  On Error Resume Next
  If (C1 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C1
  If (C2 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C2
  If (C3 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C3
  If (C4 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C4
  If (C5 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C5
  If (C6 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C6
  If (C7 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C7
  If (C8 < 0) Then Exit Sub
  ConsolePutUnit Address, Used, C8
End Sub

'Puts the UTF-16 unit Code at Address, Used units in, and counts it in Used (ConsoleErrorBox).
Private Sub ConsolePutUnit(ByVal Address As LongPtr, ByRef Used As Long, ByVal Code As Integer)
  On Error Resume Next
  Call PlatformCopy((Address + (Used * 2)), VarPtr(Code), 2)
  Used = (Used + 1)
End Sub

'Turns the bytes Bytes(First) to Bytes(Last) round (the digits of StreamUnhandledError's number).
Private Sub ConsoleReverseBytes(Bytes() As Byte, ByVal First As Long, ByVal Last As Long)
  Dim Held As Byte

  Do While (First < Last)
    Held = Bytes(First)
    Bytes(First) = Bytes(Last)
    Bytes(Last) = Held
    First = (First + 1)
    Last = (Last - 1)
  Loop
End Sub

'Reads a line from standard input and returns it without its line end (LF, or CR LF; a CR without an LF after
'it is part of the line). The last line may have no line end. Past the end of the input Ended is True (the Console
'raises error 62, VB6's Input past end of file). Without memory: error 7 (what was read of the line is gone).
Public Function StreamReadLine(ByRef Ended As Boolean) As String
  Dim Units(0 To 4095) As Integer
  Dim Used As Long
  Dim Line As String
  Dim Piece As String
  Dim Code As Long
  Dim Got As Boolean
  Dim Finished As Boolean
  Dim PendingReturn As Boolean
  Dim Locked As Boolean

  On Error GoTo Failed
  'An empty line is the empty text, as VB6's Line Input gives it (T45 item 8).
  Line = ""
  LockEnter VarPtr(InputLock)
  Locked = True
  Do
    Code = ConsoleNextCode()
    If (Code < 0) And (Not Got) Then
      LockLeave VarPtr(InputLock)
      Ended = True
      Exit Function
    End If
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
        If (Len(Piece) <> Used) Then Err.Raise 7
        Call PlatformCopy(ConsoleAddress(Piece), VarPtr(Units(0)), (Used * 2))
        Line = Line & Piece
        Used = 0
      End If
    End If
  Loop Until Finished
  Locked = False
  LockLeave VarPtr(InputLock)
  StreamReadLine = Line
  Exit Function
Failed:
  If Locked Then LockLeave VarPtr(InputLock)
  Err.Raise Err.Number
End Function

'Returns True when standard input has nothing more to read. From a console it waits until a line is typed;
'Ctrl+Z at the start of a line ends the input there.
Public Function StreamAtEnd() As Boolean
  'Resume Next: InputLock is always left, whatever fails between.
  On Error Resume Next
  LockEnter VarPtr(InputLock)
  If Not InHasBack Then
    If (InPlace >= InCount) Then StreamAtEnd = Not ConsoleFill()
  End If
  LockLeave VarPtr(InputLock)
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
'From a pipe or a file each character is a key, and "" is the end, or a pipe with nothing in it yet. The key is
'put in Key; returns 0, or 7 without memory (the key is gone). No handler of its own; it keeps Err as StreamWrite
'does, as ConsoleKey starts with On Error Resume Next.
Public Function StreamInKey(ByRef Key As String) As Long
  Dim Ended As Boolean

  StreamInKey = ConsoleKey(False, Ended, Key)
End Function

'Waits for a key and puts it in Key, as StreamInKey does; returns 0, or 7 without memory. Past the end of the
'input Ended is True.
Public Function StreamReadKey(ByRef Ended As Boolean, ByRef Key As String) As Long
  StreamReadKey = ConsoleKey(True, Ended, Key)
End Function

'Puts the next key in Key (for StreamInKey and StreamReadKey): from the console's keys, or the next character of a
'pipe, a file or a console line read before; "" for none. Ended is True when there is none and none can come.
'Returns 0, or 7 without memory (never "" for a key that came). The key is read under InputLock and made a String
'after it is left, so an error there cannot leave the lock taken.
Private Function ConsoleKey(ByVal Wait As Boolean, ByRef Ended As Boolean, ByRef Key As String) As Long
  'Resume Next: InputLock is always left; a key that could not be made (no memory) is 7, returned.
  On Error Resume Next
  Dim Code As Long
  Dim FromConsole As Boolean

  Key = ""
  LockEnter VarPtr(InputLock)
  If (InKind = 0) Then
    If PlatformInputIsConsole() Then InKind = 1 Else InKind = 2
  End If
  If (InKind = 1) And (InPlace >= InCount) Then
    Code = PlatformReadKey(Wait)
    FromConsole = True
  Else
    Code = -3
    If (InKind = 2) And (Not Wait) And (InPlace >= InCount) And (Not InEnded) Then
      If Not PlatformBytesWaiting() Then Code = -2
    End If
    If (Code = -3) Then Code = ConsoleNextCode()
  End If
  LockLeave VarPtr(InputLock)
  If FromConsole Then
    If (Code < 0) Then
      Ended = Wait
    ElseIf (Code >= &H10000) Then
      Key = ChrW$(0) & ChrW$(Code - &H10000)
      If (Len(Key) <> 2) Then ConsoleKey = 7
    Else
      Key = ChrW$(Code)
      If (Len(Key) <> 1) Then ConsoleKey = 7
    End If
    Exit Function
  End If
  If (Code = -2) Then Exit Function
  If (Code < 0) Then
    Ended = True
  ElseIf (Code >= &H10000) Then
    Code = (Code - &H10000)
    Key = ChrW$(&HD800& + (Code \ 1024)) & ChrW$(&HDC00& + (Code And 1023))
    If (Len(Key) <> 2) Then ConsoleKey = 7
  Else
    Key = ChrW$(Code)
    If (Len(Key) <> 1) Then ConsoleKey = 7
  End If
End Function

'Sets the colors of the text written from now on (owner, 2026-12-09; QBasic's COLOR): Fore for the text, Back
'for the background, each one of QBasic's 16 numbers: 0 black, 1 blue, 2 green, 3 cyan, 4 red, 5 magenta, 6
'brown, 7 white, and 8 to 15 their bright forms (8 gray, 14 yellow, 15 bright white); with IsRGB an RGB value
'(0 to &HFFFFFF; ColorRGB, owner, 2026-12-16), or the nearest of the 16 where the console or terminal shows no
'RGB colors (PlatformShowsRGB). A color left out (IsMissing) stays as it is now (owner, 2026-12-16); both left
'out is error 449, VB6's Argument not optional (the compiler refuses such a call where it sees it). Each is
'taken as a Long parameter takes it (rounded half to even; text error 13, Null 94); one out of range is error 5,
'and nothing changes. Output to a pipe or a file gets no colors.
Public Sub StreamColor(ByVal Fore As Variant, ByVal Back As Variant, ByVal IsRGB As Boolean)
  Dim HasFore As Boolean
  Dim HasBack As Boolean
  Dim NewFore As Long
  Dim NewBack As Long

  HasFore = Not IsMissing(Fore)
  HasBack = Not IsMissing(Back)
  If Not (HasFore Or HasBack) Then Err.Raise 449
  If HasFore Then NewFore = ColorInRange(Fore, IsRGB)
  If HasBack Then NewBack = ColorInRange(Back, IsRGB)
  'Nothing from here raises an error, so OutputLock needs no handler.
  LockEnter VarPtr(OutputLock)
  If PlatformOutputIsConsole() Then
    If Not ColorsKnown Then
      Call PlatformCurrentColors(ForeNow, BackNow)
      ColorsKnown = True
    End If
    If HasFore Then ForeNow = ShownColor(NewFore, IsRGB)
    If HasBack Then BackNow = ShownColor(NewBack, IsRGB)
    Call PlatformSetColors(ForeNow, BackNow)
  End If
  LockLeave VarPtr(OutputLock)
End Sub

'Returns a color given to StreamColor as a Long: 0 to 15, or 0 to &HFFFFFF with IsRGB; another is error 5.
Private Function ColorInRange(ByVal Color As Variant, ByVal IsRGB As Boolean) As Long
  Dim Value As Long

  Value = Color
  If (Value < 0) Then Err.Raise 5
  If IsRGB Then
    If (Value > &HFFFFFF) Then Err.Raise 5
  ElseIf (Value > 15) Then
    Err.Raise 5
  End If
  ColorInRange = Value
End Function

'Returns a color as PlatformSetColors takes it (ForeNow): QBasic's number as it is; an RGB value (IsRGB) as
'COLOR_RGB plus it, or the nearest of QBasic's 16 where the console or terminal shows no RGB colors.
Private Function ShownColor(ByVal Value As Long, ByVal IsRGB As Boolean) As Long
  If Not IsRGB Then
    ShownColor = Value
  ElseIf PlatformShowsRGB() Then
    ShownColor = (COLOR_RGB Or Value)
  Else
    ShownColor = NearestColor(Value)
  End If
End Function

'Returns the one of QBasic's 16 colors (as QBColor gives their RGB values) nearest to an RGB value: the least sum
'of the squares of the differences in red, green and blue; the lower number of two as near.
Private Function NearestColor(ByVal Value As Long) As Long
  Dim Index As Long
  Dim Distance As Long
  Dim Shortest As Long

  Shortest = -1
  For Index = 0 To 15
    Distance = ColorDistance(Value, QBColor(Index))
    If ((Shortest < 0) Or (Distance < Shortest)) Then
      Shortest = Distance
      NearestColor = Index
    End If
  Next Index
End Function

'Returns the sum of the squares of the differences in red, green and blue of two RGB values.
Private Function ColorDistance(ByVal First As Long, ByVal Other As Long) As Long
  Dim Red As Long
  Dim Green As Long
  Dim Blue As Long

  Red = ((First And &HFF&) - (Other And &HFF&))
  Green = (((First \ &H100&) And &HFF&) - ((Other \ &H100&) And &HFF&))
  Blue = (((First \ &H10000) And &HFF&) - ((Other \ &H10000) And &HFF&))
  ColorDistance = ((Red * Red) + (Green * Green) + (Blue * Blue))
End Function

'Writes ANSI's SGR sequence (Esc [ ... m) that sets the colors Fore and Back as StreamColor keeps them into Units
'(from Units(0); it needs at most 40) and returns how many units it has: QBasic's 0 to 15 (30 to 37 or 90 to 97, 40
'to 47 or 100 to 107: ANSI's colors are 1 red, 2 green, 4 blue, QBasic's 1 blue, 2 green, 4 red), COLOR_RGB plus an
'RGB value (38;2;r;g;b, 48;2;r;g;b). -1, a color the program has not set on a terminal that does not say which it
'shows, is left out of the sequence, so the terminal keeps what it shows, as Windows' console keeps its colors
'(0.0.293; it was 39 or 49, the terminal's own, which dropped a background another program had left). Both -1
'(StreamColor never gives that) is the terminal's own (39;49). Makes no String, so it cannot fail.
Public Function StreamColorSequence(ByVal Fore As Long, ByVal Back As Long, Units() As Integer) As Long
  Dim Count As Long

  Units(0) = 27
  Units(1) = 91
  Count = 2
  If ((Fore < 0) And (Back < 0)) Then
    SequencePart Fore, 30, 90, 38, Units, Count
    Units(Count) = 59
    Count = (Count + 1)
    SequencePart Back, 40, 100, 48, Units, Count
  Else
    If (Fore >= 0) Then SequencePart Fore, 30, 90, 38, Units, Count
    If (Back >= 0) Then
      If (Fore >= 0) Then
        Units(Count) = 59
        Count = (Count + 1)
      End If
      SequencePart Back, 40, 100, 48, Units, Count
    End If
  End If
  Units(Count) = 109
  StreamColorSequence = (Count + 1)
End Function

'Writes the part of StreamColorSequence for one color into Units at Count, and moves Count past it: Dark plus
'ANSI's color for 0 to 7, Bright plus it for 8 to 15, Dark plus 9 for the terminal's own, Full;2;r;g;b for an RGB
'value.
Private Sub SequencePart(ByVal Color As Long, ByVal Dark As Long, ByVal Bright As Long, ByVal Full As Long, _
                         Units() As Integer, ByRef Count As Long)
  Dim Index As Long

  If (Color < 0) Then
    SequenceNumber (Dark + 9), Units, Count
  ElseIf (Color >= COLOR_RGB) Then
    SequenceNumber Full, Units, Count
    Units(Count) = 59
    Units(Count + 1) = 50
    Units(Count + 2) = 59
    Count = (Count + 3)
    SequenceNumber (Color And &HFF&), Units, Count
    Units(Count) = 59
    Count = (Count + 1)
    SequenceNumber ((Color \ &H100&) And &HFF&), Units, Count
    Units(Count) = 59
    Count = (Count + 1)
    SequenceNumber ((Color \ &H10000) And &HFF&), Units, Count
  Else
    Index = (((Color And 1) * 4) + (Color And 2) + ((Color And 4) \ 4))
    If ((Color And 8) <> 0) Then
      SequenceNumber (Bright + Index), Units, Count
    Else
      SequenceNumber (Dark + Index), Units, Count
    End If
  End If
End Sub

'Writes a number (0 to 999) in decimal digits into Units at Count, and moves Count past them.
Private Sub SequenceNumber(ByVal Value As Long, Units() As Integer, ByRef Count As Long)
  If (Value >= 100) Then
    Units(Count) = (48 + (Value \ 100))
    Count = (Count + 1)
  End If
  If (Value >= 10) Then
    Units(Count) = (48 + ((Value \ 10) Mod 10))
    Count = (Count + 1)
  End If
  Units(Count) = (48 + (Value Mod 10))
  Count = (Count + 1)
End Sub

'Goes back to the colors the console had before the first StreamColor.
Public Sub StreamResetColor()
  'Resume Next: OutputLock is always left, whatever fails between.
  On Error Resume Next
  LockEnter VarPtr(OutputLock)
  Call PlatformResetColors
  ColorsKnown = False
  LockLeave VarPtr(OutputLock)
End Sub
