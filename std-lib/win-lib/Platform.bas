Attribute VB_Name = "Platform"
'What UBE's library needs from Windows, behind names every system's library has (std-lib\win-lib for
'Windows; Linux and macOS get their own module of this name): memory from the process heap, and copying and
'comparing memory through the system, not with Peek and Poke, so a program that uses neither does not get
'their fault handling; and standard output and input (the console); and the PC's clock and settings for
'dates (the first day of the week, the first week of the year, the names of months and days); and the regional
'settings Format follows; and files (opening, reading, writing, their size). Only Windows' library lists this
'module (UBEWin.vbp).
Option Explicit

'One event of the console's input (INPUT_RECORD), as a key event (KEY_EVENT_RECORD); EventType 1 is a key.
Private Type ConsoleRecord
  EventType As Integer
  KeyDown As Long
  RepeatCount As Integer
  VirtualKey As Integer
  ScanCode As Integer
  Character As Integer
  ControlKeys As Long
End Type

'What the console tells of its screen (CONSOLE_SCREEN_BUFFER_INFO); Attributes are its colors now.
Private Type ConsoleScreen
  SizeX As Integer
  SizeY As Integer
  CursorX As Integer
  CursorY As Integer
  Attributes As Integer
  Left As Integer
  Top As Integer
  Right As Integer
  Bottom As Integer
  LargestX As Integer
  LargestY As Integer
End Type

Private Declare Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare Function HeapAlloc Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Bytes As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Address As LongPtr) As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal First As LongPtr, ByVal Other As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal Handle As LongPtr, ByRef Mode As Long) As Long
Private Declare Function SetConsoleMode Lib "kernel32" (ByVal Handle As LongPtr, ByVal Mode As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Written As Long, ByVal Reserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Written As Long, ByVal Overlapped As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Done As Long, ByVal Overlapped As LongPtr) As Long
Private Declare Function ReadConsoleW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Done As Long, ByVal Control As LongPtr) As Long
Private Declare Function GetNumberOfConsoleInputEvents Lib "kernel32" (ByVal Handle As LongPtr, ByRef Count As Long) As Long
Private Declare Function GetFileType Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Size As Long, ByVal Done As LongPtr, ByRef Available As Long, ByVal Rest As LongPtr) As Long
Private Declare Function ReadConsoleInputW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Record As LongPtr, ByVal Count As Long, ByRef Done As Long) As Long
Private Declare Function GetConsoleScreenBufferInfo Lib "kernel32" (ByVal Handle As LongPtr, ByVal Info As LongPtr) As Long
Private Declare Function SetConsoleTextAttribute Lib "kernel32" (ByVal Handle As LongPtr, ByVal Attributes As Long) As Long
Private Declare Function GetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal Kind As Long, ByVal Data As LongPtr, ByVal Count As Long) As Long
Private Declare Sub GetLocalTime Lib "kernel32" (ByVal Place As LongPtr)
Private Declare Function SetLocalTime Lib "kernel32" (ByVal Place As LongPtr) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetConsoleWindow Lib "kernel32" () As LongPtr
Private Declare Function AllocConsole Lib "kernel32" () As Long
Private Declare Function FreeConsole Lib "kernel32" () As Long
Private Declare Function SetStdHandle Lib "kernel32" (ByVal Which As Long, ByVal Handle As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal Flags As Long, ByVal Wide As LongPtr, ByVal WideCount As Long, ByVal Narrow As LongPtr, ByVal NarrowCount As Long, ByVal DefaultChar As LongPtr, ByVal UsedDefault As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal Flags As Long, ByVal Narrow As LongPtr, ByVal NarrowCount As Long, ByVal Wide As LongPtr, ByVal WideCount As Long) As Long
Private Declare Function GetEnvironmentStringsW Lib "kernel32" () As LongPtr
Private Declare Function FreeEnvironmentStringsW Lib "kernel32" (ByVal Block As LongPtr) As Long
Private Declare Function GetCommandLineW Lib "kernel32" () As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal Text As LongPtr)
Private Declare Function CreateFileW Lib "kernel32" (ByVal Name As LongPtr, ByVal Access As Long, ByVal Sharing As Long, ByVal Security As LongPtr, ByVal Disposition As Long, ByVal Flags As Long, ByVal Template As LongPtr) As LongPtr
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal Handle As LongPtr, ByVal Distance As LongLong, ByVal NewPlace As LongPtr, ByVal Method As Long) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal Handle As LongPtr, ByVal Size As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function GetFullPathNameW Lib "kernel32" (ByVal Name As LongPtr, ByVal Count As Long, ByVal Buffer As LongPtr, ByVal FilePart As LongPtr) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Declare Function CompareStringW Lib "kernel32" (ByVal Locale As Long, ByVal Flags As Long, ByVal First As LongPtr, ByVal FirstCount As Long, ByVal Other As LongPtr, ByVal OtherCount As Long) As Long
Private Declare Function MessageBoxW Lib "user32" (ByVal Window As LongPtr, ByVal Text As LongPtr, ByVal Caption As LongPtr, ByVal Kind As Long) As Long

'The process heap, found at the first block asked for. Threads that ask at once all store the same value, so it
'needs no lock (T43); a thread that frees a block got it from one that had set Heap.
Private Heap As LongPtr

'Standard error as the program was given it (0: none), kept while a console window the program opened is there
'(PlatformOpenConsole); ErrorToOwnConsole: standard error is that window, which closes as the program ends.
Private ErrorGiven As LongPtr
Private ErrorToOwnConsole As Boolean

'The console's fields below are used only under ConsoleStream's locks (OutputLock, InputLock; T43).

'Standard output and what it is (0 not looked at yet, 1 a console, 2 a pipe, a file or nothing), found at the
'first write.
Private OutputHandle As LongPtr
Private OutputKind As Long

'Standard input and what it is (as for output), found at the first read.
Private InputHandle As LongPtr
Private InputKind As Long

'The console's colors before the first PlatformSetColors (HasColors: they were read).
Private FirstColors As Long
Private HasColors As Boolean

'Whether the console takes ANSI's sequences, for RGB colors (ENABLE_VIRTUAL_TERMINAL_PROCESSING, Windows 10 and
'later): 0 not asked yet, 1 switched on by PlatformShowsRGB (FirstMode: the console's mode before), 2 it cannot,
'3 it was on already.
Private Sequences As Long
Private FirstMode As Long

'Returns the address of a new block of Bytes bytes, or 0 when there is no memory for it.
Public Function PlatformAllocate(ByVal Bytes As LongPtr) As LongPtr
  If (Heap = 0) Then Heap = GetProcessHeap()
  PlatformAllocate = HeapAlloc(Heap, 0, Bytes)
End Function

'Gives back a block made by PlatformAllocate (0 is nothing to give back).
Public Sub PlatformFree(ByVal Address As LongPtr)
  If (Address <> 0) Then Call HeapFree(Heap, 0, Address)
End Sub

'Copies Length bytes from Source to Destination; the two may overlap.
Public Sub PlatformCopy(ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
  Call RtlMoveMemory(Destination, Source, Length)
End Sub

'Returns how many bytes at the start of First and Other (Length bytes each) are the same.
Public Function PlatformCompare(ByVal First As LongPtr, ByVal Other As LongPtr, ByVal Length As LongPtr) As LongPtr
  PlatformCompare = RtlCompareMemory(First, Other, Length)
End Function

'Makes sure the program has somewhere to write and read (Console.Show; owner, 2026-12-13): the console it was
'started in, or standard output given to it (a pipe, a file); else, as in a windowed program started on its own,
'a console window of its own. Returns True when it opened one.
Public Function PlatformOpenConsole() As Boolean
  Dim Handle As LongPtr

  If (GetConsoleWindow() <> 0) Then Exit Function
  Handle = GetStdHandle(-11)
  If ((Handle <> 0) And (Handle <> -1)) Then Exit Function
  ErrorGiven = GetStdHandle(-12)
  If (ErrorGiven = -1) Then ErrorGiven = 0
  If (AllocConsole() = 0) Then Exit Function
  'Standard error given to the program (a file, a pipe) stays where it was; without one it is the new window.
  If (ErrorGiven <> 0) Then Call SetStdHandle(-12, ErrorGiven) Else ErrorToOwnConsole = True
  PlatformForgetConsole
  PlatformOpenConsole = True
End Function

'Closes the console window that PlatformOpenConsole opened. The standard handles still name it afterwards, so
'they are cleared: the next PlatformOpenConsole opens a window again (measured in a VM, 2026-12-13).
Public Sub PlatformCloseConsole()
  Call FreeConsole
  Call SetStdHandle(-10, 0)
  Call SetStdHandle(-11, 0)
  Call SetStdHandle(-12, ErrorGiven)
  ErrorToOwnConsole = False
  PlatformForgetConsole
End Sub

'Forgets the standard handles and colors found so far: they belong to a console that came or went.
Private Sub PlatformForgetConsole()
  OutputKind = 0
  InputKind = 0
  HasColors = False
  Sequences = 0
End Sub

'Returns True when names of files and of environment variables are the same in upper and lower case (Files,
'Environ): on Windows they are.
Public Function PlatformNamesFoldCase() As Boolean
  PlatformNamesFoldCase = True
End Function

'Returns True when standard output is a console, which takes UTF-16 text (PlatformWriteConsole); otherwise it
'is a pipe or a file, which takes bytes (PlatformWriteBytes).
Public Function PlatformOutputIsConsole() As Boolean
  Dim Mode As Long

  If (OutputKind = 0) Then
    OutputHandle = GetStdHandle(-11)
    If (GetConsoleMode(OutputHandle, Mode) <> 0) Then OutputKind = 1 Else OutputKind = 2
  End If
  PlatformOutputIsConsole = (OutputKind = 1)
End Function

'Writes Count UTF-16 units from Address to the console. What it does not take is dropped.
Public Sub PlatformWriteConsole(ByVal Address As LongPtr, ByVal Count As LongLong)
  Dim Piece As Long
  Dim Written As Long

  Do While (Count > 0)
    If (Count > 8192) Then Piece = 8192 Else Piece = Count
    If (WriteConsoleW(OutputHandle, Address, Piece, Written, 0) = 0) Then Exit Do
    If (Written <= 0) Then Exit Do
    Address = (Address + (Written * 2))
    Count = (Count - Written)
  Loop
End Sub

'Writes Count bytes from Address to standard output. What it does not take (a closed pipe, no output) is
'dropped.
Public Sub PlatformWriteBytes(ByVal Address As LongPtr, ByVal Count As LongLong)
  Dim Piece As Long
  Dim Written As Long

  Do While (Count > 0)
    If (Count > 1048576) Then Piece = 1048576 Else Piece = Count
    If (WriteFile(OutputHandle, Address, Piece, Written, 0) = 0) Then Exit Do
    If (Written <= 0) Then Exit Do
    Address = (Address + Written)
    Count = (Count - Written)
  Loop
End Sub

'Writes Count bytes from Address to standard error, as PlatformWriteBytes writes to standard output (0.0.300: the
'message of a run-time error that ends the program). What it does not take (a closed pipe, no handle) is dropped.
Public Sub PlatformWriteErrorBytes(ByVal Address As LongPtr, ByVal Count As LongLong)
  Dim Handle As LongPtr
  Dim Piece As Long
  Dim Written As Long

  Handle = GetStdHandle(-12)
  If ((Handle = 0) Or (Handle = -1)) Then Exit Sub
  Do While (Count > 0)
    If (Count > 1048576) Then Piece = 1048576 Else Piece = Count
    If (WriteFile(Handle, Address, Piece, Written, 0) = 0) Then Exit Do
    If (Written <= 0) Then Exit Do
    Address = (Address + Written)
    Count = (Count - Written)
  Loop
End Sub

'Returns True when the message of an error that ends the program is shown in a box (PlatformErrorBox; 0.0.300). Asked
'only for a windowed program (GUI subsystem; StreamUnhandledError's Windowed, which the compiler gives), as VB6 does: True
'when it has no standard error (started on its own) or its standard error is a console window it opened itself
'(Console.Show), which closes as the program ends. A console program never shows the box (agent's choice, 2026-12-23: it
'may run unattended, and a box nobody answers would hang it): with no standard error (a service, the scheduler, a
'script that closed it) the line goes nowhere and the program ends with exit code 1. A windowed program whose standard
'error is a file or a pipe writes the line there.
Public Function PlatformErrorShowsBox() As Boolean
  On Error Resume Next
  Dim Handle As LongPtr

  If ErrorToOwnConsole Then
    PlatformErrorShowsBox = True
    Exit Function
  End If
  Handle = GetStdHandle(-12)
  PlatformErrorShowsBox = ((Handle = 0) Or (Handle = -1))
End Function

'Writes the system's line end (CR LF) to standard error, with no String (the message of an error that ends the
'program, which comes also with the memory full).
Public Sub PlatformWriteErrorLineEnd()
  On Error Resume Next
  Dim Bytes(0 To 1) As Byte

  Bytes(0) = 13
  Bytes(1) = 10
  PlatformWriteErrorBytes VarPtr(Bytes(0)), 2
End Sub

'Shows the message of an error that ends the program in a box, as VB6 does: Text and Title are the addresses of
'UTF-16 texts that end in a 0 (Title 0: Windows' own title, "Error"). The box has VB6's look: an OK button and the
'icon of an error (MB_OK Or MB_ICONERROR); MB_SETFOREGROUND brings it before the other windows. It waits until it is
'closed. user32 is loaded only when a box is shown.
Public Sub PlatformErrorBox(ByVal Text As LongPtr, ByVal Title As LongPtr)
  On Error Resume Next
  Call MessageBoxW(0, Text, Title, &H10010)
End Sub

'Returns the system's line end: CR LF. Without memory: error 7.
Public Function PlatformLineEnd() As String
  PlatformLineEnd = ChrW$(13) & ChrW$(10)
  If (Len(PlatformLineEnd) <> 2) Then Err.Raise 7
End Function

'Returns True when standard input is a console, which gives UTF-16 text (PlatformReadConsole); otherwise it is
'a pipe, a file or nothing, which gives bytes (PlatformReadBytes).
Public Function PlatformInputIsConsole() As Boolean
  Dim Mode As Long

  If (InputKind = 0) Then
    InputHandle = GetStdHandle(-10)
    If (GetConsoleMode(InputHandle, Mode) <> 0) Then InputKind = 1 Else InputKind = 2
  End If
  PlatformInputIsConsole = (InputKind = 1)
End Function

'Reads at most Count UTF-16 units from the console to Address, waiting for a line; returns how many were read,
'0 when nothing can be read any more.
Public Function PlatformReadConsole(ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Done As Long

  If (ReadConsoleW(InputHandle, Address, Count, Done, 0) = 0) Then Done = 0
  If (Done < 0) Then Done = 0
  PlatformReadConsole = Done
End Function

'Reads at most Count bytes from standard input to Address; returns how many were read, 0 at the end of the
'input (also of a closed pipe, or with no input at all).
Public Function PlatformReadBytes(ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Done As Long

  If (ReadFile(InputHandle, Address, Count, Done, 0) = 0) Then Done = 0
  If (Done < 0) Then Done = 0
  PlatformReadBytes = Done
End Function

'Returns True when PlatformReadBytes would not wait: standard input is a pipe with bytes in it or whose
'writing end is closed, or it is not a pipe (a file, or nothing). PlatformInputIsConsole must be False.
Public Function PlatformBytesWaiting() As Boolean
  Dim Available As Long

  PlatformBytesWaiting = True
  If (GetFileType(InputHandle) <> 3) Then Exit Function
  If (PeekNamedPipe(InputHandle, 0, 0, 0, Available, 0) = 0) Then Exit Function
  PlatformBytesWaiting = (Available > 0)
End Function

'Returns the next key pressed on the console (PlatformInputIsConsole must be True): its character (1 to
'65535), or &H10000 plus its scan code for a key without one (an arrow, F1). Keys let go, Shift, Ctrl, Alt,
'the Windows keys and the locks alone, and other events, are passed over. Without Wait it returns -1 at once
'when no key is waiting; it also returns -1 when the console cannot be read.
Public Function PlatformReadKey(ByVal Wait As Boolean) As Long
  Dim Record As ConsoleRecord
  Dim Count As Long
  Dim Done As Long
  Dim Code As Long
  Dim Key As Long

  PlatformReadKey = -1
  Do
    If Not Wait Then
      If (GetNumberOfConsoleInputEvents(InputHandle, Count) = 0) Then Exit Function
      If (Count <= 0) Then Exit Function
    End If
    If (ReadConsoleInputW(InputHandle, VarPtr(Record), 1, Done) = 0) Then Exit Function
    If (Done = 1) And (Record.EventType = 1) And (Record.KeyDown <> 0) Then
      Code = (Record.Character And &HFFFF&)
      If (Code <> 0) Then
        PlatformReadKey = Code
        Exit Function
      End If
      Key = (Record.VirtualKey And &HFFFF&)
      Select Case Key
        Case 16, 17, 18, 20, 91, 92, 144, 145
        Case Else
          PlatformReadKey = (&H10000 + (Record.ScanCode And &HFF&))
          Exit Function
      End Select
    End If
  Loop
End Function

'Gives the console's colors now (ConsoleStream): QBasic's numbers (0 to 15), which are the console's own; 7 and
'0 when the console does not say.
Public Sub PlatformCurrentColors(ByRef Fore As Long, ByRef Back As Long)
  Dim Screen As ConsoleScreen

  Fore = 7
  Back = 0
  If Not PlatformOutputIsConsole() Then Exit Sub
  If (GetConsoleScreenBufferInfo(OutputHandle, VarPtr(Screen)) = 0) Then Exit Sub
  Fore = (Screen.Attributes And 15)
  Back = ((Screen.Attributes \ 16) And 15)
End Sub

'Returns True when the console shows RGB colors: it takes ANSI's sequences (Windows 10 and later), switched on
'here at the first ask; PlatformResetColors switches it off again.
Public Function PlatformShowsRGB() As Boolean
  Dim Mode As Long

  If Not PlatformOutputIsConsole() Then Exit Function
  If (Sequences = 0) Then
    Sequences = 2
    If (GetConsoleMode(OutputHandle, Mode) <> 0) Then
      If ((Mode And 4) <> 0) Then
        Sequences = 3
      ElseIf (SetConsoleMode(OutputHandle, (Mode Or 4)) <> 0) Then
        FirstMode = Mode
        Sequences = 1
      End If
    End If
  End If
  PlatformShowsRGB = ((Sequences = 1) Or (Sequences = 3))
End Function

'Sets the colors of the text written to the console from now on, as ConsoleStream keeps them: QBasic's numbers
'(0 to 15), which are the console's own (1 blue, 2 green, 4 red, 8 bright), set as its attributes; an RGB value
'(ConsoleStream's COLOR_RGB plus it, only after PlatformShowsRGB) as ANSI's sequence. To a pipe or a file nothing
'happens.
Public Sub PlatformSetColors(ByVal Fore As Long, ByVal Back As Long)
  Dim Screen As ConsoleScreen
  Dim Units(0 To 63) As Integer

  If Not PlatformOutputIsConsole() Then Exit Sub
  If Not HasColors Then
    If (GetConsoleScreenBufferInfo(OutputHandle, VarPtr(Screen)) = 0) Then Exit Sub
    FirstColors = (Screen.Attributes And &HFFFF&)
    HasColors = True
  End If
  If ((Fore >= 0) And (Fore <= 15) And (Back >= 0) And (Back <= 15)) Then
    Call SetConsoleTextAttribute(OutputHandle, (Fore + (Back * 16)))
  Else
    Call PlatformWriteConsole(VarPtr(Units(0)), StreamColorSequence(Fore, Back, Units))
  End If
End Sub

'Gives the console back the colors it had before the first PlatformSetColors, and its mode before
'PlatformShowsRGB switched ANSI's sequences on.
Public Sub PlatformResetColors()
  If HasColors Then Call SetConsoleTextAttribute(OutputHandle, FirstColors)
  If (Sequences = 1) Then
    Call SetConsoleMode(OutputHandle, FirstMode)
    Sequences = 0
  End If
End Sub

'Returns the PC's first day of the week as VB6 numbers it (1 Sunday to 7 Saturday; the user's setting,
'LOCALE_IFIRSTDAYOFWEEK: 0 Monday to 6 Sunday). Sunday when Windows does not say.
Public Function PlatformFirstDayOfWeek() As Long
  Dim Digit As Long

  Digit = PlatformLocaleDigit(&H100C&)
  If ((Digit < 0) Or (Digit > 6)) Then
    PlatformFirstDayOfWeek = 1
  Else
    PlatformFirstDayOfWeek = (((Digit + 1) Mod 7) + 1)
  End If
End Function

'Returns the PC's first week of the year as VB6 numbers it (1 the week of January 1, 2 the first with four
'days, 3 the first full week; LOCALE_IFIRSTWEEKOFYEAR: 0, 2 and 1). The week of January 1 when Windows does
'not say.
Public Function PlatformFirstWeekOfYear() As Long
  Select Case PlatformLocaleDigit(&H100D&)
    Case 1
      PlatformFirstWeekOfYear = 3
    Case 2
      PlatformFirstWeekOfYear = 2
    Case Else
      PlatformFirstWeekOfYear = 1
  End Select
End Function

'Gives the PC's local date and time now (GetLocalTime): the year, month and day, and the milliseconds since
'midnight.
Public Sub PlatformLocalTime(ByRef CalendarYear As Long, ByRef CalendarMonth As Long, ByRef CalendarDay As Long, ByRef Milliseconds As Long)
  Dim Parts(0 To 7) As Integer

  'SYSTEMTIME: year, month, day of the week, day, hour, minute, second, milliseconds.
  GetLocalTime VarPtr(Parts(0))
  CalendarYear = Parts(0)
  CalendarMonth = Parts(1)
  CalendarDay = Parts(3)
  Milliseconds = ((((((Parts(4) * 60) + Parts(5)) * 60) + Parts(6)) * 1000) + Parts(7))
End Sub

'Sets the PC's local date and time (SetLocalTime): the year, month and day, and the milliseconds since
'midnight. Returns 0 when it is set, 70 when the program may not set the clock (VB6: Permission denied; a
'program without administrator's rights), 5 when Windows takes no such date (VB6: Invalid procedure call;
'Windows' dates start in 1601).
Public Function PlatformSetLocalTime(ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long, ByVal Milliseconds As Long) As Long
  Dim Parts(0 To 7) As Integer
  Dim Problem As Long

  If ((CalendarYear < 1601) Or (CalendarYear > 9999)) Then
    PlatformSetLocalTime = 5
    Exit Function
  End If
  'SYSTEMTIME: year, month, day of the week (not read), day, hour, minute, second, milliseconds.
  Parts(0) = CalendarYear
  Parts(1) = CalendarMonth
  Parts(3) = CalendarDay
  Parts(4) = (Milliseconds \ 3600000)
  Parts(5) = ((Milliseconds \ 60000) Mod 60)
  Parts(6) = ((Milliseconds \ 1000) Mod 60)
  Parts(7) = (Milliseconds Mod 1000)
  If (SetLocalTime(VarPtr(Parts(0))) <> 0) Then Exit Function
  Problem = GetLastError()
  'ERROR_PRIVILEGE_NOT_HELD (1314) or ERROR_ACCESS_DENIED (5): the program may not.
  If ((Problem = 1314) Or (Problem = 5)) Then
    PlatformSetLocalTime = 70
  Else
    PlatformSetLocalTime = 5
  End If
End Function

'Returns the name of a month (1 to 12) in the PC's language, or its short form (LOCALE_SMONTHNAME1 and
'LOCALE_SABBREVMONTHNAME1 on), as VB6's MonthName gives it. Without memory: error 7.
Public Function PlatformMonthName(ByVal CalendarMonth As Long, ByVal Abbreviate As Boolean) As String
  On Error GoTo Failed
  If Abbreviate Then
    PlatformMonthName = PlatformLocaleText((&H44& + (CalendarMonth - 1)))
  Else
    PlatformMonthName = PlatformLocaleText((&H38& + (CalendarMonth - 1)))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the name of a day of the week (1 Monday to 7 Sunday) in the PC's language, or its short form
'(LOCALE_SDAYNAME1 and LOCALE_SABBREVDAYNAME1 on), as VB6's WeekdayName gives it. Without memory: error 7.
Public Function PlatformDayName(ByVal DayOfWeek As Long, ByVal Abbreviate As Boolean) As String
  On Error GoTo Failed
  If Abbreviate Then
    PlatformDayName = PlatformLocaleText((&H31& + (DayOfWeek - 1)))
  Else
    PlatformDayName = PlatformLocaleText((&H2A& + (DayOfWeek - 1)))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes Count UTF-16 characters (at Source) as bytes of the PC's ANSI code page at Target, at most Bytes of
'them, and returns how many it wrote, 0 when it could not; with Target 0 and Bytes 0 it returns how many it
'needs (StrConv with vbFromUnicode).
Public Function PlatformToAnsi(ByVal Source As LongPtr, ByVal Count As Long, ByVal Target As LongPtr, ByVal Bytes As Long) As Long
  PlatformToAnsi = WideCharToMultiByte(0, 0, Source, Count, Target, Bytes, 0, 0)
End Function

'Writes Bytes bytes of the PC's ANSI code page (at Source) as UTF-16 characters at Target, at most Count of
'them, and returns how many it wrote, 0 when it could not; with Target 0 and Count 0 it returns how many it
'needs (StrConv with vbUnicode).
Public Function PlatformFromAnsi(ByVal Source As LongPtr, ByVal Bytes As Long, ByVal Target As LongPtr, ByVal Count As Long) As Long
  PlatformFromAnsi = MultiByteToWideChar(0, 0, Source, Bytes, Target, Count)
End Function

'Returns the locale a text comparison uses for a compare value of InStr, InStrRev, Replace, StrComp or Split (Compare:
'1, vbTextCompare, or above; Strings checks the rest), as VB6 reads it (measured 2026-12-22): 1 is the user's locale
'(GetUserDefaultLCID, English of the USA when Windows gives none); any other value is a Windows locale ID, used when
'Windows takes it (as VB6 asks: CompareString of two empty texts by it gives "equal"; 2, 3, 7, &H400, &H10407 are
'locales there). Otherwise 0 with Fault 5 (VB6: Invalid procedure call or argument: 1000, &H10406, above &H7FFFFFFF).
Public Function PlatformTextLocale(ByVal Compare As LongLong, ByRef Fault As Long) As LongLong
  Dim Blank As Integer

  If (Compare = 1) Then
    PlatformTextLocale = GetUserDefaultLCID()
    If (PlatformTextLocale = 0) Then PlatformTextLocale = &H409&
    Exit Function
  End If
  If ((Compare > 1) And (Compare <= 2147483647)) Then
    If (CompareStringW(Compare, 3, VarPtr(Blank), -1, VarPtr(Blank), -1) = 2) Then
      PlatformTextLocale = Compare
      Exit Function
    End If
  End If
  Fault = 5
End Function

'Returns what error 5 of PlatformTextCompare says for a locale (Locale) beyond VB6's own description: nothing on
'Windows, which has every locale it accepts (Linux names the locale that is not installed).
Public Function PlatformTextMissing(ByVal Locale As LongLong) As String
  PlatformTextMissing = ""
End Function

'Compares two texts (First and Other, FirstCount and OtherCount UTF-16 characters, neither 0) by a locale
'(PlatformTextLocale's) as VB6's StrComp with a text comparison does (OLE's VarBstrCmp: CompareString ignoring
'case, the kinds of Japanese kana and the widths of characters; measured 2026-12-22): -1 when First comes before
'Other, 0 when they count as the same, 1 when it comes after. Fault 5 when Windows cannot compare by that locale
'(VB6: Invalid procedure call or argument); 17 for a text of more than 2^31 - 1 characters, which Windows cannot take in
'one comparison (Strings says it is not built yet).
Public Function PlatformTextCompare(ByVal First As LongPtr, ByVal FirstCount As LongLong, ByVal Other As LongPtr, ByVal OtherCount As LongLong, ByVal Locale As LongLong, ByRef Fault As Long) As Long
  Dim Order As Long

  If ((FirstCount > 2147483647) Or (OtherCount > 2147483647)) Then
    Fault = 17
    Exit Function
  End If
  'NORM_IGNORECASE, NORM_IGNOREKANATYPE and NORM_IGNOREWIDTH.
  Order = CompareStringW(Locale, &H30001, First, FirstCount, Other, OtherCount)
  If (Order = 0) Then
    Fault = 5
  Else
    PlatformTextCompare = (Order - 2)
  End If
End Function

'Opens the file at Path for Files (FileOpen); Kind 1 reads it (it must be there), 2 makes it anew or empties
'it for writing, 3 writes after its end (made when missing). Share 0 lets other openers read only what is
'written (Output, Append) or read and write (Input); 1 lets them do anything (Shared), 2 lets them write only
'(Lock Read), 3 read only (Lock Write), 4 nothing (Lock Read Write). Returns the file's handle, or 0 with
'Problem the VB6 error: 53 not found, 76 path not found, 75 access denied or a folder, 70 open elsewhere in a
'way that excludes this (VB6: Permission denied, measured 2026-12-15), 52 a bad name, 61 disk full, 7 no memory,
'75 anything else.
Public Function PlatformFileOpen(ByRef Path As String, ByVal Kind As Long, ByVal Share As Long, ByRef Problem As Long) As LongPtr
  'Resume Next: a path that could not be copied (no memory) is seen by its length and gives Problem 7.
  On Error Resume Next
  Dim Access As Long
  Dim Disposition As Long
  Dim Sharing As Long
  Dim Handle As LongPtr
  Dim Moved As LongLong
  Dim Text As String

  Problem = 0
  Text = Path & ChrW$(0)
  If (Len(Text) <> (Len(Path) + 1)) Then
    Problem = 7
    Exit Function
  End If
  Select Case Kind
    Case 1
      Access = &H80000000
      Disposition = 3
      Sharing = 3
    Case 2
      Access = &H40000000
      Disposition = 2
      Sharing = 1
    Case Else
      Access = &H40000000
      Disposition = 4
      Sharing = 1
  End Select
  Select Case Share
    Case 1
      Sharing = 3
    Case 2
      Sharing = 2
    Case 3
      Sharing = 1
    Case 4
      Sharing = 0
  End Select
  Handle = CreateFileW(StrPtr(Text), Access, Sharing, 0, Disposition, &H80, 0)
  If (Handle = -1) Then
    Select Case GetLastError()
      Case 2
        Problem = 53
      Case 3, 161
        Problem = 76
      Case 32, 33
        Problem = 70
      Case 123
        Problem = 52
      Case 39, 112
        Problem = 61
      Case 8, 14
        'ERROR_NOT_ENOUGH_MEMORY (measured 2026-12-17 with the memory nearly full) and ERROR_OUTOFMEMORY.
        Problem = 7
      Case Else
        Problem = 75
    End Select
    Exit Function
  End If
  If (Kind = 3) Then Call SetFilePointerEx(Handle, 0, VarPtr(Moved), 2)
  PlatformFileOpen = Handle
End Function

'Writes Count bytes from Address to a file opened by PlatformFileOpen; returns 0, or the VB6 error: 61 when
'the disk is full, 7 when Windows has no memory for it, 57 for any other failure (Device I/O error).
Public Function PlatformFileWrite(ByVal Handle As LongPtr, ByVal Address As LongPtr, ByVal Count As LongLong) As Long
  Dim Piece As Long
  Dim Written As Long

  Do While (Count > 0)
    If (Count > 1048576) Then Piece = 1048576 Else Piece = Count
    If (WriteFile(Handle, Address, Piece, Written, 0) = 0) Then
      Select Case GetLastError()
        Case 39, 112
          PlatformFileWrite = 61
        Case 8, 14
          'ERROR_NOT_ENOUGH_MEMORY and ERROR_OUTOFMEMORY, as PlatformFileOpen.
          PlatformFileWrite = 7
        Case Else
          PlatformFileWrite = 57
      End Select
      Exit Function
    End If
    If (Written <= 0) Then
      PlatformFileWrite = 57
      Exit Function
    End If
    Address = (Address + Written)
    Count = (Count - Written)
  Loop
End Function

'Reads at most Count bytes from a file opened by PlatformFileOpen to Address; returns how many it read, 0 at
'the end of the file, -1 when reading failed.
Public Function PlatformFileRead(ByVal Handle As LongPtr, ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Done As Long

  If (ReadFile(Handle, Address, Count, Done, 0) = 0) Then
    PlatformFileRead = -1
    Exit Function
  End If
  If (Done < 0) Then Done = 0
  PlatformFileRead = Done
End Function

'Returns the size in bytes of a file opened by PlatformFileOpen (0 when it cannot be found out).
Public Function PlatformFileSize(ByVal Handle As LongPtr) As LongLong
  Dim Size As LongLong

  If (GetFileSizeEx(Handle, VarPtr(Size)) = 0) Then Size = 0
  PlatformFileSize = Size
End Function

'Moves the place a file opened by PlatformFileOpen is read or written at to Offset bytes from its start.
Public Sub PlatformFileSeek(ByVal Handle As LongPtr, ByVal Offset As LongLong)
  Dim Moved As LongLong

  Call SetFilePointerEx(Handle, Offset, VarPtr(Moved), 0)
End Sub

'Returns the full path of Path as PlatformFileOpen would open it (from the current folder), "" when it cannot be
'found out; Files compares the files of two Opens by it. Without memory: error 7 (Windows is never given a
'buffer that is not there).
Public Function PlatformFullPath(ByRef Path As String) As String
  Dim Text As String
  Dim Result As String
  Dim Count As Long

  Text = Path & ChrW$(0)
  If (Len(Text) <> (Len(Path) + 1)) Then Err.Raise 7
  Count = GetFullPathNameW(StrPtr(Text), 0, 0, 0)
  If (Count <= 0) Then Exit Function
  Result = String$(Count, 0)
  If (Len(Result) <> Count) Then Err.Raise 7
  Count = GetFullPathNameW(StrPtr(Text), Count, StrPtr(Result), 0)
  If (Count <= 0) Then Exit Function
  If (Count > Len(Result)) Then Exit Function
  PlatformFullPath = Left$(Result, Count)
  If (Len(PlatformFullPath) <> Count) Then Err.Raise 7
End Function

'Closes a file opened by PlatformFileOpen.
Public Sub PlatformFileClose(ByVal Handle As LongPtr)
  Call CloseHandle(Handle)
End Sub

'Returns the program's environment as Windows keeps it: each variable as "NAME=value" followed by ChrW$(0),
'in Windows' order, Windows' own hidden ones ("=C:=C:\...") included; "" when Windows gives none. Without
'memory: error 7 (the text is made in the result itself, and nothing is copied when it could not be made).
'GetEnvironmentStringsW makes a copy of the block itself: it gives 0 only when it has no memory for it.
Public Function PlatformEnvironment() As String
  Dim Block As LongPtr
  Dim Count As LongLong

  Block = GetEnvironmentStringsW()
  If (Block = 0) Then Err.Raise 7
  'The block ends with an empty variable: two 0 characters in a row.
  Do Until ((PeekInteger(Block + (Count * 2)) = 0) And (PeekInteger(Block + ((Count + 1) * 2)) = 0))
    Count = (Count + 1)
  Loop
  If (Count > 0) Then
    PlatformEnvironment = String$((Count + 1), 0)
    If (Len(PlatformEnvironment) <> (Count + 1)) Then
      Call FreeEnvironmentStringsW(Block)
      Err.Raise 7
    End If
    Call PlatformCopy(StrPtr(PlatformEnvironment), Block, ((Count + 1) * 2))
  End If
  Call FreeEnvironmentStringsW(Block)
End Function

'Returns the program's command line as Windows gives it, the program's own name first. Without memory: error 7
'(as PlatformEnvironment).
Public Function PlatformCommandLine() As String
  Dim Address As LongPtr
  Dim Count As LongLong

  Address = GetCommandLineW()
  If (Address = 0) Then Exit Function
  Do Until (PeekInteger(Address + (Count * 2)) = 0)
    Count = (Count + 1)
  Loop
  If (Count > 0) Then
    PlatformCommandLine = String$(Count, 0)
    If (Len(PlatformCommandLine) <> Count) Then Err.Raise 7
    Call PlatformCopy(StrPtr(PlatformCommandLine), Address, (Count * 2))
  End If
End Function

'Returns one of the PC's regional settings that Format follows (Formatting), as text; Which is UBE's own number,
'the same on every system: 1 the decimal separator, 2 the thousands separator, 3 the grouping of digits ("3;0":
'groups of three), 4 the currency symbol, 5 and 6 the currency's decimal and thousands separators, 7 its grouping,
'8 its count of decimals, 9 and 10 the order of a positive and a negative amount (Windows' ICURRENCY 0 to 3 and
'INEGCURR 0 to 15), 11 the date separator, 12 the time separator, 13 the short date, 14 the long date and 15 the
'long time (Windows' patterns: d M y H h m s t and 'text'), 16 and 17 the morning and evening designators (AM,
'PM). The words of Format's "Yes/No", "True/False" and "On/Off" are no setting: they are English on every system
'(Formatting).
Public Function PlatformRegionalText(ByVal Which As Long) As String
  On Error GoTo Failed
  Select Case Which
    Case 1
      PlatformRegionalText = PlatformLocaleText(&HE&)
    Case 2
      PlatformRegionalText = PlatformLocaleText(&HF&)
    Case 3
      PlatformRegionalText = PlatformLocaleText(&H10&)
    Case 4
      PlatformRegionalText = PlatformLocaleText(&H14&)
    Case 5
      PlatformRegionalText = PlatformLocaleText(&H16&)
    Case 6
      PlatformRegionalText = PlatformLocaleText(&H17&)
    Case 7
      PlatformRegionalText = PlatformLocaleText(&H18&)
    Case 8
      PlatformRegionalText = PlatformLocaleText(&H19&)
    Case 9
      PlatformRegionalText = PlatformLocaleText(&H1B&)
    Case 10
      PlatformRegionalText = PlatformLocaleText(&H1C&)
    Case 11
      PlatformRegionalText = PlatformLocaleText(&H1D&)
    Case 12
      PlatformRegionalText = PlatformLocaleText(&H1E&)
    Case 13
      PlatformRegionalText = PlatformLocaleText(&H1F&)
    Case 14
      PlatformRegionalText = PlatformLocaleText(&H20&)
    Case 15
      PlatformRegionalText = PlatformLocaleText(&H1003&)
    Case 16
      PlatformRegionalText = PlatformLocaleText(&H28&)
    Case 17
      PlatformRegionalText = PlatformLocaleText(&H29&)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the text of an OLE BSTR a DLL gave (Address, not 0; its length in bytes is the 4 bytes before its
'characters), with all its characters, and frees the BSTR, which became the program's when the DLL gave it (a
'Declare's Variant result, 0.0.277; Variants: VariantFromDeclare). An odd length (a BSTR of bytes) keeps its last
'byte as the low byte of a last character. The text is made in the result itself and the BSTR freed last, when
'nothing can fail any more, so it is freed exactly once. Without memory: error 7, the BSTR freed all the same.
Public Function PlatformTakeOleText(ByVal Address As LongPtr) As String
  Dim Bytes As LongLong
  Dim Count As LongLong
  Dim Number As Long

  On Error GoTo Failed
  Call PlatformCopy(VarPtr(Bytes), (Address - 4), 4)
  Count = ((Bytes + 1) \ 2)
  If (Count > 0) Then
    PlatformTakeOleText = String$(Count, 0)
    If (Len(PlatformTakeOleText) <> Count) Then Err.Raise 7
    Call PlatformCopy(StrPtr(PlatformTakeOleText), Address, Bytes)
  End If
  SysFreeString Address
  Exit Function
Failed:
  Number = Err.Number
  SysFreeString Address
  Err.Raise Number
End Function

'Returns a text setting of the user's locale (Kind: a LOCALE_ value), or "" when Windows has none. Without
'memory: error 7 (never a part of it).
Private Function PlatformLocaleText(ByVal Kind As Long) As String
  Dim Text(0 To 127) As Integer
  Dim Count As Long

  Count = GetLocaleInfoW(&H400&, Kind, VarPtr(Text(0)), 128)
  'Count includes the 0 at the end.
  If (Count < 2) Then Exit Function
  PlatformLocaleText = String$((Count - 1), 0)
  If (Len(PlatformLocaleText) <> (Count - 1)) Then Err.Raise 7
  Call PlatformCopy(StrPtr(PlatformLocaleText), VarPtr(Text(0)), ((Count - 1) * 2))
End Function

'Returns the one-digit number of a setting of the user's locale (Kind: a LOCALE_ value), or -1.
Private Function PlatformLocaleDigit(ByVal Kind As Long) As Long
  Dim Text(0 To 7) As Integer

  PlatformLocaleDigit = -1
  If (GetLocaleInfoW(&H400&, Kind, VarPtr(Text(0)), 8) < 2) Then Exit Function
  If ((Text(0) < 48) Or (Text(0) > 57)) Then Exit Function
  PlatformLocaleDigit = (Text(0) - 48)
End Function
