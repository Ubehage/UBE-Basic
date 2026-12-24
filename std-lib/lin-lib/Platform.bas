Attribute VB_Name = "Platform"
'What UBE's library needs from Linux, behind names every system's library has (std-lib/lin-lib for Linux; the
'same names as std-lib\win-lib's Platform for Windows): memory, copying and comparing it; standard output and
'input (the terminal, a pipe or a file); the PC's clock and settings for dates (the first day of the week, the
'first week of the year, the names of months and days); the regional settings Format follows; files (opening,
'reading, writing, their size); the environment and the command line. It talks to the system's C library
'(glibc, libc.so.6) through Declare. Linux's text is UTF-8: a String never goes to libc as it is (a Declare
'passes UTF-16); this module converts it to UTF-8 bytes ending in a 0 itself, and the UTF-8 libc gives back to
'Strings (broken UTF-8 as U+FFFD). Only Linux's library lists this module (UBELin.vbp).
Option Explicit

Private Declare Function LibcMalloc Lib "libc.so.6" Alias "malloc" (ByVal Bytes As LongPtr) As LongPtr
Private Declare Sub LibcFree Lib "libc.so.6" Alias "free" (ByVal Address As LongPtr)
Private Declare Function LibcMemMove Lib "libc.so.6" Alias "memmove" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Function LibcIsATTY Lib "libc.so.6" Alias "isatty" (ByVal Fd As Long) As Long
Private Declare Function LibcWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function LibcRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function LibcPoll Lib "libc.so.6" Alias "poll" (ByVal Watched As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function LibcTcGetAttr Lib "libc.so.6" Alias "tcgetattr" (ByVal Fd As Long, ByVal Settings As LongPtr) As Long
Private Declare Function LibcTcSetAttr Lib "libc.so.6" Alias "tcsetattr" (ByVal Fd As Long, ByVal Action As Long, ByVal Settings As LongPtr) As Long
Private Declare Function LibcSignal Lib "libc.so.6" Alias "signal" (ByVal Number As Long, ByVal Handler As LongPtr) As LongPtr
Private Declare Function LibcSigMask Lib "libc.so.6" Alias "pthread_sigmask" (ByVal How As Long, ByVal NewMask As LongPtr, ByVal OldMask As LongPtr) As Long
Private Declare Function LibcSignalFd Lib "libc.so.6" Alias "signalfd" (ByVal Fd As Long, ByVal Mask As LongPtr, ByVal Flags As Long) As Long
'open is variadic in C (int open(const char *, int, ...)): the mode is read only with O_CREAT. It is always
'called here with exactly its three arguments, which the x86-64 calling convention passes as for a fixed one.
Private Declare Function LibcOpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function LibcClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function LibcSeek Lib "libc.so.6" Alias "lseek" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Private Declare Function LibcAccess Lib "libc.so.6" Alias "access" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function LibcGetCwd Lib "libc.so.6" Alias "getcwd" (ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function LibcClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, ByVal Place As LongPtr) As Long
Private Declare Function LibcClockSetTime Lib "libc.so.6" Alias "clock_settime" (ByVal Clock As Long, ByVal Place As LongPtr) As Long
Private Declare Function LibcLocalTime Lib "libc.so.6" Alias "localtime_r" (ByVal Seconds As LongPtr, ByVal Parts As LongPtr) As LongPtr
Private Declare Function LibcMakeTime Lib "libc.so.6" Alias "mktime" (ByVal Parts As LongPtr) As LongLong
Private Declare Function LibcNewLocale Lib "libc.so.6" Alias "newlocale" (ByVal Categories As Long, ByVal LocaleName As LongPtr, ByVal Model As LongPtr) As LongPtr
Private Declare Function LibcLangInfo Lib "libc.so.6" Alias "nl_langinfo_l" (ByVal Item As Long, ByVal Settings As LongPtr) As LongPtr
Private Declare Function LibcStrFTime Lib "libc.so.6" Alias "strftime_l" (ByVal Buffer As LongPtr, ByVal Size As LongPtr, ByVal Style As LongPtr, ByVal Parts As LongPtr, ByVal Settings As LongPtr) As LongPtr
Private Declare Function LibcErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Function LibcFindName Lib "libc.so.6" Alias "dlsym" (ByVal Library As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function LibcTextLength Lib "libc.so.6" Alias "strlen" (ByVal Text As LongPtr) As LongPtr
Private Declare Function LibcMemCompare Lib "libc.so.6" Alias "memcmp" (ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As Long
Private Declare Function LibcCollateWide Lib "libc.so.6" Alias "wcscoll_l" (ByVal First As LongPtr, ByVal Other As LongPtr, ByVal Settings As LongPtr) As Long

'errno values (PlatformErrno after a libc call) on Linux.
Private Const ERRNO_EPERM As Long = 1
Private Const ERRNO_ENOENT As Long = 2
Private Const ERRNO_EINTR As Long = 4
Private Const ERRNO_ENOMEM As Long = 12
Private Const ERRNO_ENOTDIR As Long = 20
Private Const ERRNO_ETXTBSY As Long = 26
Private Const ERRNO_ENOSPC As Long = 28
Private Const ERRNO_ERANGE As Long = 34
Private Const ERRNO_ENAMETOOLONG As Long = 36
Private Const ERRNO_EDQUOT As Long = 122

'open's flags on x86-64 Linux: O_WRONLY 1, O_CREAT &H40, O_TRUNC &H200, O_DIRECTORY &H10000, O_CLOEXEC &H80000
'(O_RDONLY is 0); the mode of a new file is 438 (octal 666, less the umask).
Private Const OPEN_WRITE As Long = 1
Private Const OPEN_CREATE As Long = &H40&
Private Const OPEN_TRUNCATE As Long = &H200&
Private Const OPEN_DIRECTORY As Long = &H10000
Private Const OPEN_NO_INHERIT As Long = &H80000
Private Const OPEN_MODE As Long = 438

'Items of nl_langinfo_l (glibc's langinfo.h: the category in the high half, LC_NUMERIC 1, LC_TIME 2,
'LC_MONETARY 4; the index in the low half).
Private Const ITEM_DECIMAL_POINT As Long = &H10000
Private Const ITEM_THOUSANDS_SEP As Long = &H10001
Private Const ITEM_GROUPING As Long = &H10002
Private Const ITEM_ABDAY_1 As Long = &H20000
Private Const ITEM_DAY_1 As Long = &H20007
Private Const ITEM_ABMON_1 As Long = &H2000E
Private Const ITEM_MON_1 As Long = &H2001A
Private Const ITEM_AM_STR As Long = &H20026
Private Const ITEM_PM_STR As Long = &H20027
Private Const ITEM_D_FMT As Long = &H20029
Private Const ITEM_T_FMT As Long = &H2002A
Private Const ITEM_T_FMT_AMPM As Long = &H2002B
Private Const ITEM_WEEK_1STDAY As Long = &H20066
Private Const ITEM_WEEK_1STWEEK As Long = &H20067
Private Const ITEM_FIRST_WEEKDAY As Long = &H20068
Private Const ITEM_CURRENCY_SYMBOL As Long = &H40001
Private Const ITEM_MON_DECIMAL_POINT As Long = &H40002
Private Const ITEM_MON_THOUSANDS_SEP As Long = &H40003
Private Const ITEM_MON_GROUPING As Long = &H40004
Private Const ITEM_FRAC_DIGITS As Long = &H40008
Private Const ITEM_P_CS_PRECEDES As Long = &H40009
Private Const ITEM_P_SEP_BY_SPACE As Long = &H4000A
Private Const ITEM_N_CS_PRECEDES As Long = &H4000B
Private Const ITEM_N_SEP_BY_SPACE As Long = &H4000C
Private Const ITEM_P_SIGN_POSN As Long = &H4000D
Private Const ITEM_N_SIGN_POSN As Long = &H4000E

'Bytes of standard input read and not used yet (by PlatformReadConsole, PlatformReadKey or PlatformReadBytes):
'InBuffer(InStart) to InBuffer(InEnd - 1). A character split between two reads waits here for its rest.
Private InBuffer(0 To 16383) As Byte
Private InStart As Long
Private InEnd As Long

'The second half (a low surrogate) of a key above U+FFFF, for the next PlatformReadKey; 0 when none.
Private KeyLow As Long

'The terminal's settings (struct termios, 60 bytes on x86-64 glibc) as they were, and as PlatformReadKey sets
'them while it reads a key.
Private TermSaved(0 To 63) As Byte
Private TermRaw(0 To 63) As Byte

'The signals that end or stop a program from its terminal (SIGHUP 1, SIGINT 2, SIGQUIT 3, SIGTERM 15, SIGTSTP 20), as
'the first 64 bits of a sigset_t (bit n - 1 for signal n). While the terminal is set to give keys at once they are
'held (blocked), so the terminal gets its settings back before one ends or stops the program (0.0.293: Ctrl+C in
'ReadKey left the terminal without echo and line editing for a parent that did not repair it).
Private Const TERMINAL_SIGNALS As Long = &H84007
'signalfd's flags: SFD_NONBLOCK (&H800) and SFD_CLOEXEC (&H80000).
Private Const SIGNAL_FD_FLAGS As Long = &H80800
'sigset_t (128 bytes): the signals held, and the mask the thread had before (put back when they are let go).
Private SignalsHeld(0 To 15) As LongLong
Private SignalsBefore(0 To 15) As LongLong
'True while the signals are held; the signalfd that tells that one came (SignalFdMade once it is made).
Private SignalsAreHeld As Boolean
Private SignalFd As Long
Private SignalFdMade As Boolean

'What standard output and input are (0 not looked at yet, 1 a terminal, 2 a pipe, a file or nothing).
Private OutputKind As Long
Private InputKind As Long

'True once a writer to a closed pipe is no longer ended by SIGPIPE (PlatformQuietPipe).
Private PipeQuiet As Boolean

'True after PlatformSetColors wrote colors to the terminal.
Private HasColors As Boolean

'The user's locale (LC_NUMERIC, LC_TIME and LC_MONETARY from LANG, LC_ALL and LC_*), made at the first use
'(LocaleTried, set once it is made or found missing); 0 when not even the "C" locale could be made.
Private Locale As LongPtr
Private LocaleTried As Boolean

'The command line as PlatformCommandLine gives it, read once (CommandLineRead): /proc/self/cmdline always holds what
'the program was started with.
Private CommandLineText As String
Private CommandLineRead As Boolean
'The environment as PlatformEnvironment made it last: the place of libc's environ (found once), the bytes of the
'list's texts then, each with its 0 (EnvironTotal of them; 0 when no text is made), and the text made of them.
Private EnvironPlace As LongPtr
Private EnvironBytes() As Byte
Private EnvironTotal As LongLong
Private EnvironText As String

'Lets one thread at a time make or read the locale, the environment and the command line above (T43,
'LockEnter), so two threads never make them both or read one while it is made.
Private ReadOnceLock As Long

'The user's locale for comparing text (LC_CTYPE and LC_COLLATE, masks 1 and 8, from LANG, LC_ALL and LC_*), made at the
'first use under ReadOnceLock (TextLocaleTried, set once it is made or found missing; "C.UTF-8", then "C" when the
'user's cannot be made); TextLanguage the Windows locale ID of its language, for Strings' tables of ligatures (&H7F, the
'invariant locale's, which has none, for a language not in them).
Private TextLocale As LongPtr
Private TextLanguage As Long
Private TextLocaleTried As Boolean
'The set of Windows' expansions (LocaleExpansionSet) of the user's locale, and whether it is Japanese, found with it
'from its name.
Private TextSet As Long
Private TextJapanese As Boolean

'The tables of PlatformTextWide (PlatformTextTableMake), one for each set of expansions StrComp has used, made at its
'first use and kept (under ReadOnceLock): the set and the table's address.
Private TextTableSets(0 To 63) As Long
Private TextTables(0 To 63) As LongPtr
Private TextTableCount As Long

'The locales of the Windows locale IDs StrComp has used (PlatformTextSettings, under ReadOnceLock): the ID, glibc's
'locale (0 for one not installed), its set of expansions, its table (0 until made) and whether it is Japanese. Windows
'accepts 468 IDs (LocaleNames), so the list never fills.
Private TextCacheIds(0 To 511) As LongLong
Private TextCacheLocales(0 To 511) As LongPtr
Private TextCacheSets(0 To 511) As Long
Private TextCacheTables(0 To 511) As LongPtr
Private TextCacheJapanese(0 To 511) As Boolean
Private TextCacheCount As Long

'Returns errno, the error of the last libc call that failed. Read here, through __errno_location: the library's
'own Declare calls leave Err.LastDllError as the program left it (modEmit), so it never holds their error.
Private Function PlatformErrno() As Long
  PlatformErrno = PeekLong(LibcErrnoPlace())
End Function

'Returns the address of a new block of Bytes bytes, or 0 when there is no memory for it (malloc).
Public Function PlatformAllocate(ByVal Bytes As LongPtr) As LongPtr
  If (Bytes < 0) Then Exit Function
  PlatformAllocate = LibcMalloc(Bytes)
End Function

'Gives back a block made by PlatformAllocate (0 is nothing to give back).
Public Sub PlatformFree(ByVal Address As LongPtr)
  If (Address <> 0) Then LibcFree Address
End Sub

'Returns the text of an OLE BSTR a DLL gave (Windows' VariantFromDeclare does; 0.0.277): Linux has no OLE, and a
'Declare's Variant result never holds one here (modEmit: EmitDeclareVariantResult gives error 13 for a String), so
'this is error 13 too.
Public Function PlatformTakeOleText(ByVal Address As LongPtr) As String
  Err.Raise 13
End Function

'Copies Length bytes from Source to Destination; the two may overlap (memmove).
Public Sub PlatformCopy(ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
  If (Length <= 0) Then Exit Sub
  Call LibcMemMove(Destination, Source, Length)
End Sub

'Returns how many bytes at the start of First and Other (Length bytes each) are the same (as Windows'
'RtlCompareMemory): eight bytes at a time while they are equal, then byte by byte.
Public Function PlatformCompare(ByVal First As LongPtr, ByVal Other As LongPtr, ByVal Length As LongPtr) As LongPtr
  Dim Done As LongPtr

  Do While ((Length - Done) >= 8)
    If (PeekLongLong(First + Done) <> PeekLongLong(Other + Done)) Then Exit Do
    Done = (Done + 8)
  Loop
  Do While (Done < Length)
    If (PeekByte(First + Done) <> PeekByte(Other + Done)) Then Exit Do
    Done = (Done + 1)
  Loop
  PlatformCompare = Done
End Function

'Makes sure the program has somewhere to write and read (Console.Show). A Linux program has no console window
'to open: it writes to the terminal it was started in, or to the pipe or file given to it, so nothing is
'opened and it returns False (as Windows' does when the program already has its console).
Public Function PlatformOpenConsole() As Boolean
  PlatformOpenConsole = False
End Function

'Closes what PlatformOpenConsole opened: nothing on Linux.
Public Sub PlatformCloseConsole()
End Sub

'Returns True when names of files and of environment variables are the same in upper and lower case (Files,
'Environ): on Linux they differ (LANGUAGE.md "Linux").
Public Function PlatformNamesFoldCase() As Boolean
  PlatformNamesFoldCase = False
End Function

'Returns True when standard output is a terminal (isatty), which PlatformWriteConsole writes UTF-16 text to;
'otherwise it is a pipe or a file, which takes bytes (PlatformWriteBytes).
Public Function PlatformOutputIsConsole() As Boolean
  If (OutputKind = 0) Then
    If (LibcIsATTY(1) <> 0) Then OutputKind = 1 Else OutputKind = 2
  End If
  PlatformOutputIsConsole = (OutputKind = 1)
End Function

'Writes Count UTF-16 units from Address to the terminal, as UTF-8 (a surrogate pair is one character, a
'surrogate without its other half U+FFFD). What it does not take is dropped.
Public Sub PlatformWriteConsole(ByVal Address As LongPtr, ByVal Count As LongLong)
  Dim Bytes(0 To 12299) As Byte
  Dim High As Long
  Dim Piece As LongLong
  Dim Used As LongLong

  Do While (Count > 0)
    If (Count > 4096) Then Piece = 4096 Else Piece = Count
    Used = PlatformUtf8OfUnits(Address, Piece, Bytes, 0, High)
    If ((Piece = Count) And (High <> 0)) Then
      Used = PlatformPutUtf8(Bytes, Used, &HFFFD&)
      High = 0
    End If
    Call PlatformWriteBytes(VarPtr(Bytes(0)), Used)
    Address = (Address + (Piece * 2))
    Count = (Count - Piece)
  Loop
End Sub

'Writes Count bytes from Address to standard output (write to 1, again after a signal broke in). What it does
'not take (a closed pipe, no output) is dropped.
Public Sub PlatformWriteBytes(ByVal Address As LongPtr, ByVal Count As LongLong)
  PlatformWriteTo 1, Address, Count
End Sub

'Writes Count bytes from Address to standard error (2), as PlatformWriteBytes writes to standard output (0.0.300:
'the message of a run-time error that ends the program).
Public Sub PlatformWriteErrorBytes(ByVal Address As LongPtr, ByVal Count As LongLong)
  PlatformWriteTo 2, Address, Count
End Sub

'Writes Count bytes from Address to the file descriptor Descriptor, again after a signal broke in; what it does not
'take (a closed pipe, no output) is dropped.
Private Sub PlatformWriteTo(ByVal Descriptor As Long, ByVal Address As LongPtr, ByVal Count As LongLong)
  Dim Piece As LongLong
  Dim Written As LongPtr

  PlatformQuietPipe
  Do While (Count > 0)
    If (Count > 1048576) Then Piece = 1048576 Else Piece = Count
    Written = LibcWrite(Descriptor, Address, Piece)
    If (Written < 0) Then
      If (PlatformErrno() <> ERRNO_EINTR) Then Exit Do
    ElseIf (Written = 0) Then
      Exit Do
    Else
      Address = (Address + Written)
      Count = (Count - Written)
    End If
  Loop
End Sub

'Makes a write to a pipe whose reader has gone fail instead of ending the program (SIGPIPE, 13, ignored: SIG_IGN
'is 1), so such output is dropped as on Windows. Done once, at the first write.
Private Sub PlatformQuietPipe()
  If PipeQuiet Then Exit Sub
  Call LibcSignal(13, 1)
  PipeQuiet = True
End Sub

'Returns False: on Linux the message of an error that ends the program always goes to standard error (a program has
'no windowed form here; Windows shows a box when there is none, 0.0.300).
Public Function PlatformErrorShowsBox() As Boolean
  PlatformErrorShowsBox = False
End Function

'Writes the system's line end (LF) to standard error, with no String (the message of an error that ends the program,
'which comes also with the memory full).
Public Sub PlatformWriteErrorLineEnd()
  On Error Resume Next
  Dim Bytes(0 To 0) As Byte

  Bytes(0) = 10
  PlatformWriteErrorBytes VarPtr(Bytes(0)), 1
End Sub

'Does nothing: Windows shows the message of an error that ends a program with no standard error in a box
'(PlatformErrorShowsBox is always False here, so this is never called).
Public Sub PlatformErrorBox(ByVal Text As LongPtr, ByVal Title As LongPtr)
End Sub

'Returns the system's line end: LF. Without memory: error 7.
Public Function PlatformLineEnd() As String
  PlatformLineEnd = ChrW$(10)
  If (Len(PlatformLineEnd) <> 1) Then Err.Raise 7
End Function

'Returns True when standard input is a terminal (isatty), which PlatformReadConsole and PlatformReadKey read;
'otherwise it is a pipe, a file or nothing, which gives bytes (PlatformReadBytes).
Public Function PlatformInputIsConsole() As Boolean
  If (InputKind = 0) Then
    If (LibcIsATTY(0) <> 0) Then InputKind = 1 Else InputKind = 2
  End If
  PlatformInputIsConsole = (InputKind = 1)
End Function

'Reads at most Count UTF-16 units from the terminal to Address, waiting for a line; returns how many were read,
'0 when nothing can be read any more: Ctrl+D at the start of a line (read gives 0), as Ctrl+Z ends the input on
'Windows. The terminal gives UTF-8: a character whose bytes did not all come yet waits for its rest; one cut
'off by the end of the input is U+FFFD.
Public Function PlatformReadConsole(ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Units As LongLong
  Dim Used As LongLong
  Dim Got As LongPtr

  If (Count <= 0) Then Exit Function
  Do
    If (InEnd > InStart) Then
      Units = PlatformUnitsOfUtf8(VarPtr(InBuffer(InStart)), (InEnd - InStart), Address, Count, True, Used)
      If (Units > 0) Then
        PlatformTakeInput Used
        PlatformReadConsole = Units
        Exit Function
      End If
    End If
    PlatformCompactInput
    Got = PlatformReadInput(VarPtr(InBuffer(InEnd)), (16384 - InEnd))
    If (Got <= 0) Then
      If (InEnd > InStart) Then
        Units = PlatformUnitsOfUtf8(VarPtr(InBuffer(InStart)), (InEnd - InStart), Address, Count, False, Used)
        PlatformTakeInput Used
        PlatformReadConsole = Units
      End If
      Exit Function
    End If
    InEnd = (InEnd + Got)
  Loop
End Function

'Reads at most Count bytes from standard input to Address (bytes read before and not used yet first); returns
'how many were read, 0 at the end of the input (also of a closed pipe, or with no input at all).
Public Function PlatformReadBytes(ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Held As Long
  Dim Got As LongPtr

  If (Count <= 0) Then Exit Function
  Held = (InEnd - InStart)
  If (Held > 0) Then
    If (Held > Count) Then Held = Count
    Call PlatformCopy(Address, VarPtr(InBuffer(InStart)), Held)
    PlatformTakeInput Held
    PlatformReadBytes = Held
    Exit Function
  End If
  Got = PlatformReadInput(Address, Count)
  If (Got < 0) Then Got = 0
  PlatformReadBytes = Got
End Function

'Returns True when PlatformReadBytes would not wait: bytes are held, or standard input has bytes, is at its end
'(a closed pipe) or is a file (poll); also when poll fails, as Windows' returns True when it cannot tell.
Public Function PlatformBytesWaiting() As Boolean
  PlatformBytesWaiting = True
  If (InEnd > InStart) Then Exit Function
  PlatformBytesWaiting = (PlatformPoll(0) <> 0)
End Function

'Returns the next key pressed on the terminal (PlatformInputIsConsole must be True), as Windows' version gives
'it: its character (1 to 65535; a character above U+FFFF is its two surrogates, one at each call), or &H10000
'plus the PC scan code of a key without one (an arrow, F1). The terminal is set to give each key at once and not
'to show it (termios: no ICANON, ECHO, IEXTEN, ICRNL or IXON), and set back before it returns. Backspace is 8,
'Enter 13. The escape sequences of arrows, Home, End, Page Up and Down, Insert, Delete and F1 to F12 become
'their scan codes; Esc with nothing after it within 50 ms is Esc (27). Without Wait it returns -1 at once when no
'key is waiting; it also returns -1 when the terminal cannot be read.
Public Function PlatformReadKey(ByVal Wait As Boolean) As Long
  'Resume Next: the terminal and its signals are always set back, whatever fails between.
  On Error Resume Next
  Dim Code As Long
  Dim Key As Long

  PlatformReadKey = -1
  If (KeyLow <> 0) Then
    PlatformReadKey = KeyLow
    KeyLow = 0
    Exit Function
  End If
  If Not PlatformRawTerminal() Then Exit Function
  Do
    If Wait Then Code = PlatformKeyByte(-1) Else Code = PlatformKeyByte(0)
    If (Code < 0) Then Exit Do
    Key = PlatformKeyOf(Code)
    If (Key > 0) Then
      PlatformReadKey = Key
      Exit Do
    End If
  Loop
  PlatformRestoreTerminal
End Function

'Sets the terminal to give each key as it is pressed, without showing it (TermRaw), after keeping its settings
'(TermSaved). struct termios on x86-64 glibc: c_iflag at 0, c_lflag at 12 (each 32 bits), c_cc at 17 (VTIME
'index 5, VMIN index 6). Cleared: ICRNL (256) and IXON (1024) of c_iflag, so Enter is 13 and Ctrl+S and Ctrl+Q
'are keys; ICANON (2), ECHO (8) and IEXTEN (32768) of c_lflag. ISIG stays: Ctrl+C ends the program, as on
'Windows. Returns False when standard input is no terminal.
Private Function PlatformRawTerminal() As Boolean
  Dim Flags As Long

  If (LibcTcGetAttr(0, VarPtr(TermSaved(0))) <> 0) Then Exit Function
  Call PlatformCopy(VarPtr(TermRaw(0)), VarPtr(TermSaved(0)), 64)
  Flags = PeekLong(VarPtr(TermRaw(0)))
  PokeLong VarPtr(TermRaw(0)), (Flags And (Not (256 Or 1024)))
  Flags = PeekLong(VarPtr(TermRaw(12)))
  PokeLong VarPtr(TermRaw(12)), (Flags And (Not (2 Or 8 Or 32768)))
  TermRaw(17 + 5) = 0
  TermRaw(17 + 6) = 1
  'TCSANOW (0): at once, keeping what was typed already.
  PlatformHoldSignals
  If (LibcTcSetAttr(0, 0, VarPtr(TermRaw(0))) <> 0) Then
    PlatformReleaseSignals
    Exit Function
  End If
  PlatformRawTerminal = True
End Function

'Gives the terminal back the settings PlatformRawTerminal kept, then lets the held signals go: one that came while
'they were held acts now (it may end or stop the program), with the terminal as it was.
Private Sub PlatformRestoreTerminal()
  Call LibcTcSetAttr(0, 0, VarPtr(TermSaved(0)))
  PlatformReleaseSignals
End Sub

'Holds the terminal signals (pthread_sigmask SIG_BLOCK, 0), keeping the thread's mask, and makes or updates the
'signalfd that tells when one came. A signal the program held already itself is not watched, so it stays the
'program's. When the signalfd cannot be made the signals are not held (the terminal keeps its settings then, as
'before 0.0.293, should one end the program).
Private Sub PlatformHoldSignals()
  Dim Watched(0 To 15) As LongLong

  SignalsHeld(0) = TERMINAL_SIGNALS
  If (LibcSigMask(0, VarPtr(SignalsHeld(0)), VarPtr(SignalsBefore(0))) <> 0) Then Exit Sub
  SignalsAreHeld = True
  Watched(0) = (SignalsHeld(0) And (Not SignalsBefore(0)))
  If SignalFdMade Then
    If (LibcSignalFd(SignalFd, VarPtr(Watched(0)), SIGNAL_FD_FLAGS) >= 0) Then Exit Sub
  Else
    SignalFd = LibcSignalFd(-1, VarPtr(Watched(0)), SIGNAL_FD_FLAGS)
    If (SignalFd >= 0) Then
      SignalFdMade = True
      Exit Sub
    End If
  End If
  PlatformReleaseSignals
End Sub

'Puts back the mask the thread had before PlatformHoldSignals (SIG_SETMASK, 2): a signal that came meanwhile acts now.
Private Sub PlatformReleaseSignals()
  If Not SignalsAreHeld Then Exit Sub
  SignalsAreHeld = False
  Call LibcSigMask(2, VarPtr(SignalsBefore(0)), 0)
End Sub

'A terminal signal came while the terminal gives keys at once: gives the terminal its settings back and lets the
'signal act (it may end or stop the program), then, when the program goes on (the signal was ignored, handled, or
'the program was stopped and continued), sets the terminal again from the settings it has now. False when the
'terminal cannot be set again.
Private Function PlatformSignalCame() As Boolean
  PlatformRestoreTerminal
  PlatformSignalCame = PlatformRawTerminal()
End Function

'Waits at most Timeout milliseconds (-1: as long as it takes) for standard input to have something to read, or for
'a held terminal signal (poll on two struct pollfd: fd 0 and the signalfd, events POLLIN (1)). Returns 1 when input
'is ready, 0 when none came in time, 2 when a signal came, -1 when poll failed.
Private Function PlatformPollKeys(ByVal Timeout As Long) As Long
  Dim Watched(0 To 3) As Long
  Dim Result As Long

  Do
    Watched(0) = 0
    Watched(1) = 1
    Watched(2) = SignalFd
    Watched(3) = 1
    Result = LibcPoll(VarPtr(Watched(0)), 2, Timeout)
    If (Result >= 0) Then Exit Do
    If (PlatformErrno() <> ERRNO_EINTR) Then
      PlatformPollKeys = -1
      Exit Function
    End If
  Loop
  If (Result = 0) Then Exit Function
  If ((Watched(3) And &HFFFF0000) <> 0) Then
    PlatformPollKeys = 2
  Else
    PlatformPollKeys = 1
  End If
End Function

'Returns the key that starts with the byte First (PlatformReadKey), reading the bytes that belong to it; 0 for a
'sequence that is passed over.
Private Function PlatformKeyOf(ByVal First As Long) As Long
  If (First = 27) Then
    PlatformKeyOf = PlatformEscapeKey()
  ElseIf (First = 127) Then
    'Backspace: the terminal sends DEL, Windows gives 8.
    PlatformKeyOf = 8
  ElseIf (First = 0) Then
    'Ctrl+Space (NUL): Windows gives no character, so its scan code (57).
    PlatformKeyOf = (&H10000 + 57)
  ElseIf (First < &H80&) Then
    PlatformKeyOf = First
  Else
    PlatformKeyOf = PlatformUtf8Key(First)
  End If
End Function

'Reads the rest of a key that starts with Esc (27) and returns it as PlatformReadKey does: the escape sequences
'(Esc [ or Esc O, numbers and ; then a final byte) of the arrows, Home, End, Page Up, Page Down, Insert, Delete
'and F1 to F12 as &H10000 + the PC scan code (Shift, Ctrl and Alt do not change it, as on Windows), Shift+Tab as
'Tab (9). Esc alone (nothing more within 50 ms) or before another key is Esc (that key comes next). A sequence it
'does not know returns 0 (passed over).
Private Function PlatformEscapeKey() As Long
  Dim Intro As Long
  Dim Code As Long
  Dim Number As Long
  Dim NumberDone As Boolean
  Dim Length As Long
  Dim Scan As Long

  PlatformEscapeKey = 27
  Intro = PlatformKeyByte(50)
  If (Intro < 0) Then Exit Function
  If ((Intro <> 91) And (Intro <> 79)) Then
    InStart = (InStart - 1)
    Exit Function
  End If
  PlatformEscapeKey = 0
  Do
    Code = PlatformKeyByte(50)
    If (Code < 0) Then Exit Function
    Length = (Length + 1)
    If ((Intro = 91) And (Code = 91) And (Length = 1)) Then
      'The Linux console's F1 to F5: Esc [ [ A to E.
      Code = PlatformKeyByte(50)
      If ((Code >= 65) And (Code <= 69)) Then PlatformEscapeKey = (&H10000 + (59 + (Code - 65)))
      Exit Function
    End If
    If ((Code >= 48) And (Code <= 57)) Then
      If ((Not NumberDone) And (Number < 1000)) Then Number = ((Number * 10) + (Code - 48))
    ElseIf (Code = 59) Then
      NumberDone = True
    ElseIf ((Code >= 64) And (Code <= 126)) Then
      Exit Do
    End If
    If (Length > 16) Then Exit Function
  Loop
  Select Case Code
    Case 65
      Scan = 72
    Case 66
      Scan = 80
    Case 67
      Scan = 77
    Case 68
      Scan = 75
    Case 72
      Scan = 71
    Case 70
      Scan = 79
    Case 80 To 83
      'P Q R S: F1 to F4.
      Scan = (59 + (Code - 80))
    Case 90
      'Z: Shift+Tab.
      PlatformEscapeKey = 9
    Case 126
      'Esc [ n ~ (Home 1 or 7, Insert 2, Delete 3, End 4 or 8, Page Up 5, Page Down 6, F1 to F5 11 to 15, F6
      'to F10 17 to 21, F11 23, F12 24).
      Select Case Number
        Case 1, 7
          Scan = 71
        Case 2
          Scan = 82
        Case 3
          Scan = 83
        Case 4, 8
          Scan = 79
        Case 5
          Scan = 73
        Case 6
          Scan = 81
        Case 11 To 15
          Scan = (59 + (Number - 11))
        Case 17 To 21
          Scan = (64 + (Number - 17))
        Case 23
          Scan = 87
        Case 24
          Scan = 88
      End Select
  End Select
  If (Scan > 0) Then PlatformEscapeKey = (&H10000 + Scan)
End Function

'Reads the rest of a key whose first byte First is 128 or more (a UTF-8 character) and returns its UTF-16 unit:
'for a character above U+FFFF its high surrogate, the low one kept for the next PlatformReadKey (KeyLow). Broken
'UTF-8 is U+FFFD (a byte that is not a follower is read again as the next key).
Private Function PlatformUtf8Key(ByVal First As Long) As Long
  Dim Need As Long
  Dim Least As Long
  Dim Code As Long
  Dim Index As Long
  Dim Follow As Long

  If ((First >= &HC2&) And (First <= &HDF&)) Then
    Code = (First And &H1F&)
    Need = 1
    Least = &H80&
  ElseIf ((First >= &HE0&) And (First <= &HEF&)) Then
    Code = (First And &HF&)
    Need = 2
    Least = &H800&
  ElseIf ((First >= &HF0&) And (First <= &HF4&)) Then
    Code = (First And 7)
    Need = 3
    Least = &H10000
  Else
    Code = &HFFFD&
  End If
  For Index = 1 To Need
    Follow = PlatformKeyByte(50)
    If (Follow < 0) Then
      Code = &HFFFD&
      Least = 0
      Exit For
    End If
    If ((Follow And &HC0&) <> &H80&) Then
      InStart = (InStart - 1)
      Code = &HFFFD&
      Least = 0
      Exit For
    End If
    Code = ((Code * 64) Or (Follow And 63))
  Next Index
  If ((Code < Least) Or ((Code >= &HD800&) And (Code <= &HDFFF&)) Or (Code > &H10FFFF)) Then Code = &HFFFD&
  If (Code >= &H10000) Then
    KeyLow = (&HDC00& + ((Code - &H10000) And 1023))
    Code = (&HD800& + ((Code - &H10000) \ 1024))
  End If
  PlatformUtf8Key = Code
End Function

'Returns the next byte of standard input for a key: a held one first, else read. Timeout: -1 waits as long as
'it takes, otherwise the milliseconds to wait for one (poll). Returns -1 when none came in time, -2 at the end of
'the input or when it cannot be read. Right after a byte is returned, InStart - 1 gives it back.
Private Function PlatformKeyByte(ByVal Timeout As Long) As Long
  Dim Got As LongPtr
  Dim Ready As Long

  If (InEnd > InStart) Then
    PlatformKeyByte = InBuffer(InStart)
    InStart = (InStart + 1)
    Exit Function
  End If
  InStart = 0
  InEnd = 0
  If SignalsAreHeld Then
    'The terminal gives keys at once and its signals are held: wait for a key or a signal.
    Do
      Ready = PlatformPollKeys(Timeout)
      If (Ready <> 2) Then Exit Do
      If Not PlatformSignalCame() Then
        PlatformKeyByte = -2
        Exit Function
      End If
    Loop
    If (Ready = 0) Then
      PlatformKeyByte = -1
      Exit Function
    End If
  ElseIf (Timeout >= 0) Then
    If (PlatformPoll(Timeout) <= 0) Then
      PlatformKeyByte = -1
      Exit Function
    End If
  End If
  Got = PlatformReadInput(VarPtr(InBuffer(0)), 16384)
  If (Got <= 0) Then
    PlatformKeyByte = -2
    Exit Function
  End If
  InEnd = Got
  PlatformKeyByte = InBuffer(0)
  InStart = 1
End Function

'Waits at most Timeout milliseconds (0: not at all) for standard input to have something to read (poll on one
'struct pollfd: fd 0, events POLLIN (1), revents 0). Returns poll's result: above 0 ready, 0 not, -1 failed.
Private Function PlatformPoll(ByVal Timeout As Long) As Long
  Dim Watched(0 To 1) As Long

  Watched(0) = 0
  Watched(1) = 1
  PlatformPoll = LibcPoll(VarPtr(Watched(0)), 1, Timeout)
End Function

'Reads at most Size bytes from standard input to Address (read on 0, again after a signal broke in); returns
'how many, 0 at the end, -1 when it failed.
Private Function PlatformReadInput(ByVal Address As LongPtr, ByVal Size As LongPtr) As LongPtr
  Dim Got As LongPtr

  Do
    Got = LibcRead(0, Address, Size)
    If (Got >= 0) Then Exit Do
    If (PlatformErrno() <> ERRNO_EINTR) Then Exit Do
  Loop
  PlatformReadInput = Got
End Function

'Marks Count held bytes of standard input as used.
Private Sub PlatformTakeInput(ByVal Count As LongLong)
  InStart = (InStart + Count)
  If (InStart >= InEnd) Then
    InStart = 0
    InEnd = 0
  End If
End Sub

'Moves the held bytes of standard input to the start of InBuffer, to make room after them.
Private Sub PlatformCompactInput()
  If (InStart = 0) Then Exit Sub
  If (InEnd > InStart) Then Call PlatformCopy(VarPtr(InBuffer(0)), VarPtr(InBuffer(InStart)), (InEnd - InStart))
  InEnd = (InEnd - InStart)
  InStart = 0
End Sub

'Gives the terminal's colors now (ConsoleStream): -1 and -1, its own, as a terminal does not say which they are.
Public Sub PlatformCurrentColors(ByRef Fore As Long, ByRef Back As Long)
  Fore = -1
  Back = -1
End Sub

'Returns True when the terminal shows RGB colors: it says so in COLORTERM (truecolor or 24bit), as terminals
'that can do it set; others, and Linux's own text console, show 16.
Public Function PlatformShowsRGB() As Boolean
  'Resume Next: without memory for COLORTERM the terminal counts as one of 16 colors.
  On Error Resume Next
  Dim Said As String

  Said = LCase$(Environ("COLORTERM"))
  PlatformShowsRGB = ((Said = "truecolor") Or (Said = "24bit"))
End Function

'Sets the colors of the text written to the terminal from now on, as ConsoleStream keeps them (-1 the terminal's
'own, QBasic's 0 to 15, or an RGB value), written as ANSI's SGR sequence (StreamColorSequence). To a pipe or a
'file nothing happens.
Public Sub PlatformSetColors(ByVal Fore As Long, ByVal Back As Long)
  Dim Units(0 To 63) As Integer

  If Not PlatformOutputIsConsole() Then Exit Sub
  Call PlatformWriteConsole(VarPtr(Units(0)), StreamColorSequence(Fore, Back, Units))
  HasColors = True
End Sub

'Gives the terminal back its own colors (Esc [ 0 m), when PlatformSetColors changed them. Makes no String, so it
'cannot fail.
Public Sub PlatformResetColors()
  Dim Units(0 To 3) As Integer

  If Not HasColors Then Exit Sub
  If Not PlatformOutputIsConsole() Then Exit Sub
  Units(0) = 27
  Units(1) = 91
  Units(2) = 48
  Units(3) = 109
  Call PlatformWriteConsole(VarPtr(Units(0)), 4)
End Sub

'Returns the first day of the week of the user's locale as VB6 numbers it (1 Sunday to 7 Saturday). glibc gives
'it as _NL_TIME_FIRST_WEEKDAY (1 the first day of _NL_TIME_WEEK_1STDAY's week, a date: 19971130 a Sunday,
'19971201 a Monday). Monday (as ISO) when Linux does not say. Without memory: error 7.
Public Function PlatformFirstDayOfWeek() As Long
  Dim First As Long
  Dim Origin As LongLong

  On Error GoTo Failed
  PlatformFirstDayOfWeek = 2
  If (PlatformLocale() = 0) Then Exit Function
  First = PlatformLocaleByte(ITEM_FIRST_WEEKDAY)
  If ((First < 1) Or (First > 7)) Then Exit Function
  'A number, not an address: the low 32 bits of what nl_langinfo_l returns.
  Origin = (LibcLangInfo(ITEM_WEEK_1STDAY, Locale) And 4294967295)
  If (Origin = 19971201) Then
    PlatformFirstDayOfWeek = ((First Mod 7) + 1)
  Else
    PlatformFirstDayOfWeek = First
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the first week of the year of the user's locale as VB6 numbers it (1 the week of January 1, 2 the first
'with four days, 3 the first full week), from glibc's _NL_TIME_WEEK_1STWEEK (the days the first week has at
'least: 1, 4 or 7). The first four-day week (as ISO) when Linux does not say. Without memory: error 7.
Public Function PlatformFirstWeekOfYear() As Long
  On Error GoTo Failed
  Select Case PlatformLocaleByte(ITEM_WEEK_1STWEEK)
    Case 1
      PlatformFirstWeekOfYear = 1
    Case 7
      PlatformFirstWeekOfYear = 3
    Case Else
      PlatformFirstWeekOfYear = 2
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Gives the PC's local date and time now (clock_gettime of CLOCK_REALTIME, then localtime_r): the year, month and
'day, and the milliseconds since midnight. When the clock cannot be read: 1970-01-01, midnight.
Public Sub PlatformLocalTime(ByRef CalendarYear As Long, ByRef CalendarMonth As Long, ByRef CalendarDay As Long, ByRef Milliseconds As Long)
  Dim Spec(0 To 1) As LongLong
  Dim Parts(0 To 15) As Long
  Dim Seconds As Long

  CalendarYear = 1970
  CalendarMonth = 1
  CalendarDay = 1
  Milliseconds = 0
  'struct timespec: tv_sec, tv_nsec (64 bits each).
  If (LibcClockGetTime(0, VarPtr(Spec(0))) <> 0) Then Exit Sub
  'struct tm (56 bytes): tm_sec, tm_min, tm_hour, tm_mday, tm_mon (0 to 11), tm_year (since 1900), ... (ints).
  If (LibcLocalTime(VarPtr(Spec(0)), VarPtr(Parts(0))) = 0) Then Exit Sub
  CalendarYear = (Parts(5) + 1900)
  CalendarMonth = (Parts(4) + 1)
  CalendarDay = Parts(3)
  Seconds = Parts(0)
  'A leap second (60) counts as the last one of the minute.
  If (Seconds > 59) Then Seconds = 59
  Milliseconds = ((((((Parts(2) * 60) + Parts(1)) * 60) + Seconds) * 1000) + (Spec(1) \ 1000000))
End Sub

'Sets the PC's local date and time (mktime, then clock_settime of CLOCK_REALTIME): the year, month and day, and
'the milliseconds since midnight. Returns 0 when it is set, 70 when the program may not set the clock (EPERM: VB6's
'Permission denied; a program without root's rights), 5 when the date is not taken (VB6: Invalid procedure call;
'as Windows', the years 1601 to 9999 only).
Public Function PlatformSetLocalTime(ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long, ByVal Milliseconds As Long) As Long
  Dim Spec(0 To 1) As LongLong
  Dim Parts(0 To 15) As Long
  Dim Seconds As LongLong

  PlatformSetLocalTime = 5
  If ((CalendarYear < 1601) Or (CalendarYear > 9999)) Then Exit Function
  If ((Milliseconds < 0) Or (Milliseconds >= 86400000)) Then Exit Function
  'struct tm: tm_sec, tm_min, tm_hour, tm_mday, tm_mon (0 to 11), tm_year (since 1900), tm_wday, tm_yday, tm_isdst
  '(-1: mktime finds out whether summer time is on).
  Parts(0) = ((Milliseconds \ 1000) Mod 60)
  Parts(1) = ((Milliseconds \ 60000) Mod 60)
  Parts(2) = (Milliseconds \ 3600000)
  Parts(3) = CalendarDay
  Parts(4) = (CalendarMonth - 1)
  Parts(5) = (CalendarYear - 1900)
  Parts(8) = -1
  Seconds = LibcMakeTime(VarPtr(Parts(0)))
  If (Seconds = -1) Then Exit Function
  'mktime moves a day that does not exist (February 30) into the next month: Windows refuses it.
  If ((Parts(3) <> CalendarDay) Or (Parts(4) <> (CalendarMonth - 1)) Or (Parts(5) <> (CalendarYear - 1900))) Then Exit Function
  Spec(0) = Seconds
  Spec(1) = ((Milliseconds Mod 1000) * 1000000)
  If (LibcClockSetTime(0, VarPtr(Spec(0))) = 0) Then
    PlatformSetLocalTime = 0
  ElseIf (PlatformErrno() = ERRNO_EPERM) Then
    PlatformSetLocalTime = 70
  End If
End Function

'Returns the name of a month (1 to 12) in the user's language, or its short form, as VB6's MonthName gives it:
'the form that stands alone (strftime's %OB and %Ob, glibc's alternative names, which differ from %B in
'languages that inflect, such as Russian); MON_1 and ABMON_1 on when strftime does not know %OB (glibc before
'2.27). "" for another number. Without memory: error 7.
Public Function PlatformMonthName(ByVal CalendarMonth As Long, ByVal Abbreviate As Boolean) As String
  Dim Text As String

  On Error GoTo Failed
  If ((CalendarMonth < 1) Or (CalendarMonth > 12)) Then Exit Function
  If Abbreviate Then
    Text = PlatformMonthText("%Ob", CalendarMonth)
    If ((Len(Text) = 0) Or (Left$(Text, 1) = "%")) Then Text = PlatformLocaleText((ITEM_ABMON_1 + (CalendarMonth - 1)))
  Else
    Text = PlatformMonthText("%OB", CalendarMonth)
    If ((Len(Text) = 0) Or (Left$(Text, 1) = "%")) Then Text = PlatformLocaleText((ITEM_MON_1 + (CalendarMonth - 1)))
  End If
  PlatformMonthName = Text
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns what strftime_l writes by Style for a day in the month CalendarMonth (1 to 12) in the user's locale, or
'"" when it writes nothing. Without memory: error 7.
Private Function PlatformMonthText(ByVal Style As String, ByVal CalendarMonth As Long) As String
  Dim Parts(0 To 15) As Long
  Dim Buffer(0 To 255) As Byte
  Dim Pattern() As Byte
  Dim Fault As Long
  Dim Count As LongPtr

  On Error GoTo Failed
  If (PlatformLocale() = 0) Then Exit Function
  If Not PlatformCText(Style, Pattern, Fault) Then
    If (Fault <> 0) Then Err.Raise Fault
    Exit Function
  End If
  'struct tm: the 1st (tm_mday) of the month (tm_mon, 0 to 11) in 2000 (tm_year 100).
  Parts(3) = 1
  Parts(4) = (CalendarMonth - 1)
  Parts(5) = 100
  Count = LibcStrFTime(VarPtr(Buffer(0)), 256, VarPtr(Pattern(0)), VarPtr(Parts(0)), Locale)
  If ((Count <= 0) Or (Count > 255)) Then Exit Function
  PlatformMonthText = PlatformTextOfBytes(VarPtr(Buffer(0)), Count)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the name of a day of the week (1 Monday to 7 Sunday) in the user's language, or its short form
'(nl_langinfo's DAY_1 and ABDAY_1 on, which start with Sunday), as VB6's WeekdayName gives it. "" for another
'number. Without memory: error 7.
Public Function PlatformDayName(ByVal DayOfWeek As Long, ByVal Abbreviate As Boolean) As String
  On Error GoTo Failed
  If ((DayOfWeek < 1) Or (DayOfWeek > 7)) Then Exit Function
  If Abbreviate Then
    PlatformDayName = PlatformLocaleText((ITEM_ABDAY_1 + (DayOfWeek Mod 7)))
  Else
    PlatformDayName = PlatformLocaleText((ITEM_DAY_1 + (DayOfWeek Mod 7)))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes Count UTF-16 characters (at Source) as bytes of the PC's ANSI code page at Target, at most Bytes of
'them, and returns how many it wrote, 0 when it could not; with Bytes 0 it returns how many it needs (StrConv
'with vbFromUnicode). Linux's code page is Windows-1252 (owner, 2026-12-16): one byte for each unit, the
'closest character or "?" where 1252 has none, as Windows' WideCharToMultiByte gives them (PlatformAnsiByte).
Public Function PlatformToAnsi(ByVal Source As LongPtr, ByVal Count As Long, ByVal Target As LongPtr, ByVal Bytes As Long) As Long
  Dim Index As Long

  If (Count <= 0) Then Exit Function
  If (Bytes = 0) Then
    PlatformToAnsi = Count
    Exit Function
  End If
  If ((Target = 0) Or (Bytes < Count)) Then Exit Function
  For Index = 0 To (Count - 1)
    PokeByte (Target + Index), PlatformAnsiByte((PeekInteger(Source + (Index * 2)) And &HFFFF&))
  Next Index
  PlatformToAnsi = Count
End Function

'Writes Bytes bytes of the PC's ANSI code page (at Source) as UTF-16 characters at Target, at most Count of
'them, and returns how many it wrote, 0 when it could not; with Count 0 it returns how many it needs (StrConv
'with vbUnicode). Linux's code page is Windows-1252 (owner, 2026-12-16): one character for each byte
'(PlatformAnsiUnit).
Public Function PlatformFromAnsi(ByVal Source As LongPtr, ByVal Bytes As Long, ByVal Target As LongPtr, ByVal Count As Long) As Long
  Dim Index As Long

  If (Bytes <= 0) Then Exit Function
  If (Count = 0) Then
    PlatformFromAnsi = Bytes
    Exit Function
  End If
  If ((Target = 0) Or (Count < Bytes)) Then Exit Function
  For Index = 0 To (Bytes - 1)
    PlatformPutUnit Target, Index, PlatformAnsiUnit(PeekByte(Source + Index))
  Next Index
  PlatformFromAnsi = Bytes
End Function

'Text comparison: the compare argument of InStr, InStrRev, Replace, StrComp and Split when it is not 0 (0.0.296). Strings
'makes the search functions' lower case and ligatures from VB6's own tables, the same on every system; only StrComp asks
'the system for an order (PlatformTextCompare). A compare value above 1 is a Windows locale ID, accepted when Windows
'accepts it (LocaleNames, generated from Windows' answers), and sorts by the glibc locale of its culture.

'Returns the locale a text comparison uses for a compare value (Compare: 1, vbTextCompare, or above; Strings checks the
'rest). 1 is the user's locale (PlatformTextReady), given as the Windows locale ID of its language plus 2^32: it is no
'Windows locale, Strings' tables take its language's and PlatformTextCompare the locale itself. Any other value is
'given back when Windows accepts it as a locale (LocaleLinuxName), else 0 with Fault 5 as on Windows (VB6: Invalid
'procedure call or argument). Fault 7 without memory.
Public Function PlatformTextLocale(ByVal Compare As LongLong, ByRef Fault As Long) As LongLong
  On Error GoTo Failed
  If (Compare = 1) Then
    Fault = PlatformTextReady()
    If (Fault = 0) Then PlatformTextLocale = (TextLanguage + 4294967296)
    Exit Function
  End If
  If ((Compare > 1) And (Compare <= 2147483647)) Then
    'An ID StrComp has used is known without looking its name up again (PlatformTextKnown).
    If PlatformTextKnown(Compare) Then
      PlatformTextLocale = Compare
      Exit Function
    End If
    If (Len(LocaleLinuxName(CLng(Compare))) > 0) Then
      PlatformTextLocale = Compare
      Exit Function
    End If
  End If
  Fault = 5
  Exit Function
Failed:
  Fault = Err.Number
End Function

'Compares two texts (First and Other, FirstCount and OtherCount UTF-16 characters, neither 0) by a locale (Locale is
'PlatformTextLocale's) as StrComp with a text comparison does on Windows (CompareString ignoring case, the kinds of
'Japanese kana and the widths of characters): both made into wide characters as Windows weighs them (PlatformTextWide:
'lower case, kana and width folded, Windows' expansions of the locale spelled out, the kana iteration marks read as
'the character before them, the character 0 left out), then in the locale's order (wcscoll_l). When glibc calls them
'the same, a kana iteration mark weighs more than the character it repeats, the earlier one first, as Windows weighs it
'(measured 2026-12-22: StrComp(ChrW$(&H304B) & ChrW$(&H309D), ChrW$(&H304B) & ChrW$(&H304B), 1) is 1). -1 when First
'comes before Other, 0 when they count as the same, 1 when it comes after. The order itself is glibc's, which differs
'from Windows' for some texts. Fault 5 when the locale of a Windows locale ID is not installed (agent's decision,
'2026-12-22: Linux cannot sort by a locale it does not have; PlatformTextMissing names it), 7 without memory.
Public Function PlatformTextCompare(ByVal First As LongPtr, ByVal FirstCount As LongLong, ByVal Other As LongPtr, ByVal OtherCount As LongLong, ByVal Locale As LongLong, ByRef Fault As Long) As Long
  Dim Settings As LongPtr
  Dim Table As LongPtr
  Dim FirstWide As LongPtr
  Dim OtherWide As LongPtr
  Dim Order As Long
  Dim FirstMarks() As LongLong
  Dim OtherMarks() As LongLong
  Dim FirstMarkCount As Long
  Dim OtherMarkCount As Long
  Dim Index As Long
  Dim Japanese As Boolean
  Dim Locked As Boolean

  On Error GoTo Failed
  If (Locale >= 4294967296) Then
    'PlatformTextLocale made the user's locale for this call (PlatformTextReady, under ReadOnceLock), and it never
    'changes after that, so it is read without taking the lock again; its table is found under the lock.
    Settings = TextLocale
    LockEnter VarPtr(ReadOnceLock)
    Locked = True
    Table = PlatformTextTableHeld(TextSet)
    Locked = False
    LockLeave VarPtr(ReadOnceLock)
    Japanese = TextJapanese
  Else
    Settings = PlatformTextSettings(Locale, Table, Japanese, Fault)
    If (Fault <> 0) Then Exit Function
  End If
  If (Table = 0) Then
    Fault = 7
    Exit Function
  End If
  FirstWide = PlatformTextWide(First, FirstCount, Table, Japanese, FirstMarks, FirstMarkCount)
  OtherWide = PlatformTextWide(Other, OtherCount, Table, Japanese, OtherMarks, OtherMarkCount)
  If ((FirstWide = 0) Or (OtherWide = 0)) Then
    Fault = 7
  Else
    Order = LibcCollateWide(FirstWide, OtherWide, Settings)
    If (Order < 0) Then
      PlatformTextCompare = -1
    ElseIf (Order > 0) Then
      PlatformTextCompare = 1
    Else
      'Equal: the iteration marks decide (their places in the wide text, an earlier one weighing more, more of them
      'weighing more).
      For Index = 0 To (FirstMarkCount - 1)
        If (Index >= OtherMarkCount) Then
          PlatformTextCompare = 1
          Exit For
        End If
        If (FirstMarks(Index) < OtherMarks(Index)) Then
          PlatformTextCompare = 1
          Exit For
        End If
        If (FirstMarks(Index) > OtherMarks(Index)) Then
          PlatformTextCompare = -1
          Exit For
        End If
      Next Index
      If ((PlatformTextCompare = 0) And (OtherMarkCount > FirstMarkCount)) Then PlatformTextCompare = -1
    End If
  End If
  PlatformFree FirstWide
  PlatformFree OtherWide
  Exit Function
Failed:
  Fault = Err.Number
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  PlatformTextCompare = 0
  PlatformFree FirstWide
  PlatformFree OtherWide
End Function

'Returns the description of StrComp's error 5 when PlatformTextCompare gave it for a Windows locale ID (Locale) whose
'glibc locale is not installed: VB6's text and the locale's name, so the programmer knows what to install (the lead's
'decision for 0.0.296, 2026-12-22: `Invalid procedure call or argument: the Linux locale "de_DE.UTF-8" is not
'installed`); "" when that is not the reason.
Public Function PlatformTextMissing(ByVal Locale As LongLong) As String
  Dim Name As String

  On Error GoTo Failed
  If ((Locale < 2) Or (Locale > 2147483647)) Then Exit Function
  Name = LocaleLinuxName(CLng(Locale))
  If ((Len(Name) = 0) Or (Name = "*")) Then Exit Function
  PlatformTextMissing = "Invalid procedure call or argument: the Linux locale """ & Name & """ is not installed"
  Exit Function
Failed:
  PlatformTextMissing = ""
End Function

'Returns glibc's locale for a Windows locale ID (Locale, one PlatformTextLocale accepted), looked up first by the ID among
'the ones StrComp has used (PlatformTextCacheFind, under ReadOnceLock), so that a StrComp by an ID used before costs one
'short search (until the third fix round of 0.0.296 each call looked the ID's name up three times in LocaleLinuxName,
'made it C text and searched the list). At an ID's first use: the user's locale for an ID that means the user's own
'(PlatformTextReady), else the locale of its culture (LocaleLinuxName), made and kept with its set of expansions and
'whether it is Japanese (one that is not installed is kept as missing). Sets Table, the table of the ID's set of
'expansions (PlatformTextTableHeld; 0 without memory), and Japanese. 0 with Fault 5 when it is not installed, 7 without
'memory (tried again at the next call).
Private Function PlatformTextSettings(ByVal Locale As LongLong, ByRef Table As LongPtr, ByRef Japanese As Boolean, ByRef Fault As Long) As LongPtr
  Dim Name As String
  Dim CName() As Byte
  Dim Made As LongPtr
  Dim IsJapanese As Boolean
  Dim ExpansionSet As Long
  Dim UserLocale As LongPtr
  Dim Locked As Boolean

  On Error GoTo Failed
  Table = 0
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If PlatformTextCacheFind(Locale, Made, Table, Japanese) Then
    Locked = False
    LockLeave VarPtr(ReadOnceLock)
    If (Made = 0) Then Fault = 5
    PlatformTextSettings = Made
    Exit Function
  End If
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  'Its first use.
  Name = LocaleLinuxName(CLng(Locale))
  If (Name = "*") Then
    'The user's locale, made under the lock by PlatformTextReady itself.
    Fault = PlatformTextReady()
    If (Fault <> 0) Then Exit Function
    UserLocale = TextLocale
    IsJapanese = TextJapanese
    ExpansionSet = TextSet
  ElseIf (Len(Name) = 0) Then
    Fault = 5
    Exit Function
  Else
    If Not PlatformCText(Name, CName, Fault) Then
      If (Fault = 0) Then Fault = 5
      Exit Function
    End If
    IsJapanese = (Left$(Name, 3) = "ja_")
    ExpansionSet = LocaleExpansionSet(CLng(Locale))
  End If
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  'Another thread may have made it meanwhile; else it is made here, under the lock, so it is made once.
  If Not PlatformTextCacheFind(Locale, Made, Table, Japanese) Then
    If (Name = "*") Then
      Made = UserLocale
    Else
      Made = LibcNewLocale(9, VarPtr(CName(0)), 0)
      If ((Made = 0) And (PlatformErrno() = ERRNO_ENOMEM)) Then Fault = 7
    End If
    If ((Fault = 0) And (TextCacheCount <= UBound(TextCacheIds))) Then
      TextCacheIds(TextCacheCount) = Locale
      TextCacheLocales(TextCacheCount) = Made
      TextCacheSets(TextCacheCount) = ExpansionSet
      TextCacheJapanese(TextCacheCount) = IsJapanese
      TextCacheTables(TextCacheCount) = 0
      TextCacheCount = (TextCacheCount + 1)
      Call PlatformTextCacheFind(Locale, Made, Table, Japanese)
    End If
  End If
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  If ((Made = 0) And (Fault = 0)) Then Fault = 5
  If (Fault <> 0) Then Made = 0
  PlatformTextSettings = Made
  Exit Function
Failed:
  Fault = Err.Number
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  PlatformTextSettings = 0
End Function

'Looks a Windows locale ID (Locale) up among the ones StrComp has used (TextCacheIds; the caller holds ReadOnceLock).
'True when it is there, with its locale in Made (0 for one not installed), Japanese, and in Table its table of expansions
'(PlatformTextTableHeld, kept with it once made; 0 without memory, made again at the next call).
Private Function PlatformTextCacheFind(ByVal Locale As LongLong, ByRef Made As LongPtr, ByRef Table As LongPtr, ByRef Japanese As Boolean) As Boolean
  Dim Index As Long

  On Error GoTo Failed
  For Index = 0 To (TextCacheCount - 1)
    If (TextCacheIds(Index) = Locale) Then
      Made = TextCacheLocales(Index)
      Japanese = TextCacheJapanese(Index)
      If ((Made <> 0) And (TextCacheTables(Index) = 0)) Then TextCacheTables(Index) = PlatformTextTableHeld(TextCacheSets(Index))
      Table = TextCacheTables(Index)
      PlatformTextCacheFind = True
      Exit Function
    End If
  Next Index
  Exit Function
Failed:
  PlatformTextCacheFind = False
End Function

'Tells whether StrComp has used the Windows locale ID Locale before (TextCacheIds, under ReadOnceLock): then Windows
'accepts it, and PlatformTextLocale need not look its name up.
Private Function PlatformTextKnown(ByVal Locale As LongLong) As Boolean
  Dim Index As Long
  Dim Locked As Boolean

  On Error GoTo Failed
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  For Index = 0 To (TextCacheCount - 1)
    If (TextCacheIds(Index) = Locale) Then
      PlatformTextKnown = True
      Exit For
    End If
  Next Index
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  Exit Function
Failed:
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  PlatformTextKnown = False
End Function

'Returns a new block (PlatformAllocate) with the Count UTF-16 characters at Text as libc's wide characters (UTF-32) for
'PlatformTextCompare, then a 0, each unit as its entry of Table (PlatformTextTableMake: in lower case, folded, a
'Windows expansion spelled out; an ASCII unit is lowered here at once), a surrogate pair as its character, unchanged
'(Windows does not lower or fold them: StrComp of U+10400 and U+10428 is -1), the character 0 left out. A kana
'iteration mark (U+309D, U+309E, U+30FD, U+30FE) after another character is that character again, as Windows weighs it
'(measured 2026-12-22): without its voicing mark, the voiced ones (U+309E, U+30FE) with U+3099 after it ("a" &
'ChrW$(&H309D) is "aa"), but not after the CJK ideographs Windows weighs (U+3400 to U+4DB5, U+4E00 to U+9FCB,
'U+F900 to U+FA2D, U+FA30 to U+FA6D, U+FA70 to U+FAD9) or a character beyond U+FFFF, where Windows weighs the mark
'itself; in Japanese (Japanese True) it does repeat U+4E00 to U+9FCB and U+F900 to U+FA2D but 18 of them (measured
'2026-12-22 for every unit; after U+4E00 to U+9FCB Windows repeats only the kanji of Japanese's own character set,
'which UBE does not know, LANGUAGE.md). After a kana, the mark's place in the wide text goes into
'Marks (MarkCount of them), for PlatformTextCompare's tie. 0 without memory for it.
Private Function PlatformTextWide(ByVal Text As LongPtr, ByVal Count As LongLong, ByVal Table As LongPtr, ByVal Japanese As Boolean, Marks() As LongLong, ByRef MarkCount As Long) As LongPtr
  Dim Wide As LongPtr
  Dim Room As LongLong
  Dim Index As LongLong
  Dim Written As LongLong
  Dim Code As Long
  Dim Low As Long
  Dim Unit As Long
  Dim Part As Long
  Dim Entry As LongPtr
  Dim Previous As LongLong
  Dim PreviousCount As Long
  Dim PreviousKana As Boolean
  Dim PreviousRepeats As Boolean
  Dim Repeat As Long

  On Error GoTo Failed
  MarkCount = 0
  'Most characters give one wide character; when one gives more and the block is full, the work starts again with room
  'for the most any can give (an expansion of 4, or a repeated one and a mark: 5).
  Room = ((Count * 2) + 1)
  Do
    Wide = PlatformAllocate(Room * 4)
    If (Wide = 0) Then Exit Function
    Index = 0
    Written = 0
    PreviousCount = 0
    MarkCount = 0
    Do While (Index < Count)
      If ((Written + 5) >= Room) Then Exit Do
      Code = (PeekInteger(Text + (Index * 2)) And &HFFFF&)
      Index = (Index + 1)
      If (Code < 128) Then
        If (Code <> 0) Then
          If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
          PokeLong (Wide + (Written * 4)), Code
          Previous = Written
          PreviousCount = 1
          PreviousKana = False
          PreviousRepeats = True
          Written = (Written + 1)
        End If
      ElseIf ((Code >= &HD800&) And (Code <= &HDFFF&)) Then
        If ((Code <= &HDBFF&) And (Index < Count)) Then
          Low = (PeekInteger(Text + (Index * 2)) And &HFFFF&)
          If ((Low >= &HDC00&) And (Low <= &HDFFF&)) Then
            Code = (&H10000 + ((Code - &HD800&) * 1024&) + (Low - &HDC00&))
            Index = (Index + 1)
          End If
        End If
        PokeLong (Wide + (Written * 4)), Code
        Previous = Written
        PreviousCount = 1
        PreviousKana = False
        PreviousRepeats = (Code <= &HFFFF&)
        Written = (Written + 1)
      ElseIf (((Code = &H309D&) Or (Code = &H309E&) Or (Code = &H30FD&) Or (Code = &H30FE&)) And (PreviousCount > 0) And PreviousRepeats) Then
        'Without the voicing mark it ended in (so a chain of marks never grows).
        Repeat = PreviousCount
        If (Repeat > 1) Then
          Unit = PeekLong(Wide + ((Previous + (Repeat - 1)) * 4))
          If ((Unit = &H3099&) Or (Unit = &H309A&)) Then Repeat = (Repeat - 1)
        End If
        If PreviousKana Then
          If (MarkCount = 0) Then
            ReDim Marks(0 To 7) As LongLong
          ElseIf (MarkCount > UBound(Marks)) Then
            ReDim Preserve Marks(0 To ((MarkCount * 2) + 7)) As LongLong
          End If
          Marks(MarkCount) = Written
          MarkCount = (MarkCount + 1)
        End If
        For Part = 0 To (Repeat - 1)
          PokeLong (Wide + ((Written + Part) * 4)), PeekLong(Wide + ((Previous + Part) * 4))
        Next Part
        Previous = Written
        Written = (Written + Repeat)
        If ((Code = &H309E&) Or (Code = &H30FE&)) Then
          PokeLong (Wide + (Written * 4)), &H3099&
          Written = (Written + 1)
        End If
        PreviousCount = CLng(Written - Previous)
      Else
        'Up to four units, ending at the first 0.
        Entry = (Table + (Code * 8))
        Previous = Written
        For Part = 0 To 3
          Unit = (PeekInteger(Entry + (Part * 2)) And &HFFFF&)
          If (Unit = 0) Then Exit For
          PokeLong (Wide + (Written * 4)), Unit
          Written = (Written + 1)
        Next Part
        PreviousCount = CLng(Written - Previous)
        PreviousKana = PlatformIsKana(Code)
        Select Case Code
          Case &H3400& To &H4DB5&, &HFA30& To &HFA6D&, &HFA70& To &HFAD9&
            PreviousRepeats = False
          Case &HF927&, &HF930&, &HF93E&, &HF93F&, &HF94B&, &HF94D&, &HF964&, &HF96F&, &HF98B&, &HF98C&, &HF995&, &HF99B&, _
            &HF9A1&, &HF9A5&, &HF9C8&, &HF9EF&, &HF9FA&, &HFA0D&
            PreviousRepeats = False
          Case &H4E00& To &H9FCB&, &HF900& To &HFA2D&
            PreviousRepeats = Japanese
          Case Else
            PreviousRepeats = True
        End Select
      End If
    Loop
    If (Index >= Count) Then Exit Do
    PlatformFree Wide
    Wide = 0
    Room = ((Count * 5) + 1)
  Loop
  PokeLong (Wide + (Written * 4)), 0
  PlatformTextWide = Wide
  Exit Function
Failed:
  PlatformFree Wide
  PlatformTextWide = 0
End Function

'Tells whether a UTF-16 unit is a kana as Windows' kana iteration marks see it: hiragana, katakana (with the prolonged
'sound mark and the iteration marks), the small katakana of Ainu, the voicing marks and the half-width katakana.
Private Function PlatformIsKana(ByVal Code As Long) As Boolean
  PlatformIsKana = (((Code >= &H3041&) And (Code <= &H30FF&)) Or ((Code >= &H31F0&) And (Code <= &H31FF&)) Or ((Code >= &HFF66&) And (Code <= &HFF9F&)))
End Function

'Returns the table of PlatformTextWide for a set of expansions (LocaleExpansionSet), made at its first use and kept
'(TextTableSets); the caller holds ReadOnceLock. 0 without memory (tried again at the next call), and for any other
'run-time error (so that its caller always leaves the lock).
Private Function PlatformTextTableHeld(ByVal ExpansionSet As Long) As LongPtr
  Dim Index As Long
  Dim Table As LongPtr

  On Error GoTo Failed
  For Index = 0 To (TextTableCount - 1)
    If (TextTableSets(Index) = ExpansionSet) Then
      PlatformTextTableHeld = TextTables(Index)
      Exit Function
    End If
  Next Index
  Table = PlatformTextTableMake(ExpansionSet)
  If ((Table <> 0) And (TextTableCount <= UBound(TextTables))) Then
    TextTableSets(TextTableCount) = ExpansionSet
    TextTables(TextTableCount) = Table
    TextTableCount = (TextTableCount + 1)
  End If
  PlatformTextTableHeld = Table
  Exit Function
Failed:
  PlatformTextTableHeld = 0
End Function

'Returns a new table (PlatformAllocate, 8 bytes for each UTF-16 unit, 512 KB) of what each unit is in a text comparison
'by a set of Windows' expansions: up to four UTF-16 units, 0 after the last when there are fewer: the expansion's
'letters (LocaleExpansion), else the unit in lower case as Windows makes it (Strings' StringLowerUnit) and folded
'(LocaleFoldUnit, which can give two). The unit 0 gives none, a surrogate itself. Made once per set, so a comparison
'looks each unit up in one step (until the review of 0.0.296 each unit went through StringLowerUnit and LocaleFoldUnit,
'about 50 ns: StrComp of two texts of a million characters, 20 times, took 2.5 s on Linux). 0 without memory.
Private Function PlatformTextTableMake(ByVal ExpansionSet As Long) As LongPtr
  Dim Table As LongPtr
  Dim Code As Long
  Dim Place As LongPtr
  Dim Spelled As String
  Dim Folded As Long
  Dim Part As Long
  Dim Unit As Long

  On Error GoTo Failed
  Table = PlatformAllocate(65536 * 8)
  If (Table = 0) Then Exit Function
  For Code = 0 To 65535
    Place = (Table + (Code * 8))
    PokeLongLong Place, 0
    If (Code = 0) Then
      'none
    ElseIf ((Code >= &HD800&) And (Code <= &HDFFF&)) Then
      PokeInteger Place, (Code - 65536)
    Else
      Spelled = ""
      If (Code >= 128) Then Spelled = LocaleExpansion(Code, ExpansionSet)
      If (Len(Spelled) > 0) Then
        For Part = 0 To (Len(Spelled) - 1)
          Unit = (AscW(Mid$(Spelled, (Part + 1), 1)) And &HFFFF&)
          If (Unit > 32767) Then Unit = (Unit - 65536)
          PokeInteger (Place + (Part * 2)), Unit
        Next Part
      Else
        Folded = LocaleFoldUnit(StringLowerUnit(Code))
        Unit = (Folded And &HFFFF&)
        If (Unit > 32767) Then Unit = (Unit - 65536)
        PokeInteger Place, Unit
        If (Folded > &HFFFF&) Then
          Unit = (Folded \ 65536)
          If (Unit > 32767) Then Unit = (Unit - 65536)
          PokeInteger (Place + 2), Unit
        End If
      End If
    End If
  Next Code
  PlatformTextTableMake = Table
  Exit Function
Failed:
  PlatformFree Table
  PlatformTextTableMake = 0
End Function

'Makes the user's locale for comparing text at the first call (TextLocale, TextLanguage, TextSet; under ReadOnceLock): when the
'user's is not installed, "C.UTF-8" (it knows every character), then "C". Returns 0, 7 without memory for it, 5 when not
'even "C" can be made; any other run-time error's number, after leaving the lock (a handler, so that no error can ever
'leave the lock taken).
Private Function PlatformTextReady() As Long
  Dim Blank(0 To 1) As Byte
  Dim Posix(0 To 7) As Byte
  Dim Locked As Boolean

  On Error GoTo Failed
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If Not TextLocaleTried Then
    'Made once: a call that failed after it (no memory for the name of its set, PlatformTextSetOfUser) keeps it, and
    'the next call goes on from there.
    If (TextLocale = 0) Then
      TextLocale = LibcNewLocale(9, VarPtr(Blank(0)), 0)
      If (TextLocale = 0) Then
        'Only a locale that is not there falls back: one that could not be made for lack of memory is tried again at
        'the next call.
        If (PlatformErrno() = ERRNO_ENOMEM) Then
          PlatformTextReady = 7
        Else
          'C.UTF-8
          Posix(0) = 67
          Posix(1) = 46
          Posix(2) = 85
          Posix(3) = 84
          Posix(4) = 70
          Posix(5) = 45
          Posix(6) = 56
          TextLocale = LibcNewLocale(9, VarPtr(Posix(0)), 0)
          If (TextLocale = 0) Then
            If (PlatformErrno() = ERRNO_ENOMEM) Then
              PlatformTextReady = 7
            Else
              Posix(1) = 0
              TextLocale = LibcNewLocale(9, VarPtr(Posix(0)), 0)
              If (TextLocale = 0) Then
                If (PlatformErrno() = ERRNO_ENOMEM) Then PlatformTextReady = 7
              End If
            End If
          End If
        End If
      End If
    End If
    'Not even "C" (without running out of memory): no locale to read the language of (nl_langinfo_l must not get 0;
    'until the fourth fix round of 0.0.296 it could); error 5 below, and the next call tries again.
    If ((PlatformTextReady = 0) And (TextLocale = 0)) Then PlatformTextReady = 5
    If (PlatformTextReady = 0) Then
      TextLanguage = PlatformTextLanguage()
      TextSet = PlatformTextSetOfUser()
      TextLocaleTried = True
    End If
  End If
  If ((PlatformTextReady = 0) And (TextLocale = 0)) Then PlatformTextReady = 5
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  Exit Function
Failed:
  PlatformTextReady = Err.Number
  If Locked Then LockLeave VarPtr(ReadOnceLock)
End Function

'Returns the set of Windows' expansions (LocaleNameExpansionSet) of TextLocale's LC_COLLATE, by its name without the
'character set ("da_DK.UTF-8" is "da_DK", "sr_RS.UTF-8@latin" "sr_RS@latin"); 0, the default, for C and any name the
'list does not know. Sets TextJapanese too. Without memory for the name: error 7, which PlatformTextReady gives its
'caller, trying again at the next call (until 0.0.300 a handler gave the default set 0 and the setup counted as done,
'so every later text compare used the wrong expansions).
Private Function PlatformTextSetOfUser() As Long
  Dim Address As LongPtr
  Dim Index As Long
  Dim Code As Long
  Dim Name As String
  Dim InCharset As Boolean

  Address = LibcLangInfo(&H3FFFF, TextLocale)
  If (Address = 0) Then Exit Function
  For Index = 0 To 63
    Code = PeekByte(Address + Index)
    If (Code = 0) Then Exit For
    If (Code = 46) Then
      InCharset = True
    ElseIf (Code = 64) Then
      InCharset = False
      Name = Name & "@"
    ElseIf Not InCharset Then
      Name = Name & Chr$(Code)
    End If
  Next Index
  PlatformTextSetOfUser = LocaleNameExpansionSet(Name)
  TextJapanese = (Left$(Name, 3) = "ja_")
End Function

'Returns the Windows locale ID of the language of TextLocale's LC_COLLATE (its name, nl_langinfo_l of
'_NL_LOCALE_NAME(LC_COLLATE), as "da_DK.UTF-8"), for the languages Strings' tables of ligatures know (VB6's, measured
'2026-12-22), else &H7F (the invariant locale's: none). German of Austria, Luxembourg and Liechtenstein have their own.
'A name of another form (a locale the user made, such as "mylanguage_x_y.UTF-8": more than three letters in a part, or
'a second "_") is a language the tables do not know: &H7F. Never fails (it runs under ReadOnceLock; until the third fix
'round of 0.0.296 a fifth letter overflowed the packed Long, a statement that was then skipped).
Private Function PlatformTextLanguage() As Long
  Dim Address As LongPtr
  Dim Index As Long
  Dim Code As Long
  Dim Language As Long
  Dim Territory As Long
  Dim Letters As Long
  Dim InTerritory As Boolean

  On Error GoTo Failed
  PlatformTextLanguage = &H7F&
  Address = LibcLangInfo(&H3FFFF, TextLocale)
  If (Address = 0) Then Exit Function
  'The language's letters up to "_", then the territory's up to "." or "@", each packed into a number (two or three
  'letters, the first highest; at most three, so the number stays below 2^24).
  For Index = 0 To 15
    Code = PeekByte(Address + Index)
    If ((Code = 0) Or (Code = 46) Or (Code = 64)) Then Exit For
    If (Code = 95) Then
      If InTerritory Then Exit Function
      InTerritory = True
      Letters = 0
    Else
      Letters = (Letters + 1)
      If (Letters > 3) Then Exit Function
      If InTerritory Then
        Territory = ((Territory * 256) + Code)
      Else
        Language = ((Language * 256) + Code)
      End If
    End If
  Next Index
  If (Index > 15) Then Exit Function
  Select Case Language
    Case &H6465&
      'de
      Select Case Territory
        Case &H4154&
          PlatformTextLanguage = &HC07&
        Case &H4C55&
          PlatformTextLanguage = &H1007&
        Case &H4C49&
          PlatformTextLanguage = &H1407&
        Case Else
          PlatformTextLanguage = &H407&
      End Select
    Case &H6461&
      PlatformTextLanguage = &H406&
    Case &H656E&
      PlatformTextLanguage = &H409&
    Case &H6573&
      PlatformTextLanguage = &H40A&
    Case &H6669&
      PlatformTextLanguage = &H40B&
    Case &H6672&
      PlatformTextLanguage = &H40C&
    Case &H6974&
      PlatformTextLanguage = &H410&
    Case &H6E6C&
      PlatformTextLanguage = &H413&
    Case &H7074&
      PlatformTextLanguage = &H416&
    Case &H7376&
      PlatformTextLanguage = &H41D&
    Case &H6373&
      PlatformTextLanguage = &H405&
    Case &H6875&
      PlatformTextLanguage = &H40E&
    Case &H706C&
      PlatformTextLanguage = &H415&
    Case &H736B&
      PlatformTextLanguage = &H41B&
    Case &H6973&
      PlatformTextLanguage = &H40F&
    Case &H6E62&, &H6E6F&
      'nb, no
      PlatformTextLanguage = &H414&
    Case &H7472&
      PlatformTextLanguage = &H41F&
  End Select
  Exit Function
Failed:
  PlatformTextLanguage = &H7F&
End Function

'Opens the file at Path for Files (FileOpen, open); Kind 1 reads it (it must be there), 2 makes it anew or
'empties it for writing, 3 writes after its end (made when missing). Share (Windows' sharing and Lock) is not
'used: Linux enforces no such locks, so they never fail (owner, 2026-12-16). Returns the file's handle (its
'descriptor + 1, so that descriptor 0 is not taken for "none"), or 0 with Problem the VB6 error: 53 not found,
'76 path not found, 75 access denied, a folder or a read-only disk, 70 a program that runs is the file, 52 a bad
'name (too long, or holding ChrW$(0)), 61 disk full, 7 out of memory, 75 anything else.
Public Function PlatformFileOpen(ByRef Path As String, ByVal Kind As Long, ByVal Share As Long, ByRef Problem As Long) As LongPtr
  Dim CPath() As Byte
  Dim Fault As Long
  Dim Flags As Long
  Dim Fd As Long
  Dim Folder As Long
  Dim Failure As Long

  Problem = 0
  On Error GoTo Failed
  If Not PlatformCText(Path, CPath, Fault) Then
    If (Fault <> 0) Then Problem = Fault Else Problem = 52
    Exit Function
  End If
  Select Case Kind
    Case 1
      Flags = OPEN_NO_INHERIT
    Case 2
      Flags = (OPEN_NO_INHERIT Or OPEN_WRITE Or OPEN_CREATE Or OPEN_TRUNCATE)
    Case Else
      Flags = (OPEN_NO_INHERIT Or OPEN_WRITE Or OPEN_CREATE)
  End Select
  Fd = LibcOpen(VarPtr(CPath(0)), Flags, OPEN_MODE)
  If (Fd < 0) Then
    Failure = PlatformErrno()
    Select Case Failure
      Case ERRNO_ENOENT
        If PlatformFolderExists(Path) Then Problem = 53 Else Problem = 76
      Case ERRNO_ENOTDIR
        Problem = 76
      Case ERRNO_ETXTBSY
        Problem = 70
      Case ERRNO_ENAMETOOLONG
        Problem = 52
      Case ERRNO_ENOSPC, ERRNO_EDQUOT
        Problem = 61
      Case ERRNO_ENOMEM
        'As on Windows (ERROR_NOT_ENOUGH_MEMORY, measured 2026-12-17): no memory, not a refused path.
        Problem = 7
      Case Else
        'EACCES, EISDIR, EROFS, EPERM and the rest.
        Problem = 75
    End Select
    Exit Function
  End If
  If (Kind = 1) Then
    'Linux opens a folder for reading; Windows refuses it (access denied, 75).
    Folder = LibcOpen(VarPtr(CPath(0)), (OPEN_NO_INHERIT Or OPEN_DIRECTORY), 0)
    If (Folder >= 0) Then
      Call LibcClose(Folder)
      Call LibcClose(Fd)
      Problem = 75
      Exit Function
    End If
  ElseIf (Kind = 3) Then
    Call LibcSeek(Fd, 0, 2)
  End If
  PlatformFileOpen = (Fd + 1)
  Exit Function
Failed:
  'Only PlatformFolderExists can fail (error 7), before any file is open.
  Problem = Err.Number
End Function

'Tells whether the folder Path is in exists (access with F_OK): the text before its last "/", "/" for a path
'right under it, the current folder for a path without "/". Without memory: error 7.
Private Function PlatformFolderExists(ByRef Path As String) As Boolean
  Dim Position As Long
  Dim Last As Long
  Dim Folder As String
  Dim CFolder() As Byte
  Dim Fault As Long

  On Error GoTo Failed
  For Position = 1 To Len(Path)
    If (PeekInteger(StrPtr(Path) + ((Position - 1) * 2)) = 47) Then Last = Position
  Next Position
  If (Last = 0) Then
    PlatformFolderExists = True
    Exit Function
  End If
  If (Last = 1) Then Folder = "/" Else Folder = Left$(Path, (Last - 1))
  If Not PlatformCText(Folder, CFolder, Fault) Then
    If (Fault <> 0) Then Err.Raise Fault
    Exit Function
  End If
  PlatformFolderExists = (LibcAccess(VarPtr(CFolder(0)), 0) = 0)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes Count bytes from Address to a file opened by PlatformFileOpen; returns 0, or the VB6 error: 61 when
'the disk is full (ENOSPC, EDQUOT), 57 for any other failure (Device I/O error).
Public Function PlatformFileWrite(ByVal Handle As LongPtr, ByVal Address As LongPtr, ByVal Count As LongLong) As Long
  Dim Piece As LongLong
  Dim Written As LongPtr
  Dim Failure As Long

  PlatformQuietPipe
  Do While (Count > 0)
    If (Count > 1048576) Then Piece = 1048576 Else Piece = Count
    Written = LibcWrite((Handle - 1), Address, Piece)
    If (Written < 0) Then
      Failure = PlatformErrno()
      If (Failure <> ERRNO_EINTR) Then
        If ((Failure = ERRNO_ENOSPC) Or (Failure = ERRNO_EDQUOT)) Then
          PlatformFileWrite = 61
        Else
          PlatformFileWrite = 57
        End If
        Exit Function
      End If
    ElseIf (Written = 0) Then
      PlatformFileWrite = 57
      Exit Function
    Else
      Address = (Address + Written)
      Count = (Count - Written)
    End If
  Loop
End Function

'Reads at most Count bytes from a file opened by PlatformFileOpen to Address; returns how many it read, 0 at
'the end of the file, -1 when reading failed.
Public Function PlatformFileRead(ByVal Handle As LongPtr, ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Got As LongPtr

  If (Count <= 0) Then Exit Function
  Do
    Got = LibcRead((Handle - 1), Address, Count)
    If (Got >= 0) Then Exit Do
    If (PlatformErrno() <> ERRNO_EINTR) Then
      PlatformFileRead = -1
      Exit Function
    End If
  Loop
  PlatformFileRead = Got
End Function

'Returns the size in bytes of a file opened by PlatformFileOpen (0 when it cannot be found out): lseek to its
'end (SEEK_END 2) and back to where it was (SEEK_CUR 1, SEEK_SET 0).
Public Function PlatformFileSize(ByVal Handle As LongPtr) As LongLong
  Dim Here As LongLong
  Dim Size As LongLong

  Here = LibcSeek((Handle - 1), 0, 1)
  If (Here < 0) Then Exit Function
  Size = LibcSeek((Handle - 1), 0, 2)
  Call LibcSeek((Handle - 1), Here, 0)
  If (Size < 0) Then Size = 0
  PlatformFileSize = Size
End Function

'Moves the place a file opened by PlatformFileOpen is read or written at to Offset bytes from its start.
Public Sub PlatformFileSeek(ByVal Handle As LongPtr, ByVal Offset As LongLong)
  Call LibcSeek((Handle - 1), Offset, 0)
End Sub

'Returns the full path of Path as PlatformFileOpen would open it, "" when it cannot be found out; Files
'compares the files of two Opens by it. A path not starting with "/" is from the current folder (getcwd). "."
'parts and repeated "/" are left out and ".." takes the part before it away, by the text alone: symbolic links
'are not followed. Without memory: error 7.
Public Function PlatformFullPath(ByRef Path As String) As String
  Dim Whole As String
  Dim Parts() As String
  Dim Count As Long
  Dim Position As Long
  Dim Finish As Long
  Dim Part As String
  Dim Result As String
  Dim Index As Long

  On Error GoTo Failed
  If (Len(Path) = 0) Then Exit Function
  If PlatformHoldsZero(Path) Then Exit Function
  If (PeekInteger(StrPtr(Path)) = 47) Then
    Whole = Path
  Else
    Whole = PlatformCurrentFolder()
    If (Len(Whole) = 0) Then Exit Function
    Whole = Whole & "/" & Path
  End If
  ReDim Parts(0 To 15) As String
  Position = 1
  Do While (Position <= Len(Whole))
    Finish = InStr(Position, Whole, "/")
    If (Finish = 0) Then Finish = (Len(Whole) + 1)
    Part = Mid$(Whole, Position, (Finish - Position))
    Position = (Finish + 1)
    If (Part = "..") Then
      If (Count > 0) Then Count = (Count - 1)
    ElseIf ((Len(Part) > 0) And (Part <> ".")) Then
      If (Count > UBound(Parts)) Then ReDim Preserve Parts(0 To ((UBound(Parts) * 2) + 1)) As String
      Parts(Count) = Part
      Count = (Count + 1)
    End If
  Loop
  If (Count = 0) Then
    Result = "/"
  Else
    For Index = 0 To (Count - 1)
      Result = Result & "/" & Parts(Index)
    Next Index
  End If
  PlatformFullPath = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the current folder (getcwd, with a larger buffer while it does not fit: ERANGE), "" when it cannot be
'found out. Without memory: error 7.
Private Function PlatformCurrentFolder() As String
  Dim Buffer() As Byte
  Dim Size As Long

  On Error GoTo Failed
  Size = 4096
  Do While (Size <= 1048576)
    ReDim Buffer(0 To (Size - 1)) As Byte
    If (LibcGetCwd(VarPtr(Buffer(0)), Size) <> 0) Then
      PlatformCurrentFolder = PlatformTextOfC(VarPtr(Buffer(0)))
      Exit Function
    End If
    If (PlatformErrno() <> ERRNO_ERANGE) Then Exit Function
    Size = (Size * 2)
  Loop
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Closes a file opened by PlatformFileOpen.
Public Sub PlatformFileClose(ByVal Handle As LongPtr)
  Call LibcClose((Handle - 1))
End Sub

'Returns the program's environment as it is now (libc's environ, which setenv, unsetenv and putenv change, as
'Windows' version sees what SetEnvironmentVariableW changed): each variable as "NAME=value" followed by ChrW$(0), in
'Linux's order, as Windows' version gives it; "" when there is none. Names keep their case: on Linux PATH and Path
'are two variables. Looked at at each call (/proc/self/environ only holds the environment the program started
'with); the text is made again only when libc's list holds other bytes than when it was made (EnvironBytes, compared
'with memcmp: setenv and unsetenv change the list, and a text given with putenv stays the program's own, so it can
'change at the same address), as Environ in a loop must stay fast. Without memory: error 7.
Public Function PlatformEnvironment() As String
  Dim CName() As Byte
  Dim Fault As Long
  Dim List As LongPtr
  Dim Entry As LongPtr
  Dim Index As LongLong
  Dim Total As LongLong
  Dim Length As LongLong
  Dim Same As Boolean
  Dim Locked As Boolean

  On Error GoTo Failed
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If (EnvironPlace = 0) Then
    If Not PlatformCText("environ", CName, Fault) Then
      If (Fault <> 0) Then Err.Raise Fault
      GoTo Done
    End If
    'RTLD_DEFAULT (0) finds environ in libc: the place of the address of a list of "NAME=value" texts ended by 0.
    EnvironPlace = LibcFindName(0, VarPtr(CName(0)))
    If (EnvironPlace = 0) Then GoTo Done
  End If
  List = PeekLongLong(EnvironPlace)
  If (List = 0) Then
    EnvironTotal = 0
    EnvironText = ""
    GoTo Done
  End If
  'The same bytes as when the text was made: every entry's text and its 0 as kept, and no more entries.
  Same = (EnvironTotal > 0)
  Do
    Entry = PeekLongLong(List + (Index * 8))
    If (Entry = 0) Then Exit Do
    Length = LibcTextLength(Entry)
    If Same Then
      If ((Total + Length) >= EnvironTotal) Then
        Same = False
      ElseIf (LibcMemCompare(Entry, VarPtr(EnvironBytes(Total)), (Length + 1)) <> 0) Then
        Same = False
      End If
    End If
    Total = (Total + Length + 1)
    Index = (Index + 1)
  Loop
  If (Same And (Total = EnvironTotal)) Then GoTo Done
  EnvironTotal = 0
  EnvironText = ""
  If (Total = 0) Then GoTo Done
  ReDim EnvironBytes(0 To (Total - 1)) As Byte
  'Each text and its 0 (the new array's bytes are 0); a list another thread made longer meanwhile is cut at the room.
  Total = 0
  Index = 0
  Do
    Entry = PeekLongLong(List + (Index * 8))
    If (Entry = 0) Then Exit Do
    Length = LibcTextLength(Entry)
    If ((Total + Length) > UBound(EnvironBytes)) Then Exit Do
    Call LibcMemMove(VarPtr(EnvironBytes(Total)), Entry, Length)
    Total = (Total + Length + 1)
    Index = (Index + 1)
  Loop
  If (Total > 0) Then
    EnvironText = PlatformTextOfBytes(VarPtr(EnvironBytes(0)), Total)
    EnvironTotal = Total
  End If
Done:
  PlatformEnvironment = EnvironText
  If (Len(PlatformEnvironment) <> Len(EnvironText)) Then Err.Raise 7
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  Exit Function
Failed:
  Fault = Err.Number
  'A text not made whole is made again at the next call.
  EnvironTotal = 0
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  Err.Raise Fault
End Function

'Returns the program's command line in Windows' form, the program's own name first (/proc/self/cmdline: the
'arguments, each ending in a 0 byte): the arguments joined with spaces, one that holds a space or a tab in double
'quotes (owner, 2026-12-16). "" when it cannot be read. Read once (CommandLineText). Without memory: error 7.
Public Function PlatformCommandLine() As String
  Dim Bytes() As Byte
  Dim Size As LongLong
  Dim Start As LongLong
  Dim Index As LongLong
  Dim Argument As String
  Dim Result As String
  Dim Ends As Boolean
  Dim Locked As Boolean

  On Error GoTo Failed
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If CommandLineRead Then
    PlatformCommandLine = CommandLineText
    If (Len(PlatformCommandLine) <> Len(CommandLineText)) Then Err.Raise 7
    Locked = False
    LockLeave VarPtr(ReadOnceLock)
    Exit Function
  End If
  'Made without the lock; a thread that made it meanwhile has kept its own, which is the same.
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  Size = PlatformReadWholeFile("/proc/self/cmdline", Bytes)
  If (Size <= 0) Then Exit Function
  For Index = 0 To Size
    'An argument ends at its 0 byte, or at the end when the last has none.
    If (Index = Size) Then
      Ends = (Start < Size)
    Else
      Ends = (Bytes(Index) = 0)
    End If
    If Ends Then
      Argument = PlatformTextOfBytes(VarPtr(Bytes(Start)), (Index - Start))
      If ((InStr(1, Argument, " ") > 0) Or (InStr(1, Argument, ChrW$(9)) > 0)) Then Argument = """" & Argument & """"
      If (Start > 0) Then Result = Result & " "
      Result = Result & Argument
      Start = (Index + 1)
    End If
  Next Index
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If Not CommandLineRead Then
    CommandLineText = Result
    If (Len(CommandLineText) <> Len(Result)) Then Err.Raise 7
    CommandLineRead = True
  End If
  PlatformCommandLine = CommandLineText
  If (Len(PlatformCommandLine) <> Len(CommandLineText)) Then Err.Raise 7
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  Exit Function
Failed:
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  Err.Raise Err.Number
End Function

'Reads the whole file at Path into Bytes (from Bytes(0)) and returns how many bytes it holds, 0 when it cannot
'be read. Made for files of /proc, whose size is not known before they are read. Without memory: error 7.
Private Function PlatformReadWholeFile(ByVal Path As String, Bytes() As Byte) As LongLong
  Dim CPath() As Byte
  Dim Fault As Long
  Dim Fd As Long
  Dim Size As LongLong
  Dim Got As LongPtr

  Fd = -1
  On Error GoTo Failed
  If Not PlatformCText(Path, CPath, Fault) Then
    If (Fault <> 0) Then Err.Raise Fault
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), OPEN_NO_INHERIT, 0)
  If (Fd < 0) Then Exit Function
  ReDim Bytes(0 To 65535) As Byte
  Do
    If (Size > UBound(Bytes)) Then ReDim Preserve Bytes(0 To ((UBound(Bytes) * 2) + 1)) As Byte
    Got = LibcRead(Fd, VarPtr(Bytes(Size)), ((UBound(Bytes) + 1) - Size))
    If (Got < 0) Then
      If (PlatformErrno() <> ERRNO_EINTR) Then Exit Do
    ElseIf (Got = 0) Then
      Exit Do
    Else
      Size = (Size + Got)
    End If
  Loop
  Call LibcClose(Fd)
  PlatformReadWholeFile = Size
  Exit Function
Failed:
  Fault = Err.Number
  If (Fd >= 0) Then Call LibcClose(Fd)
  Err.Raise Fault
End Function

'Returns one of the user's regional settings that Format follows (Formatting), as text in Windows' form; Which is
'UBE's own number, the same on every system: 1 the decimal separator, 2 the thousands separator, 3 the grouping
'of digits ("3;0": groups of three), 4 the currency symbol, 5 and 6 the currency's decimal and thousands
'separators, 7 its grouping, 8 its count of decimals, 9 and 10 the order of a positive and a negative amount
'(Windows' ICURRENCY 0 to 3 and INEGCURR 0 to 15), 11 the date separator, 12 the time separator, 13 the short date,
'14 the long date and 15 the long time (Windows' patterns: d M y H h m s t and 'text'), 16 and 17 the morning and
'evening designators (AM, PM). The words of Format's "Yes/No", "True/False" and "On/Off" are no setting: they are
'English on every system (Formatting). From glibc's locale (nl_langinfo_l); the C locale's when the
'user's cannot be made. Linux has no long date: 14 is "" (Format uses the short date then). "" also when a setting
'is not given. Without memory: error 7.
Public Function PlatformRegionalText(ByVal Which As Long) As String
  Dim Digits As Long

  On Error GoTo Failed
  Select Case Which
    Case 1
      PlatformRegionalText = PlatformLocaleText(ITEM_DECIMAL_POINT)
    Case 2
      PlatformRegionalText = PlatformLocaleText(ITEM_THOUSANDS_SEP)
    Case 3
      PlatformRegionalText = PlatformGrouping(ITEM_GROUPING)
    Case 4
      PlatformRegionalText = PlatformLocaleText(ITEM_CURRENCY_SYMBOL)
    Case 5
      PlatformRegionalText = PlatformLocaleText(ITEM_MON_DECIMAL_POINT)
    Case 6
      PlatformRegionalText = PlatformLocaleText(ITEM_MON_THOUSANDS_SEP)
    Case 7
      PlatformRegionalText = PlatformGrouping(ITEM_MON_GROUPING)
    Case 8
      Digits = PlatformLocaleByte(ITEM_FRAC_DIGITS)
      If ((Digits >= 0) And (Digits <= 99)) Then PlatformRegionalText = CStr(Digits)
    Case 9
      PlatformRegionalText = PlatformMoneyPositive()
    Case 10
      PlatformRegionalText = PlatformMoneyNegative()
    Case 11
      PlatformRegionalText = PlatformSeparatorOf(PlatformPatternOf(PlatformLocaleText(ITEM_D_FMT), 0), "/")
    Case 12
      PlatformRegionalText = PlatformSeparatorOf(PlatformPatternOf(PlatformLocaleText(ITEM_T_FMT), 0), ":")
    Case 13
      PlatformRegionalText = PlatformPatternOf(PlatformLocaleText(ITEM_D_FMT), 0)
    Case 15
      PlatformRegionalText = PlatformPatternOf(PlatformLocaleText(ITEM_T_FMT), 0)
    Case 16
      PlatformRegionalText = PlatformLocaleText(ITEM_AM_STR)
    Case 17
      PlatformRegionalText = PlatformLocaleText(ITEM_PM_STR)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a grouping of digits (Item: GROUPING or MON_GROUPING, bytes of group sizes from the right, the last
'repeated, ending in 0; 127 or more: no more groups) in Windows' form: the sizes separated by ";", with ";0"
'after them when the last repeats ("3;0"). "" for no grouping. Without memory: error 7.
Private Function PlatformGrouping(ByVal Item As Long) As String
  Dim Address As LongPtr
  Dim Index As Long
  Dim Size As Long
  Dim Result As String

  On Error GoTo Failed
  If (PlatformLocale() = 0) Then Exit Function
  Address = LibcLangInfo(Item, Locale)
  If (Address = 0) Then Exit Function
  Do While (Index < 32)
    Size = PeekByte(Address + Index)
    If (Size = 0) Then
      If (Index > 0) Then Result = Result & ";0"
      Exit Do
    End If
    If (Size >= 127) Then Exit Do
    If (Index > 0) Then Result = Result & ";"
    Result = Result & CStr(Size)
    Index = (Index + 1)
  Loop
  PlatformGrouping = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the order of a positive amount as Windows' ICURRENCY (0 "$1", 1 "1$", 2 "$ 1", 3 "1 $"), from glibc's
'p_cs_precedes, p_sep_by_space and p_sign_posn laid out as the C library lays out an amount (PlatformMoneyLayout,
'with no sign: Windows shows none), or "" when the locale does not say. da_DK: "kr. 1.234,57" (2), as strfmon
'gives it (measured 2026-12-16). Without memory: error 7.
Private Function PlatformMoneyPositive() As String
  Dim Layout As String
  Dim Order As Long

  On Error GoTo Failed
  Layout = PlatformMoneyLayout(PlatformLocaleByte(ITEM_P_CS_PRECEDES), PlatformLocaleByte(ITEM_P_SEP_BY_SPACE), PlatformLocaleByte(ITEM_P_SIGN_POSN), "")
  If (Len(Layout) = 0) Then Exit Function
  For Order = 0 To 3
    If (Layout = PlatformMoneyPattern(Order, False)) Then
      PlatformMoneyPositive = CStr(Order)
      Exit Function
    End If
  Next Order
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the order of a negative amount as Windows' INEGCURR (0 to 15, Formatting's FormatMoney), from glibc's
'n_cs_precedes, n_sep_by_space and n_sign_posn laid out as the C library lays out an amount (PlatformMoneyLayout,
'with the sign "-"), or "" when the locale does not say or Windows has no such order. da_DK: "kr. -1.234,57" (12).
'Without memory: error 7.
Private Function PlatformMoneyNegative() As String
  Dim Layout As String
  Dim Order As Long

  On Error GoTo Failed
  Layout = PlatformMoneyLayout(PlatformLocaleByte(ITEM_N_CS_PRECEDES), PlatformLocaleByte(ITEM_N_SEP_BY_SPACE), PlatformLocaleByte(ITEM_N_SIGN_POSN), "-")
  If (Len(Layout) = 0) Then Exit Function
  For Order = 0 To 15
    If (Layout = PlatformMoneyPattern(Order, True)) Then
      PlatformMoneyNegative = CStr(Order)
      Exit Function
    End If
  Next Order
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns how the C library lays out the amount 1 with the symbol "$" and the sign Sign (C11 7.11.2.1): Precedes
'1 puts the symbol first; Places (sign_posn) 0 puts both in parentheses, 1 the sign before both, 2 after both,
'3 right before the symbol, 4 right after it; Gap (sep_by_space) 0 is no space, 1 a space between the symbol (with
'the sign, when they are next to each other) and the amount, 2 a space between the symbol and the sign when they
'are next to each other, else between the sign and the amount. A sign that is "" leaves no doubled space and none
'at either end. "" for values outside these. Without memory: error 7.
Private Function PlatformMoneyLayout(ByVal Precedes As Long, ByVal Gap As Long, ByVal Places As Long, ByVal Sign As String) As String
  Dim Text As String
  Dim Space1 As String
  Dim Space2 As String

  On Error GoTo Failed
  If ((Precedes < 0) Or (Precedes > 1) Or (Gap < 0) Or (Gap > 2) Or (Places < 0) Or (Places > 4)) Then Exit Function
  If (Gap = 1) Then Space1 = " "
  If (Gap = 2) Then Space2 = " "
  If (Places = 0) Then
    If (Gap = 0) Then Space1 = "" Else Space1 = " "
    If (Precedes = 1) Then Text = "($" & Space1 & "1)" Else Text = "(1" & Space1 & "$)"
  ElseIf (Precedes = 1) Then
    Select Case Places
      Case 1, 3
        Text = Sign & Space2 & "$" & Space1 & "1"
      Case 2
        Text = "$" & Space1 & "1" & Space2 & Sign
      Case Else
        Text = "$" & Space2 & Sign & Space1 & "1"
    End Select
  Else
    Select Case Places
      Case 1
        Text = Sign & Space2 & "1" & Space1 & "$"
      Case 3
        Text = "1" & Space1 & Sign & Space2 & "$"
      Case Else
        Text = "1" & Space1 & "$" & Space2 & Sign
    End Select
  End If
  Do While (InStr(Text, "  ") > 0)
    Text = Replace(Text, "  ", " ")
  Loop
  PlatformMoneyLayout = Trim$(Text)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the pattern of Windows' order Order for the amount 1 with the symbol "$": ICURRENCY's four (Negative
'False) or INEGCURR's sixteen (Negative True). Without memory: error 7.
Private Function PlatformMoneyPattern(ByVal Order As Long, ByVal Negative As Boolean) As String
  On Error GoTo Failed
  If Negative Then
    Select Case Order
      Case 0: PlatformMoneyPattern = "($1)"
      Case 1: PlatformMoneyPattern = "-$1"
      Case 2: PlatformMoneyPattern = "$-1"
      Case 3: PlatformMoneyPattern = "$1-"
      Case 4: PlatformMoneyPattern = "(1$)"
      Case 5: PlatformMoneyPattern = "-1$"
      Case 6: PlatformMoneyPattern = "1-$"
      Case 7: PlatformMoneyPattern = "1$-"
      Case 8: PlatformMoneyPattern = "-1 $"
      Case 9: PlatformMoneyPattern = "-$ 1"
      Case 10: PlatformMoneyPattern = "1 $-"
      Case 11: PlatformMoneyPattern = "$ 1-"
      Case 12: PlatformMoneyPattern = "$ -1"
      Case 13: PlatformMoneyPattern = "1- $"
      Case 14: PlatformMoneyPattern = "($ 1)"
      Case Else: PlatformMoneyPattern = "(1 $)"
    End Select
  Else
    Select Case Order
      Case 0: PlatformMoneyPattern = "$1"
      Case 1: PlatformMoneyPattern = "1$"
      Case 2: PlatformMoneyPattern = "$ 1"
      Case Else: PlatformMoneyPattern = "1 $"
    End Select
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the separator of a Windows date or time pattern (its first character that is no letter, quote or
'space: "-" in "dd-MM-yyyy"), or Default when it has none. Without memory: error 7.
Private Function PlatformSeparatorOf(ByRef Pattern As String, ByVal Default As String) As String
  Dim Position As Long
  Dim Code As Long

  On Error GoTo Failed
  For Position = 1 To Len(Pattern)
    Code = (PeekInteger(StrPtr(Pattern) + ((Position - 1) * 2)) And &HFFFF&)
    If Not (((Code >= 65) And (Code <= 90)) Or ((Code >= 97) And (Code <= 122)) Or (Code = 39) Or (Code = 32)) Then
      PlatformSeparatorOf = Mid$(Pattern, Position, 1)
      Exit Function
    End If
  Next Position
  PlatformSeparatorOf = Default
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a strftime pattern (glibc's D_FMT, T_FMT: "%d-%m-%Y") as Windows' pattern of the same (Formatting's
'FormatWindowsDate: "dd-MM-yyyy"). %d dd, %e d, %m MM, %Y yyyy, %y yy, %b MMM, %B MMMM, %a ddd, %A dddd, %H HH, %k
'H, %I hh, %l h, %M mm, %S ss, %p tt, %T %R %D %F as their parts, %r %x %X as the locale's patterns (Depth 0
'only); the flag - drops the leading zero (%-d d); _ 0 ^ #, a width and E and O are passed over; a conversion
'without a Windows form is left out. Letters that are text are put in quotes ('h'), a quote as ''''. Without memory:
'error 7.
Private Function PlatformPatternOf(ByRef Text As String, ByVal Depth As Long) As String
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long
  Dim Mark As Long
  Dim NoZero As Boolean
  Dim Result As String

  On Error GoTo Failed
  Length = Len(Text)
  Position = 1
  Do While (Position <= Length)
    Code = (PeekInteger(StrPtr(Text) + ((Position - 1) * 2)) And &HFFFF&)
    Position = (Position + 1)
    If (Code = 37) Then
      NoZero = False
      Code = -1
      Do While (Position <= Length)
        Mark = (PeekInteger(StrPtr(Text) + ((Position - 1) * 2)) And &HFFFF&)
        Position = (Position + 1)
        If (Mark = 45) Then
          NoZero = True
        ElseIf Not ((Mark = 95) Or (Mark = 94) Or (Mark = 35) Or (Mark = 69) Or (Mark = 79) Or ((Mark >= 48) And (Mark <= 57))) Then
          Code = Mark
          Exit Do
        End If
      Loop
      Result = Result & PlatformPatternPart(Code, NoZero, Depth)
    ElseIf (((Code >= 65) And (Code <= 90)) Or ((Code >= 97) And (Code <= 122))) Then
      Result = Result & "'" & ChrW$(Code) & "'"
    ElseIf (Code = 39) Then
      Result = Result & "''''"
    Else
      Result = Result & ChrW$(Code)
    End If
  Loop
  PlatformPatternOf = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Windows' pattern for one strftime conversion (Code: the character after % and its flags; NoZero: the
'flag -), for PlatformPatternOf; "" for one that has none. Without memory: error 7.
Private Function PlatformPatternPart(ByVal Code As Long, ByVal NoZero As Boolean, ByVal Depth As Long) As String
  On Error GoTo Failed
  Select Case Code
    Case 100
      If NoZero Then PlatformPatternPart = "d" Else PlatformPatternPart = "dd"
    Case 101
      PlatformPatternPart = "d"
    Case 109
      If NoZero Then PlatformPatternPart = "M" Else PlatformPatternPart = "MM"
    Case 89, 71
      PlatformPatternPart = "yyyy"
    Case 121, 103
      PlatformPatternPart = "yy"
    Case 98, 104
      PlatformPatternPart = "MMM"
    Case 66
      PlatformPatternPart = "MMMM"
    Case 97
      PlatformPatternPart = "ddd"
    Case 65
      PlatformPatternPart = "dddd"
    Case 72
      If NoZero Then PlatformPatternPart = "H" Else PlatformPatternPart = "HH"
    Case 107
      PlatformPatternPart = "H"
    Case 73
      If NoZero Then PlatformPatternPart = "h" Else PlatformPatternPart = "hh"
    Case 108
      PlatformPatternPart = "h"
    Case 77
      If NoZero Then PlatformPatternPart = "m" Else PlatformPatternPart = "mm"
    Case 83
      If NoZero Then PlatformPatternPart = "s" Else PlatformPatternPart = "ss"
    Case 112, 80
      PlatformPatternPart = "tt"
    Case 84
      PlatformPatternPart = "HH:mm:ss"
    Case 82
      PlatformPatternPart = "HH:mm"
    Case 68
      PlatformPatternPart = "MM/dd/yy"
    Case 70
      PlatformPatternPart = "yyyy-MM-dd"
    Case 114
      If (Depth = 0) Then PlatformPatternPart = PlatformPatternOf(PlatformLocaleText(ITEM_T_FMT_AMPM), 1)
      If (Len(PlatformPatternPart) = 0) Then PlatformPatternPart = "hh:mm:ss tt"
    Case 120
      If (Depth = 0) Then PlatformPatternPart = PlatformPatternOf(PlatformLocaleText(ITEM_D_FMT), 1)
    Case 88
      If (Depth = 0) Then PlatformPatternPart = PlatformPatternOf(PlatformLocaleText(ITEM_T_FMT), 1)
    Case 110
      PlatformPatternPart = " "
    Case 116
      PlatformPatternPart = ChrW$(9)
    Case 37
      PlatformPatternPart = "%"
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the user's locale (newlocale of LC_NUMERIC, LC_TIME and LC_MONETARY, masks 2, 4 and 16, from LANG,
'LC_ALL and LC_*), made at the first call; the "C" locale when the user's cannot be made (a locale that is not
'installed); 0 when neither can. The program's own locale (setlocale) is not changed. Without memory: error 7.
Private Function PlatformLocale() As LongPtr
  Dim Blank(0 To 1) As Byte
  Dim Posix(0 To 1) As Byte
  Dim Fault As Long
  Dim Locked As Boolean

  'Under ReadOnceLock, which is left before an error is raised (also an unforeseen one: the handler).
  On Error GoTo Failed
  LockEnter VarPtr(ReadOnceLock)
  Locked = True
  If Not LocaleTried Then
    Locale = LibcNewLocale(&H16&, VarPtr(Blank(0)), 0)
    If (Locale = 0) Then
      'Only a locale that is not there falls back to "C": one that could not be made for lack of memory is
      'tried again at the next call.
      If (PlatformErrno() = ERRNO_ENOMEM) Then
        Fault = 7
      Else
        Posix(0) = 67
        Locale = LibcNewLocale(&H16&, VarPtr(Posix(0)), 0)
        If (Locale = 0) Then
          If (PlatformErrno() = ERRNO_ENOMEM) Then Fault = 7
        End If
      End If
    End If
    If (Fault = 0) Then LocaleTried = True
  End If
  PlatformLocale = Locale
  Locked = False
  LockLeave VarPtr(ReadOnceLock)
  If (Fault <> 0) Then Err.Raise Fault
  Exit Function
Failed:
  Fault = Err.Number
  If Locked Then LockLeave VarPtr(ReadOnceLock)
  Err.Raise Fault
End Function

'Returns a text item of the user's locale (nl_langinfo_l), or "" when there is none. Without memory: error 7.
Private Function PlatformLocaleText(ByVal Item As Long) As String
  Dim Address As LongPtr

  On Error GoTo Failed
  If (PlatformLocale() = 0) Then Exit Function
  Address = LibcLangInfo(Item, Locale)
  PlatformLocaleText = PlatformTextOfC(Address)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns an item of the user's locale that is one number in a byte (frac_digits, p_cs_precedes, the first day of
'the week), or -1 when there is none (CHAR_MAX, 127: not given). Without memory: error 7.
Private Function PlatformLocaleByte(ByVal Item As Long) As Long
  Dim Address As LongPtr

  On Error GoTo Failed
  PlatformLocaleByte = -1
  If (PlatformLocale() = 0) Then Exit Function
  Address = LibcLangInfo(Item, Locale)
  If (Address = 0) Then Exit Function
  PlatformLocaleByte = PeekByte(Address)
  If (PlatformLocaleByte >= 127) Then PlatformLocaleByte = -1
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Tells whether Text holds ChrW$(0) (read in place: nothing is made).
Private Function PlatformHoldsZero(ByRef Text As String) As Boolean
  Dim Position As Long

  For Position = 0 To (Len(Text) - 1)
    If (PeekInteger(StrPtr(Text) + (Position * 2)) = 0) Then
      PlatformHoldsZero = True
      Exit Function
    End If
  Next Position
End Function

'Fills Bytes with Text as UTF-8 and a 0 byte after it, a C string for libc. Returns False when Text holds
'ChrW$(0), which a C string cannot (Fault 0), or when there is no memory for Bytes (Fault 7).
Private Function PlatformCText(ByRef Text As String, Bytes() As Byte, ByRef Fault As Long) As Boolean
  Dim High As Long
  Dim Used As LongLong

  Fault = 0
  If PlatformHoldsZero(Text) Then Exit Function
  On Error GoTo Failed
  ReDim Bytes(0 To ((Len(Text) * 3) + 7)) As Byte
  Used = PlatformUtf8OfUnits(StrPtr(Text), Len(Text), Bytes, 0, High)
  If (High <> 0) Then Used = PlatformPutUtf8(Bytes, Used, &HFFFD&)
  Bytes(Used) = 0
  PlatformCText = True
  Exit Function
Failed:
  Fault = Err.Number
End Function

'Writes Count UTF-16 units from Address as UTF-8 into Bytes from Start on, which must have room for three bytes
'a unit and three more; High carries a high surrogate whose low one may come with the next piece (0: none). A
'surrogate without its other half becomes U+FFFD. Returns how many bytes it wrote.
Private Function PlatformUtf8OfUnits(ByVal Address As LongPtr, ByVal Count As LongLong, Bytes() As Byte, ByVal Start As LongLong, ByRef High As Long) As LongLong
  Dim Index As LongLong
  Dim Unit As Long
  Dim Used As LongLong

  Used = Start
  For Index = 0 To (Count - 1)
    Unit = (PeekInteger(Address + (Index * 2)) And &HFFFF&)
    If ((High <> 0) And (Unit >= &HDC00&) And (Unit <= &HDFFF&)) Then
      Used = PlatformPutUtf8(Bytes, Used, (&H10000 + ((High - &HD800&) * 1024) + (Unit - &HDC00&)))
      High = 0
    Else
      If (High <> 0) Then
        Used = PlatformPutUtf8(Bytes, Used, &HFFFD&)
        High = 0
      End If
      If ((Unit >= &HD800&) And (Unit <= &HDBFF&)) Then
        High = Unit
      ElseIf ((Unit >= &HDC00&) And (Unit <= &HDFFF&)) Then
        Used = PlatformPutUtf8(Bytes, Used, &HFFFD&)
      Else
        Used = PlatformPutUtf8(Bytes, Used, Unit)
      End If
    End If
  Next Index
  PlatformUtf8OfUnits = (Used - Start)
End Function

'Writes the character Code (0 to &H10FFFF) as UTF-8 at Bytes(Used) on; returns the place after it.
Private Function PlatformPutUtf8(Bytes() As Byte, ByVal Used As LongLong, ByVal Code As Long) As LongLong
  If (Code < &H80&) Then
    Bytes(Used) = Code
    PlatformPutUtf8 = (Used + 1)
  ElseIf (Code < &H800&) Then
    Bytes(Used) = (&HC0& Or (Code \ 64))
    Bytes(Used + 1) = (&H80& Or (Code And 63))
    PlatformPutUtf8 = (Used + 2)
  ElseIf (Code < &H10000) Then
    Bytes(Used) = (&HE0& Or (Code \ 4096))
    Bytes(Used + 1) = (&H80& Or ((Code \ 64) And 63))
    Bytes(Used + 2) = (&H80& Or (Code And 63))
    PlatformPutUtf8 = (Used + 3)
  Else
    Bytes(Used) = (&HF0& Or (Code \ 262144))
    Bytes(Used + 1) = (&H80& Or ((Code \ 4096) And 63))
    Bytes(Used + 2) = (&H80& Or ((Code \ 64) And 63))
    Bytes(Used + 3) = (&H80& Or (Code And 63))
    PlatformPutUtf8 = (Used + 4)
  End If
End Function

'Decodes the UTF-8 of Count bytes at Address into UTF-16 units at Target (only counts them when Target is 0), at
'most Most units, and returns how many; Used gives the bytes taken. As ConsoleStream reads UTF-8: a byte that
'cannot start a character, a lead byte whose followers are missing (the byte that is no follower is read again),
'a surrogate, an overlong form or a code above U+10FFFF is U+FFFD. With KeepTail a character cut off at the end
'is not taken (its bytes wait for the rest). A character above U+FFFF that does not fit the last unit stays,
'unless it is the first: then it is U+FFFD.
Private Function PlatformUnitsOfUtf8(ByVal Address As LongPtr, ByVal Count As LongLong, ByVal Target As LongPtr, ByVal Most As LongLong, ByVal KeepTail As Boolean, ByRef Used As LongLong) As LongLong
  Dim Position As LongLong
  Dim Units As LongLong
  Dim First As Long
  Dim Follow As Long
  Dim Need As Long
  Dim Least As Long
  Dim Code As Long
  Dim Index As Long
  Dim Taken As Long

  Do While ((Position < Count) And (Units < Most))
    First = PeekByte(Address + Position)
    Need = 0
    Least = 0
    If (First < &H80&) Then
      Code = First
    ElseIf ((First >= &HC2&) And (First <= &HDF&)) Then
      Code = (First And &H1F&)
      Need = 1
      Least = &H80&
    ElseIf ((First >= &HE0&) And (First <= &HEF&)) Then
      Code = (First And &HF&)
      Need = 2
      Least = &H800&
    ElseIf ((First >= &HF0&) And (First <= &HF4&)) Then
      Code = (First And 7)
      Need = 3
      Least = &H10000
    Else
      Code = &HFFFD&
    End If
    Taken = 1
    For Index = 1 To Need
      If ((Position + Index) >= Count) Then
        If KeepTail Then
          Used = Position
          PlatformUnitsOfUtf8 = Units
          Exit Function
        End If
        Code = &HFFFD&
        Least = 0
        Exit For
      End If
      Follow = PeekByte(Address + Position + Index)
      If ((Follow And &HC0&) <> &H80&) Then
        Code = &HFFFD&
        Least = 0
        Exit For
      End If
      Code = ((Code * 64) Or (Follow And 63))
      Taken = (Taken + 1)
    Next Index
    If ((Code < Least) Or ((Code >= &HD800&) And (Code <= &HDFFF&)) Or (Code > &H10FFFF)) Then Code = &HFFFD&
    If (Code >= &H10000) Then
      If ((Units + 2) > Most) Then
        If (Units > 0) Then Exit Do
        Code = &HFFFD&
      End If
    End If
    Position = (Position + Taken)
    If (Code >= &H10000) Then
      If (Target <> 0) Then
        PlatformPutUnit Target, Units, (&HD800& + ((Code - &H10000) \ 1024))
        PlatformPutUnit Target, (Units + 1), (&HDC00& + ((Code - &H10000) And 1023))
      End If
      Units = (Units + 2)
    Else
      If (Target <> 0) Then PlatformPutUnit Target, Units, Code
      Units = (Units + 1)
    End If
  Loop
  Used = Position
  PlatformUnitsOfUtf8 = Units
End Function

'Writes the UTF-16 unit Code (0 to 65535) as the Index-th unit at Target.
Private Sub PlatformPutUnit(ByVal Target As LongPtr, ByVal Index As LongLong, ByVal Code As Long)
  Dim Unit As Integer

  If (Code > 32767) Then Unit = (Code - 65536) Else Unit = Code
  PokeInteger (Target + (Index * 2)), Unit
End Sub

'Returns the UTF-8 C string at Address (up to its 0 byte) as a String, "" for 0. Without memory: error 7.
Private Function PlatformTextOfC(ByVal Address As LongPtr) As String
  Dim Count As LongLong

  On Error GoTo Failed
  If (Address = 0) Then Exit Function
  Do While (PeekByte(Address + Count) <> 0)
    Count = (Count + 1)
  Loop
  PlatformTextOfC = PlatformTextOfBytes(Address, Count)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Count bytes of UTF-8 at Address as a String (broken UTF-8 as U+FFFD; a 0 byte is ChrW$(0)). Without memory:
'error 7.
Private Function PlatformTextOfBytes(ByVal Address As LongPtr, ByVal Count As LongLong) As String
  Dim Units As LongLong
  Dim Used As LongLong

  If (Count <= 0) Then Exit Function
  Units = PlatformUnitsOfUtf8(Address, Count, 0, Count, False, Used)
  If (Units <= 0) Then Exit Function
  'The text is made in the result itself, so nothing is copied after it.
  PlatformTextOfBytes = String$(Units, 0)
  If (Len(PlatformTextOfBytes) <> Units) Then Err.Raise 7
  Units = PlatformUnitsOfUtf8(Address, Count, StrPtr(PlatformTextOfBytes), Units, False, Used)
End Function

'Returns the byte, 0 to 255, that the UTF-16 unit Code is in Windows-1252, the closest character where 1252 has
'none (U+0101 is "a"), else 63 ("?"), as Windows' WideCharToMultiByte gives them on a PC with code page 1252
'(PlatformToAnsi). The same table as Strings.bas's StringAnsiByte (AscA), generated from VB6's Asc of all 65536
'units on such a PC (measured 2026-12-13).
Private Function PlatformAnsiByte(ByVal Code As Long) As Long
  Select Case Code
    Case 0 To 127, 129, 141, 143, 144, 157, 160 To 255
      PlatformAnsiByte = Code
    Case 8192 To 8198, 8200 To 8202, 12288
      PlatformAnsiByte = 32
    Case 451, 65281
      PlatformAnsiByte = 33
    Case 698, 782, 8223, 8243, 8246, 65282
      PlatformAnsiByte = 34
    Case 65283
      PlatformAnsiByte = 35
    Case 65284
      PlatformAnsiByte = 36
    Case 1642, 65285
      PlatformAnsiByte = 37
    Case 65286
      PlatformAnsiByte = 38
    Case 697, 700, 712, 8219, 8242, 65287
      PlatformAnsiByte = 39
    Case 8992, 65288
      PlatformAnsiByte = 40
    Case 8993, 65289
      PlatformAnsiByte = 41
    Case 8727, 65290
      PlatformAnsiByte = 42
    Case 9484, 9488, 9492, 9496, 9500, 9532, 9554 To 9565, 9578 To 9580, 65291
      PlatformAnsiByte = 43
    Case 65292
      PlatformAnsiByte = 44
    Case 8208 To 8210, 8213, 8722, 9472, 9516, 9524, 9552, 9572 To 9577, 65293
      PlatformAnsiByte = 45
    Case 65294
      PlatformAnsiByte = 46
    Case 8260, 8725, 65295
      PlatformAnsiByte = 47
    Case 8320, 65296
      PlatformAnsiByte = 48
    Case 8321, 65297
      PlatformAnsiByte = 49
    Case 8322, 65298
      PlatformAnsiByte = 50
    Case 8323, 65299
      PlatformAnsiByte = 51
    Case 8308, 8324, 65300
      PlatformAnsiByte = 52
    Case 8309, 8325, 65301
      PlatformAnsiByte = 53
    Case 8310, 8326, 65302
      PlatformAnsiByte = 54
    Case 8311, 8327, 65303
      PlatformAnsiByte = 55
    Case 8312, 8328, 8734, 65304
      PlatformAnsiByte = 56
    Case 8329, 65305
      PlatformAnsiByte = 57
    Case 1417, 8758, 65306
      PlatformAnsiByte = 58
    Case 894, 65307
      PlatformAnsiByte = 59
    Case 9001, 12296, 65308
      PlatformAnsiByte = 60
    Case 8215, 8801, 8804, 8805, 65309
      PlatformAnsiByte = 61
    Case 9002, 12297, 65310
      PlatformAnsiByte = 62
    Case 65312
      PlatformAnsiByte = 64
    Case 256, 258, 260, 461, 478, 65313
      PlatformAnsiByte = 65
    Case 8492, 65314
      PlatformAnsiByte = 66
    Case 262, 264, 266, 268, 8450, 8493, 65315
      PlatformAnsiByte = 67
    Case 270, 65316
      PlatformAnsiByte = 68
    Case 274, 276, 278, 280, 282, 8455, 8496, 65317
      PlatformAnsiByte = 69
    Case 934, 8497, 65318
      PlatformAnsiByte = 70
    Case 284, 286, 288, 290, 484, 486, 915, 65319
      PlatformAnsiByte = 71
    Case 292, 294, 8459 To 8461, 65320
      PlatformAnsiByte = 72
    Case 296, 298, 300, 302, 304, 407, 463, 8464, 8465, 65321
      PlatformAnsiByte = 73
    Case 308, 65322
      PlatformAnsiByte = 74
    Case 310, 488, 8490, 65323
      PlatformAnsiByte = 75
    Case 313, 315, 317, 321, 8466, 65324
      PlatformAnsiByte = 76
    Case 8499, 65325
      PlatformAnsiByte = 77
    Case 323, 325, 327, 8469, 65326
      PlatformAnsiByte = 78
    Case 332, 334, 336, 415, 416, 465, 490, 492, 937, 65327
      PlatformAnsiByte = 79
    Case 8359, 8472, 8473, 65328
      PlatformAnsiByte = 80
    Case 8474, 65329
      PlatformAnsiByte = 81
    Case 340, 342, 344, 8475 To 8477, 65330
      PlatformAnsiByte = 82
    Case 346, 348, 350, 931, 65331
      PlatformAnsiByte = 83
    Case 354, 356, 358, 430, 920, 65332
      PlatformAnsiByte = 84
    Case 360, 362, 364, 366, 368, 370, 431, 467, 469, 471, 473, 475, 65333
      PlatformAnsiByte = 85
    Case 65334
      PlatformAnsiByte = 86
    Case 372, 65335
      PlatformAnsiByte = 87
    Case 65336
      PlatformAnsiByte = 88
    Case 374, 65337
      PlatformAnsiByte = 89
    Case 377, 379, 8484, 8488, 65338
      PlatformAnsiByte = 90
    Case 12314, 65339
      PlatformAnsiByte = 91
    Case 8726, 65340
      PlatformAnsiByte = 92
    Case 12315, 65341
      PlatformAnsiByte = 93
    Case 708, 770, 8963, 65342
      PlatformAnsiByte = 94
    Case 717, 817, 818, 9604, 65343
      PlatformAnsiByte = 95
    Case 715, 768, 8245, 65344
      PlatformAnsiByte = 96
    Case 257, 259, 261, 462, 479, 945, 65345
      PlatformAnsiByte = 97
    Case 384, 65346
      PlatformAnsiByte = 98
    Case 263, 265, 267, 269, 65347
      PlatformAnsiByte = 99
    Case 271, 273, 948, 65348
      PlatformAnsiByte = 100
    Case 275, 277, 279, 281, 283, 949, 8494, 8495, 65349
      PlatformAnsiByte = 101
    Case 966, 65350
      PlatformAnsiByte = 102
    Case 285, 287, 289, 291, 485, 487, 609, 8458, 65351
      PlatformAnsiByte = 103
    Case 293, 295, 1211, 8462, 65352
      PlatformAnsiByte = 104
    Case 297, 299, 301, 303, 305, 464, 65353
      PlatformAnsiByte = 105
    Case 309, 496, 65354
      PlatformAnsiByte = 106
    Case 311, 489, 65355
      PlatformAnsiByte = 107
    Case 314, 316, 318, 322, 410, 8467, 65356
      PlatformAnsiByte = 108
    Case 65357
      PlatformAnsiByte = 109
    Case 324, 326, 328, 8319, 8745, 65358
      PlatformAnsiByte = 110
    Case 333, 335, 337, 417, 466, 491, 493, 8500, 65359
      PlatformAnsiByte = 111
    Case 960, 65360
      PlatformAnsiByte = 112
    Case 65361
      PlatformAnsiByte = 113
    Case 341, 343, 345, 65362
      PlatformAnsiByte = 114
    Case 347, 349, 351, 963, 65363
      PlatformAnsiByte = 115
    Case 355, 357, 359, 427, 964, 65364
      PlatformAnsiByte = 116
    Case 361, 363, 365, 367, 369, 371, 432, 468, 470, 472, 474, 476, 65365
      PlatformAnsiByte = 117
    Case 8730, 65366
      PlatformAnsiByte = 118
    Case 373, 65367
      PlatformAnsiByte = 119
    Case 65368
      PlatformAnsiByte = 120
    Case 375, 65369
      PlatformAnsiByte = 121
    Case 378, 380, 438, 65370
      PlatformAnsiByte = 122
    Case 65371
      PlatformAnsiByte = 123
    Case 448, 8739, 10072, 65372
      PlatformAnsiByte = 124
    Case 65373
      PlatformAnsiByte = 125
    Case 771, 8764, 65374
      PlatformAnsiByte = 126
    Case 8364
      PlatformAnsiByte = 128
    Case 8218
      PlatformAnsiByte = 130
    Case 401, 402
      PlatformAnsiByte = 131
    Case 8222
      PlatformAnsiByte = 132
    Case 8230
      PlatformAnsiByte = 133
    Case 8224
      PlatformAnsiByte = 134
    Case 8225
      PlatformAnsiByte = 135
    Case 710
      PlatformAnsiByte = 136
    Case 8240
      PlatformAnsiByte = 137
    Case 352
      PlatformAnsiByte = 138
    Case 8249
      PlatformAnsiByte = 139
    Case 338
      PlatformAnsiByte = 140
    Case 381
      PlatformAnsiByte = 142
    Case 8216
      PlatformAnsiByte = 145
    Case 8217
      PlatformAnsiByte = 146
    Case 8220
      PlatformAnsiByte = 147
    Case 8221
      PlatformAnsiByte = 148
    Case 8226
      PlatformAnsiByte = 149
    Case 8211
      PlatformAnsiByte = 150
    Case 8212
      PlatformAnsiByte = 151
    Case 732, 8776
      PlatformAnsiByte = 152
    Case 8482
      PlatformAnsiByte = 153
    Case 353
      PlatformAnsiByte = 154
    Case 8250
      PlatformAnsiByte = 155
    Case 339
      PlatformAnsiByte = 156
    Case 382
      PlatformAnsiByte = 158
    Case 376
      PlatformAnsiByte = 159
    Case 8199, 8239
      PlatformAnsiByte = 160
    Case 8353
      PlatformAnsiByte = 162
    Case 8356
      PlatformAnsiByte = 163
    Case 9788
      PlatformAnsiByte = 164
    Case 8962, 9474, 9508, 9553, 9566 To 9571, 9608, 9612, 9616 To 9619, 9632
      PlatformAnsiByte = 166
    Case 776
      PlatformAnsiByte = 168
    Case 8810, 12298
      PlatformAnsiByte = 171
    Case 8976
      PlatformAnsiByte = 172
    Case 713, 772, 773, 9600
      PlatformAnsiByte = 175
    Case 730, 778, 8304, 8728
      PlatformAnsiByte = 176
    Case 8723
      PlatformAnsiByte = 177
    Case 714, 769
      PlatformAnsiByte = 180
    Case 956
      PlatformAnsiByte = 181
    Case 8228, 8729, 8901, 12539
      PlatformAnsiByte = 183
    Case 807
      PlatformAnsiByte = 184
    Case 8811, 12299
      PlatformAnsiByte = 187
    Case 8491
      PlatformAnsiByte = 197
    Case 272, 393
      PlatformAnsiByte = 208
    Case 8709
      PlatformAnsiByte = 216
    Case 946
      PlatformAnsiByte = 223
    Case Else
      PlatformAnsiByte = 63
  End Select
End Function

'Returns the UTF-16 unit of the byte Code, 0 to 255, in Windows-1252 (PlatformFromAnsi): 128 to 159 hold the euro
'sign, quotes, dashes and a few letters; the other bytes are the Unicode characters of the same code (as
'Strings.bas's StringAnsiUnit, VB6's Chr on a PC with code page 1252, measured 2026-12-13).
Private Function PlatformAnsiUnit(ByVal Code As Long) As Long
  Select Case Code
    Case 128
      PlatformAnsiUnit = 8364
    Case 130
      PlatformAnsiUnit = 8218
    Case 131
      PlatformAnsiUnit = 402
    Case 132
      PlatformAnsiUnit = 8222
    Case 133
      PlatformAnsiUnit = 8230
    Case 134
      PlatformAnsiUnit = 8224
    Case 135
      PlatformAnsiUnit = 8225
    Case 136
      PlatformAnsiUnit = 710
    Case 137
      PlatformAnsiUnit = 8240
    Case 138
      PlatformAnsiUnit = 352
    Case 139
      PlatformAnsiUnit = 8249
    Case 140
      PlatformAnsiUnit = 338
    Case 142
      PlatformAnsiUnit = 381
    Case 145
      PlatformAnsiUnit = 8216
    Case 146
      PlatformAnsiUnit = 8217
    Case 147
      PlatformAnsiUnit = 8220
    Case 148
      PlatformAnsiUnit = 8221
    Case 149
      PlatformAnsiUnit = 8226
    Case 150
      PlatformAnsiUnit = 8211
    Case 151
      PlatformAnsiUnit = 8212
    Case 152
      PlatformAnsiUnit = 732
    Case 153
      PlatformAnsiUnit = 8482
    Case 154
      PlatformAnsiUnit = 353
    Case 155
      PlatformAnsiUnit = 8250
    Case 156
      PlatformAnsiUnit = 339
    Case 158
      PlatformAnsiUnit = 382
    Case 159
      PlatformAnsiUnit = 376
    Case Else
      PlatformAnsiUnit = Code
  End Select
End Function
