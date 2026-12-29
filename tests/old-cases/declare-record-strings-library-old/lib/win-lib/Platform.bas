Attribute VB_Name = "Platform"
'What UBE's library needs from Windows, behind names every system's library has (std-lib\win-lib for
'Windows; Linux and macOS get their own module of this name): memory from the process heap, and copying and
'comparing memory through the system, not with Peek and Poke, so a program that uses neither does not get
'their fault handling; and standard output and input (the console). Only Windows' library lists this module
'(UBEWin.vbp).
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
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal Handle As LongPtr, ByRef Mode As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Written As Long, ByVal Reserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Written As Long, ByVal Overlapped As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Done As Long, ByVal Overlapped As LongPtr) As Long
Private Declare Function ReadConsoleW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Buffer As LongPtr, ByVal Count As Long, ByRef Done As Long, ByVal Control As LongPtr) As Long
Private Declare Function GetNumberOfConsoleInputEvents Lib "kernel32" (ByVal Handle As LongPtr, ByRef Count As Long) As Long
Private Declare Function ReadConsoleInputW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Record As LongPtr, ByVal Count As Long, ByRef Done As Long) As Long
Private Declare Function GetConsoleScreenBufferInfo Lib "kernel32" (ByVal Handle As LongPtr, ByVal Info As LongPtr) As Long
Private Declare Function SetConsoleTextAttribute Lib "kernel32" (ByVal Handle As LongPtr, ByVal Attributes As Long) As Long

'The process heap, found at the first block asked for.
Private Heap As LongPtr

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

'Returns how many bytes at the start of First and Second (Length bytes each) are the same.
Public Function PlatformCompare(ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As LongPtr
  PlatformCompare = RtlCompareMemory(First, Second, Length)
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

'Returns the system's line end: CR LF.
Public Function PlatformLineEnd() As String
  PlatformLineEnd = ChrW$(13) & ChrW$(10)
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

'Sets the colors of the text written to the console from now on: Fore and Back are QBasic's numbers (0 to
'15), which are the console's own (1 blue, 2 green, 4 red, 8 bright). To a pipe or a file nothing happens.
Public Sub PlatformSetColors(ByVal Fore As Long, ByVal Back As Long)
  Dim Screen As ConsoleScreen

  If Not PlatformOutputIsConsole() Then Exit Sub
  If Not HasColors Then
    If (GetConsoleScreenBufferInfo(OutputHandle, VarPtr(Screen)) = 0) Then Exit Sub
    FirstColors = (Screen.Attributes And &HFFFF&)
    HasColors = True
  End If
  Call SetConsoleTextAttribute(OutputHandle, (Fore + (Back * 16)))
End Sub

'Gives the console back the colors it had before the first PlatformSetColors.
Public Sub PlatformResetColors()
  If HasColors Then Call SetConsoleTextAttribute(OutputHandle, FirstColors)
End Sub
