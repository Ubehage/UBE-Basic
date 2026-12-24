Attribute VB_Name = "Files"
'VB6's files (VBA.FileSystem), as UBE library code: the file numbers 1 to 512 that Open gives a file, and what
'the file statements do with them. The compiler makes each file statement one call of a procedure here (Open
'FileOpen, Close FileClose, Print # FilePrint, Line Input # FileLineInput, Flush # Flush); EOF, LOF, Loc, FreeFile
'and Flush are the names a program calls. Text is written as UTF-8 and read as UTF-8 or the PC's code page (owner, 2026-12-15). What is
'tied to the system comes from Platform.
Option Explicit

'One file number: its file's handle (0 when the number is free), how it was opened (1 Input, 2 Output, 3
'Append), the column Print # writes at next (from 1), and for reading: whether the text is UTF-8, the bytes
'read ahead (Ahead, Count of them, Place the next one), the bytes taken so far, and whether the file is used up;
'for writing, the bytes written since it was opened (those still in Pending too) and the bytes that wait in Pending to
'be written (PendingCount; BufferBytes). FullPath: the file's full path (PlatformFullPath).
Private Type FileNumber
  Handle As LongPtr
  Mode As Long
  FullPath As String
  Column As LongLong
  IsUtf8 As Boolean
  Ahead() As Byte
  Count As Long
  Place As Long
  Taken As LongLong
  Ended As Boolean
  Written As LongLong
  Pending() As Byte
  PendingCount As Long
End Type

'VB6 takes 512 too, although FreeFile never gives it (measured 2026-12-15).
Private Const LAST_NUMBER As Long = 512
Private Const AHEAD_BYTES As Long = 65536
Private Const ZONE_WIDTH As Long = 14
'What Print # writes waits in a buffer of 512 bytes per number, as in VB6 (BufferBytes).
Private Const BUFFER_BYTES As Long = 512

Private Numbers(1 To 512) As FileNumber

'Lets one thread at a time take a number (FileOpen) or free one (CloseNumber), and look through the open ones
'(IsOpenAlready), T43 (LockEnter). Using one number from two threads at once is the program's to keep
'apart, as it is in other languages.
Private NumbersLock As Long

'Open <Path> For <Mode> [Access ...] [Lock ...] As #<Number> (Mode 1 Input, 2 Output, 3 Append; Share as
'PlatformFileOpen takes it). Errors as VB6's (measured 2026-12-15): a number outside 1 to 512 52, one in use
'55, an empty path 75, a file this program has open already when either Open writes 55 (VB6: File already
'open; two Opens for Input are no error), else the system's (53 not found, 76 no such folder, 75 a folder or no
'access, 70 open elsewhere in a way that excludes this, 52 a bad name). Without memory: error 7, and the number
'stays closed.
Public Sub FileOpen(ByVal Path As String, ByVal Mode As Long, ByVal Share As Long, ByVal Number As Long)
  Dim Handle As LongPtr
  Dim Problem As Long
  Dim FullPath As String
  Dim Locked As Boolean

  On Error GoTo Failed
  If ((Number < 1) Or (Number > LAST_NUMBER)) Then Err.Raise 52
  'Looked at here for the order of the errors, as before (55 before 75 and before the path's own), and again
  'under the lock, where it counts.
  If (Numbers(Number).Handle <> 0) Then Err.Raise 55
  If (Len(Path) = 0) Then Err.Raise 75
  FullPath = PlatformFullPath(Path)
  LockEnter VarPtr(NumbersLock)
  Locked = True
  If (Numbers(Number).Handle <> 0) Then Err.Raise 55
  If IsOpenAlready(FullPath, Mode) Then Err.Raise 55
  Handle = PlatformFileOpen(Path, Mode, Share, Problem)
  If (Handle = 0) Then Err.Raise Problem
  Numbers(Number).Handle = Handle
  Numbers(Number).Mode = Mode
  Numbers(Number).FullPath = FullPath
  Numbers(Number).Column = 1
  Numbers(Number).Count = 0
  Numbers(Number).Place = 0
  Numbers(Number).Taken = 0
  Numbers(Number).Written = 0
  Numbers(Number).Ended = False
  Numbers(Number).IsUtf8 = False
  Numbers(Number).PendingCount = 0
  If (Mode = 1) Then
    ReDim Numbers(Number).Ahead(0 To (AHEAD_BYTES - 1)) As Byte
    Numbers(Number).IsUtf8 = IsUtf8File(Number)
  Else
    ReDim Numbers(Number).Pending(0 To (BUFFER_BYTES - 1)) As Byte
  End If
  Locked = False
  LockLeave VarPtr(NumbersLock)
  Exit Sub
Failed:
  If (Handle <> 0) Then
    Call PlatformFileClose(Handle)
    Numbers(Number).Handle = 0
  End If
  If Locked Then LockLeave VarPtr(NumbersLock)
  Err.Raise Err.Number
End Sub

'Tells whether a number is open on the file FullPath (compared as text, in any case where the system's names are
'(PlatformNamesFoldCase); "" is no file) where it or
'an Open with Mode (1 Input, 2 Output, 3 Append) writes (FileOpen).
Private Function IsOpenAlready(ByRef FullPath As String, ByVal Mode As Long) As Boolean
  Dim Number As Long
  Dim Folded As String
  Dim Other As String
  Dim Fold As Boolean

  On Error GoTo Failed
  If (Len(FullPath) = 0) Then Exit Function
  Fold = PlatformNamesFoldCase()
  If Fold Then Folded = LCase$(FullPath) Else Folded = FullPath
  For Number = 1 To LAST_NUMBER
    If (Numbers(Number).Handle <> 0) Then
      If ((Mode <> 1) Or (Numbers(Number).Mode <> 1)) Then
        If Fold Then Other = LCase$(Numbers(Number).FullPath) Else Other = Numbers(Number).FullPath
        If (Other = Folded) Then
          IsOpenAlready = True
          Exit Function
        End If
      End If
    End If
  Next Number
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Close [#n, ...]: closes the numbers given, or every open one when none is given, after writing what waits in
'their buffers; a write that fails raises its error after the number is closed (Close without numbers: the first). A number that is not open, 0
'too, is no error; one below 0 or over 512 is 52 (VB6, measured 2026-12-15; VB6 gives 6 for one past an
'Integer), text 13, Null 94 (VB6, measured 2026-12-17). The compiler calls it once for each number of a Close
'(ParseClose), so each is closed as by a Close of its own, as in VB6; given several, it closes them in order up to
'the first that fails, as those Close statements would. It has no error handler, so when it succeeds it leaves
'Err as it was, as VB6 does. A number that cannot be converted fails its conversion, and that error (13, 94) goes
'up from here (no handler); the second conversion and the check after it are from the rule before 0.0.300.
Public Sub FileClose(ParamArray Given() As Variant)
  Dim Index As Long
  Dim Number As Long
  Dim Other As Long
  Dim Problem As Long
  Dim First As Long

  If (UBound(Given) < LBound(Given)) Then
    For Number = 1 To LAST_NUMBER
      If (Numbers(Number).Handle <> 0) Then
        Problem = CloseNumber(Number)
        If (First = 0) Then First = Problem
      End If
    Next Number
    If (First <> 0) Then Err.Raise First
    Exit Sub
  End If
  For Index = LBound(Given) To UBound(Given)
    Number = -1
    Number = Given(Index)
    Other = 0
    Other = Given(Index)
    If (Number <> Other) Then Err.Raise Err.Number
    If ((Number < 0) Or (Number > LAST_NUMBER)) Then Err.Raise 52
    If (Number > 0) Then
      If (Numbers(Number).Handle <> 0) Then
        Problem = CloseNumber(Number)
        If (Problem <> 0) Then Err.Raise Problem
      End If
    End If
  Next Index
End Sub

'Flush [#n, ...] (UBE's own; owner, 2026-12-17: "introduce a new keyword/function that flush the buffer
'immediately on command"): writes what waits in the buffers of the numbers given, or of every open one when none
'is given, to the file at once, as Close would, and leaves them open. The compiler calls it once for each number
'of a Flush # statement, as for Close; Flush without #, or Flush 1, is an ordinary call of this Sub, so a
'program's own Flush wins over it. The numbers are checked as Close checks them: one that is not open, or open for
'Input, is no error; below 0 or over 512 52, text 13, Null 94. A write that fails raises its error (Flush
'without numbers: the first, after trying every number). It has no error handler, so it leaves Err as it was
'when it succeeds.
Public Sub Flush(ParamArray Given() As Variant)
  Dim Index As Long
  Dim Number As Long
  Dim Other As Long
  Dim Problem As Long
  Dim First As Long

  If (UBound(Given) < LBound(Given)) Then
    For Number = 1 To LAST_NUMBER
      If (Numbers(Number).Handle <> 0) Then
        Problem = WriteOut(Number)
        If (First = 0) Then First = Problem
      End If
    Next Number
    If (First <> 0) Then Err.Raise First
    Exit Sub
  End If
  For Index = LBound(Given) To UBound(Given)
    Number = -1
    Number = Given(Index)
    Other = 0
    Other = Given(Index)
    If (Number <> Other) Then Err.Raise Err.Number
    If ((Number < 0) Or (Number > LAST_NUMBER)) Then Err.Raise 52
    If (Number > 0) Then
      If (Numbers(Number).Handle <> 0) Then
        Problem = WriteOut(Number)
        If (Problem <> 0) Then Err.Raise Problem
      End If
    End If
  Next Index
End Sub

'Writes out what waits in every open number's buffer when the program ends (the compiler calls it from
'@ube.program.end when the program opens files), as VB6 does for files left open. Errors are lost: nothing is
'left to report them to.
Private Sub FilesEnd()
  'Resume Next: at the program's end every number is still written out when one fails; nothing is left to tell.
  On Error Resume Next
  Dim Number As Long

  For Number = 1 To LAST_NUMBER
    If (Numbers(Number).Handle <> 0) Then Call WriteOut(Number)
  Next Number
End Sub

'Writes what waits in an open number's buffer to its file and empties the buffer, also when the write fails.
'Returns 0, or the VB6 error of the write (PlatformFileWrite).
Private Function WriteOut(ByVal Number As Long) As Long
  Dim Count As Long

  Count = Numbers(Number).PendingCount
  If (Count = 0) Then Exit Function
  Numbers(Number).PendingCount = 0
  WriteOut = PlatformFileWrite(Numbers(Number).Handle, VarPtr(Numbers(Number).Pending(0)), Count)
End Function

'Takes Count bytes at Address for an open number's file, as VB6 does (measured 2026-12-17): they wait in its
'buffer while they fit there (a full buffer waits too); else the buffer is filled up and written, and what is left
'is written at once when it is 512 bytes or more, else it waits. VB6 does this for each item and line end of a
'Print #; UBE for each statement's text (in pieces of 4096 characters, WriteText), so a file read by another
'program while this one writes it may hold a few bytes more than VB6's would. Returns 0, or the VB6 error of a
'write that failed (PlatformFileWrite): the bytes it was to write are lost.
Private Function BufferBytes(ByVal Number As Long, ByVal Address As LongPtr, ByVal Count As Long) As Long
  Dim Pending As Long
  Dim Room As Long

  Pending = Numbers(Number).PendingCount
  If ((Pending + Count) <= BUFFER_BYTES) Then
    Call PlatformCopy((VarPtr(Numbers(Number).Pending(0)) + Pending), Address, Count)
    Numbers(Number).PendingCount = (Pending + Count)
    Exit Function
  End If
  Room = (BUFFER_BYTES - Pending)
  Call PlatformCopy((VarPtr(Numbers(Number).Pending(0)) + Pending), Address, Room)
  Numbers(Number).PendingCount = 0
  BufferBytes = PlatformFileWrite(Numbers(Number).Handle, VarPtr(Numbers(Number).Pending(0)), BUFFER_BYTES)
  If (BufferBytes <> 0) Then Exit Function
  Address = (Address + Room)
  Count = (Count - Room)
  If (Count >= BUFFER_BYTES) Then
    BufferBytes = PlatformFileWrite(Numbers(Number).Handle, Address, Count)
  Else
    Call PlatformCopy(VarPtr(Numbers(Number).Pending(0)), Address, Count)
    Numbers(Number).PendingCount = Count
  End If
End Function

'Closes an open number and frees it, after writing what waits in its buffer. Returns 0, or the VB6 error of that
'write (the number is closed all the same). Under NumbersLock, where it is looked at again: a number another
'thread closed meanwhile is left alone. Nothing here raises an error.
Private Function CloseNumber(ByVal Number As Long) As Long
  'Resume Next: NumbersLock is always left and the number freed, also when its write fails (returned).
  On Error Resume Next
  LockEnter VarPtr(NumbersLock)
  If (Numbers(Number).Handle = 0) Then
    LockLeave VarPtr(NumbersLock)
    Exit Function
  End If
  CloseNumber = WriteOut(Number)
  Call PlatformFileClose(Numbers(Number).Handle)
  Numbers(Number).Handle = 0
  Numbers(Number).Mode = 0
  Numbers(Number).FullPath = ""
  Erase Numbers(Number).Ahead
  Erase Numbers(Number).Pending
  LockLeave VarPtr(NumbersLock)
End Function

'Tells whether Number is an open file's; when it is not, the Public procedures raise 52 (VB6: Bad file name or
'number). Every raise is in a Public procedure itself, so the program's statement gets it from the procedure it called
'(until 0.0.300 a raise went up one level only).
Private Function IsOpenNumber(ByVal Number As Long) As Boolean
  If ((Number < 1) Or (Number > LAST_NUMBER)) Then Exit Function
  IsOpenNumber = (Numbers(Number).Handle <> 0)
End Function

'Print #<Number>, <items>: Items holds codes, each followed by what it needs: 1 and a value (written as VB6
'writes it: a number with a space after it, and one before it when it is not negative; a Date its text and a
'space; True or False; Empty nothing; Null "Null"), 2 and a count (Spc), 3 and a column (Tab(n)), 4 alone (a
'comma, or Tab: the next zone of 14 columns), 5 alone (the line end). A file opened for Input raises 54 (VB6: Bad
'file mode). As VB6 does (measured 2026-12-17; owner, 2026-12-17: "Let's do that like VB6 does it."): the
'numbers of Spc and Tab are worked out first, and one that fails (text 13) fails the statement before anything
'is written; a value that cannot be written (an object without a default member 438, Nothing 91) fails it after
'the items before it are written, and those after it are not. Without memory (7) nothing is written: the text
'is written after the items are worked out, into the number's buffer (BufferBytes), which goes to the file when it
'is full, at Close, LOF, Flush and the program's end.
Public Sub FilePrint(ByVal Number As Long, ParamArray Items() As Variant)
  Dim Text As String
  Dim Part As String
  Dim Index As Long
  Dim Column As LongLong
  Dim Count As LongLong
  Dim Target As LongLong
  Dim Problem As Long
  Dim Failure As Long

  On Error GoTo Failed
  If Not IsOpenNumber(Number) Then Err.Raise 52
  If (Numbers(Number).Mode = 1) Then Err.Raise 54
  Index = LBound(Items)
  Do While (Index <= UBound(Items))
    Select Case Items(Index)
      Case 1
        Index = (Index + 1)
      Case 2, 3
        Index = (Index + 1)
        Count = Items(Index)
    End Select
    Index = (Index + 1)
  Loop
  Column = Numbers(Number).Column
  Index = LBound(Items)
  Do While (Index <= UBound(Items))
    Select Case Items(Index)
      Case 1
        Index = (Index + 1)
        Failure = PrintTextError(Items(Index), Part)
        If (Failure = 7) Then Err.Raise 7
        If (Failure <> 0) Then Exit Do
        Text = Text & Part
        Column = (Column + Len(Part))
      Case 2
        Index = (Index + 1)
        Count = Items(Index)
        If (Count > 0) Then
          Text = Text & Space$(Count)
          Column = (Column + Count)
        End If
      Case 3
        Index = (Index + 1)
        Target = Items(Index)
        If (Target < 1) Then Target = 1
        If (Column > Target) Then
          Text = Text & PlatformLineEnd()
          Column = 1
        End If
        If (Target > Column) Then
          Text = Text & Space$(Target - Column)
          Column = Target
        End If
      Case 4
        Target = ((((Column - 1) \ ZONE_WIDTH) + 1) * ZONE_WIDTH) + 1
        Text = Text & Space$(Target - Column)
        Column = Target
      Case 5
        Text = Text & PlatformLineEnd()
        Column = 1
    End Select
    Index = (Index + 1)
  Loop
  Problem = WriteText(Number, Text)
  If (Problem <> 0) Then Err.Raise Problem
  Numbers(Number).Column = Column
  If (Failure <> 0) Then Err.Raise Failure
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Puts the text Print # writes for Value in Part (PrintText) and returns 0, or the error making it failed with.
Private Function PrintTextError(ByRef Value As Variant, ByRef Part As String) As Long
  On Error GoTo Failing
  Part = PrintText(Value)
  Exit Function
Failing:
  PrintTextError = Err.Number
End Function

'Returns the text Print # writes for a value (FilePrint): an object's error as CStr gives it (Nothing 91, an
'object 438).
Private Function PrintText(ByRef Value As Variant) As String
  On Error GoTo Failed
  Select Case VarType(Value)
    Case 0
      PrintText = ""
    Case 1
      PrintText = "Null"
    Case 7
      PrintText = CStr(Value) & " "
    Case 2, 3, 4, 5, 6, 14, 17, 20, 128
      If (Value < 0) Then PrintText = CStr(Value) & " " Else PrintText = " " & CStr(Value) & " "
    Case Else
      PrintText = CStr(Value)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes Text to an open number's file as UTF-8 (a surrogate without its other half as U+FFFD, the replacement
'character), in pieces of at most 4096 characters, through its buffer (BufferBytes) as one write of VB6's: a text of
'more pieces than one overflows the buffer, which its first piece fills, and VB6 writes the rest of such a write at
'once, so the pieces after the first are written at once. Returns 0, or the VB6 error when writing failed
'(PlatformFileWrite).
Private Function WriteText(ByVal Number As Long, ByRef Text As String) As Long
  Dim Units(0 To 4096) As Integer
  Dim Bytes(0 To 16399) As Byte
  Dim Total As LongLong
  Dim Done As LongLong
  Dim Count As Long
  Dim Index As Long
  Dim Used As Long
  Dim Unit As Long
  Dim Following As Long
  Dim Code As Long
  Dim Problem As Long

  Total = Len(Text)
  Do While (Done < Total)
    Count = 4096
    If ((Total - Done) < Count) Then Count = (Total - Done)
    'One unit more when there is one, so a surrogate pair across the pieces' edge is seen whole.
    If ((Total - Done) > Count) Then
      Call PlatformCopy(VarPtr(Units(0)), (StrPtr(Text) + (Done * 2)), ((Count + 1) * 2))
    Else
      Call PlatformCopy(VarPtr(Units(0)), (StrPtr(Text) + (Done * 2)), (Count * 2))
      Units(Count) = 0
    End If
    Used = 0
    Index = 0
    Do While (Index < Count)
      Unit = (Units(Index) And &HFFFF&)
      Code = Unit
      If ((Unit >= &HD800&) And (Unit <= &HDBFF&)) Then
        Code = &HFFFD&
        Following = (Units(Index + 1) And &HFFFF&)
        If ((Following >= &HDC00&) And (Following <= &HDFFF&)) Then
          Code = (&H10000 + ((Unit - &HD800&) * 1024) + (Following - &HDC00&))
          Index = (Index + 1)
        End If
      ElseIf ((Unit >= &HDC00&) And (Unit <= &HDFFF&)) Then
        Code = &HFFFD&
      End If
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
      Index = (Index + 1)
    Loop
    If (Done = 0) Then
      Problem = BufferBytes(Number, VarPtr(Bytes(0)), Used)
    Else
      Problem = PlatformFileWrite(Numbers(Number).Handle, VarPtr(Bytes(0)), Used)
    End If
    If (Problem <> 0) Then
      WriteText = Problem
      Exit Function
    End If
    Numbers(Number).Written = (Numbers(Number).Written + Used)
    Done = (Done + Index)
  Loop
End Function

'Tells whether the file of a number just opened for Input is UTF-8 text: it starts with the UTF-8 mark (which
'is then skipped), or all of it is UTF-8 (strictly: no sequence too long for its character, no surrogate, nothing
'past U+10FFFF). Else it is in the PC's code page. The file is read through once and then from its start again.
Private Function IsUtf8File(ByVal Number As Long) As Boolean
  Dim Count As Long
  Dim Index As Long
  Dim Needed As Long
  Dim Value As Long
  Dim IsFirst As Boolean
  Dim Low As Long
  Dim High As Long

  IsFirst = True
  IsUtf8File = True
  Do
    Count = PlatformFileRead(Numbers(Number).Handle, VarPtr(Numbers(Number).Ahead(0)), AHEAD_BYTES)
    If (Count <= 0) Then Exit Do
    If IsFirst Then
      IsFirst = False
      If (Count >= 3) Then
        If ((Numbers(Number).Ahead(0) = &HEF) And (Numbers(Number).Ahead(1) = &HBB) And _
            (Numbers(Number).Ahead(2) = &HBF)) Then
          Call PlatformFileSeek(Numbers(Number).Handle, 3)
          Numbers(Number).Taken = 3
          Exit Function
        End If
      End If
    End If
    For Index = 0 To (Count - 1)
      Value = Numbers(Number).Ahead(Index)
      If (Needed > 0) Then
        'A continuation byte, from Low to High (narrower after E0, ED, F0 and F4).
        If ((Value < Low) Or (Value > High)) Then
          IsUtf8File = False
          Exit Do
        End If
        Needed = (Needed - 1)
        Low = &H80&
        High = &HBF&
      ElseIf (Value >= &H80&) Then
        Low = &H80&
        High = &HBF&
        If ((Value >= &HC2&) And (Value <= &HDF&)) Then
          Needed = 1
        ElseIf ((Value >= &HE0&) And (Value <= &HEF&)) Then
          Needed = 2
          If (Value = &HE0&) Then Low = &HA0&
          If (Value = &HED&) Then High = &H9F&
        ElseIf ((Value >= &HF0&) And (Value <= &HF4&)) Then
          Needed = 3
          If (Value = &HF0&) Then Low = &H90&
          If (Value = &HF4&) Then High = &H8F&
        Else
          IsUtf8File = False
          Exit Do
        End If
      End If
    Next Index
  Loop
  If (Needed > 0) Then IsUtf8File = False
  Call PlatformFileSeek(Numbers(Number).Handle, 0)
End Function

'Returns the next byte of an Input number's file, -1 at its end, or -2 when reading failed (for which the
'Public procedures raise 57, VB6's Device I/O error).
Private Function NextByte(ByVal Number As Long) As Long
  If (Numbers(Number).Place >= Numbers(Number).Count) Then
    If Numbers(Number).Ended Then
      NextByte = -1
      Exit Function
    End If
    Numbers(Number).Count = PlatformFileRead(Numbers(Number).Handle, VarPtr(Numbers(Number).Ahead(0)), AHEAD_BYTES)
    Numbers(Number).Place = 0
    If (Numbers(Number).Count < 0) Then
      Numbers(Number).Count = 0
      NextByte = -2
      Exit Function
    End If
    If (Numbers(Number).Count = 0) Then
      Numbers(Number).Ended = True
      NextByte = -1
      Exit Function
    End If
  End If
  NextByte = Numbers(Number).Ahead(Numbers(Number).Place)
  Numbers(Number).Place = (Numbers(Number).Place + 1)
  Numbers(Number).Taken = (Numbers(Number).Taken + 1)
End Function

'Returns the next byte of an Input number's file without taking it, or as NextByte -1 or -2.
Private Function PeekByte(ByVal Number As Long) As Long
  Dim Value As Long

  Value = NextByte(Number)
  If (Value >= 0) Then
    Numbers(Number).Place = (Numbers(Number).Place - 1)
    Numbers(Number).Taken = (Numbers(Number).Taken - 1)
  End If
  PeekByte = Value
End Function

'Line Input #<Number>, <Target> (the compiler stores what this gives in Target): the next line of an Input
'number's file, without its line end (CR LF, LF or CR; owner, 2026-12-15), as UTF-8 or the PC's code page
'(IsUtf8File); Ctrl-Z and NUL are characters as any other (owner, 2026-12-15). Past the end, error 62 (VB6:
'Input past end of file); another mode 54 (VB6: Bad file mode).
'Without memory: error 7 (Size is the array's size as it really is, so nothing is read past its end).
Public Function FileLineInput(ByVal Number As Long) As String
  Dim Bytes() As Byte
  Dim Used As Long
  Dim Value As Long
  Dim Size As Long

  If Not IsOpenNumber(Number) Then Err.Raise 52
  If (Numbers(Number).Mode <> 1) Then Err.Raise 54
  Value = NextByte(Number)
  If (Value = -2) Then Err.Raise 57
  If (Value < 0) Then Err.Raise 62
  ReDim Bytes(0 To 255) As Byte
  Size = -1
  Size = UBound(Bytes)
  If (Size <> 255) Then Err.Raise 7
  Do While (Value >= 0)
    If (Value = 13) Then
      If (PeekByte(Number) = 10) Then Call NextByte(Number)
      Exit Do
    End If
    If (Value = 10) Then Exit Do
    If (Used > Size) Then
      ReDim Preserve Bytes(0 To ((Size * 2) + 1)) As Byte
      Size = -1
      Size = UBound(Bytes)
      If (Size < Used) Then Err.Raise 7
    End If
    Bytes(Used) = Value
    Used = (Used + 1)
    Value = NextByte(Number)
  Loop
  If (Value = -2) Then Err.Raise 57
  If (Used > 0) Then
    FileLineInput = BytesToText(Numbers(Number).IsUtf8, Bytes, Used)
    'Used bytes are at least one character: "" is a text that could not be made.
    If (Len(FileLineInput) = 0) Then Err.Raise 7
  Else
    'An empty line: the empty text, not the null String (VB6, measured 2026-12-20, scratchpad b287 m5; T45 item 8).
    FileLineInput = ""
  End If
End Function

'Returns Used bytes (more than 0) of a line read from a file as text: UTF-8 (each byte of a broken sequence, and
'a sequence too long for its character, becomes U+FFFD) or, when IsUtf8 is False, the PC's code page; "" when
'it cannot be made (no memory; FileLineInput raises 7).
Private Function BytesToText(ByVal IsUtf8 As Boolean, ByRef Bytes() As Byte, ByVal Used As Long) As String
  'Resume Next: a String or array that could not be made (no memory) is seen by its length and gives "".
  On Error Resume Next
  Dim Units() As Integer
  Dim Count As Long
  Dim Index As Long
  Dim Value As Long
  Dim Code As Long
  Dim Needed As Long
  Dim Least As Long
  Dim Start As Long

  If Not IsUtf8 Then
    Count = PlatformFromAnsi(VarPtr(Bytes(0)), Used, 0, 0)
    If (Count <= 0) Then Exit Function
    BytesToText = String$(Count, 0)
    If (Len(BytesToText) <> Count) Then Exit Function
    Call PlatformFromAnsi(VarPtr(Bytes(0)), Used, StrPtr(BytesToText), Count)
    Exit Function
  End If
  ReDim Units(0 To Used) As Integer
  Count = -1
  Count = UBound(Units)
  If (Count <> Used) Then Exit Function
  Count = 0
  Do While (Index < Used)
    Start = Index
    Value = Bytes(Index)
    Index = (Index + 1)
    Needed = 0
    Least = 0
    If (Value < &H80&) Then
      Code = Value
    ElseIf ((Value >= &HC2&) And (Value <= &HDF&)) Then
      Code = (Value And &H1F&)
      Needed = 1
      Least = &H80&
    ElseIf ((Value >= &HE0&) And (Value <= &HEF&)) Then
      Code = (Value And &HF&)
      Needed = 2
      Least = &H800&
    ElseIf ((Value >= &HF0&) And (Value <= &HF4&)) Then
      Code = (Value And 7)
      Needed = 3
      Least = &H10000
    Else
      Code = &HFFFD&
    End If
    Do While (Needed > 0)
      If (Index >= Used) Then Exit Do
      If ((Bytes(Index) And &HC0&) <> &H80&) Then Exit Do
      Code = ((Code * 64) Or (Bytes(Index) And 63))
      Index = (Index + 1)
      Needed = (Needed - 1)
    Loop
    If (Needed > 0) Then
      'A broken sequence: its first byte gives U+FFFD and the bytes after it are read again.
      Code = &HFFFD&
      Index = (Start + 1)
    ElseIf ((Code < Least) Or ((Code >= &HD800&) And (Code <= &HDFFF&)) Or (Code > &H10FFFF)) Then
      Code = &HFFFD&
    End If
    If (Code >= &H10000) Then
      Code = (Code - &H10000)
      Units(Count) = ((&HD800& + (Code \ 1024)) - 65536)
      Units(Count + 1) = ((&HDC00& + (Code And 1023)) - 65536)
      Count = (Count + 2)
    ElseIf (Code >= 32768) Then
      Units(Count) = (Code - 65536)
      Count = (Count + 1)
    Else
      Units(Count) = Code
      Count = (Count + 1)
    End If
  Loop
  BytesToText = String$(Count, 0)
  If (Len(BytesToText) <> Count) Then Exit Function
  Call PlatformCopy(StrPtr(BytesToText), VarPtr(Units(0)), (Count * 2))
End Function

'EOF(<Number>): True when an Input number's file has nothing more to read.
Public Function EOF(ByVal Number As Long) As Boolean
  Dim Value As Long

  If Not IsOpenNumber(Number) Then Err.Raise 52
  If (Numbers(Number).Mode <> 1) Then
    EOF = True
    Exit Function
  End If
  Value = PeekByte(Number)
  If (Value = -2) Then Err.Raise 57
  EOF = (Value < 0)
End Function

'LOF(<Number>): the size of an open number's file in bytes, after what waits in its buffer is written, as VB6
'does (measured 2026-12-17); a write that fails raises its error.
Public Function LOF(ByVal Number As Long) As LongLong
  Dim Problem As Long

  If Not IsOpenNumber(Number) Then Err.Raise 52
  Problem = WriteOut(Number)
  If (Problem <> 0) Then Err.Raise Problem
  LOF = PlatformFileSize(Numbers(Number).Handle)
End Function

'Loc(<Number>), as VB6 gives it for sequential files (measured 2026-12-15): for an Input number the bytes read
'so far divided by 128, rounded up, and at least 1; for an Output or Append one the bytes written since it was
'opened divided by 128, rounded down.
Public Function Loc(ByVal Number As Long) As LongLong
  If Not IsOpenNumber(Number) Then Err.Raise 52
  If (Numbers(Number).Mode = 1) Then
    Loc = ((Numbers(Number).Taken + 127) \ 128)
    If (Loc < 1) Then Loc = 1
  Else
    Loc = (Numbers(Number).Written \ 128)
  End If
End Function

'FreeFile[(Range)]: the lowest free number, 1 to 255 (Range 0, or none) or 256 to 511 (any other Range, VB6,
'measured 2026-12-15); none free raises 67 (VB6: Too many files). A Range of text is 13, Null 94 (VB6, measured
'2026-12-17). It has no error handler, so when it succeeds it leaves Err as it was, as VB6 does; a Range that cannot
'be converted fails its conversion, and that error goes up from here, as in FileClose.
Public Function FreeFile(Optional ByVal Range As Variant) As Integer
  Dim First As Long
  Dim Last As Long
  Dim Number As Long
  Dim Which As Double
  Dim Other As Double

  First = 1
  Last = 255
  If Not IsMissing(Range) Then
    Which = 0
    Which = Range
    Other = 1
    Other = Range
    If (Which <> Other) Then Err.Raise Err.Number
    If (Which <> 0) Then
      First = 256
      Last = 511
    End If
  End If
  For Number = First To Last
    If (Numbers(Number).Handle = 0) Then
      FreeFile = Number
      Exit Function
    End If
  Next Number
  Err.Raise 67
End Function
