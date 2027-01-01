Attribute VB_Name = "Files"
' The open files of a program and their text (vb6-lang/13-files.md; compiler/DESIGN.md "Files"). The compiler calls the
' procedures named Files...; FileSystem has the functions a program calls. Records (Get, Put) are in FileRecords.
'
' Every number that was ever used has a block that stays (F_...); its lock is held while a statement works on the file, so the
' statements of several threads on one file come one after another, whole. Between Enter and Leave no code of the program runs
' (it could wait for the lock its own thread holds), and errors do not get out: the procedures there give an error number, and the
' statement raises it after Leave.
Option Explicit

Private Const F_LOCK As Long = 0
Private Const F_MODE As Long = 8            ' 0 closed, 1 Input, 2 Output, 4 Random, 8 Append, 32 Binary
Private Const F_ACCESS As Long = 12         ' 1 reads, 2 writes, 3 both
Private Const F_HANDLE As Long = 16
Private Const F_DEVICE As Long = 24         ' it has no positions
Private Const F_END As Long = 28            ' Random and Binary: a read came to the end of the file
Private Const F_RECLEN As Long = 32         ' Random: the length of a record; Binary 1; else the size of the buffer
Private Const F_POS As Long = 40            ' where the next record starts, or the first byte of the buffer, from 0
Private Const F_BUF As Long = 48            ' the buffer: bytes read that wait, or bytes that wait to be written
Private Const F_ROOM As Long = 56           ' its size
Private Const F_USED As Long = 64           ' how many bytes are in it
Private Const F_AT As Long = 72             ' how many of them have been read
Private Const F_COLUMN As Long = 80         ' Print: the characters on the line so far
Private Const F_WIDTH As Long = 88          ' Width #
Private Const F_HALF As Long = 96           ' the second half of a character that Input() gave the first half of
Private Const F_SKIPLF As Long = 100        ' a line of a device ended with CR: an LF that follows belongs to it
Private Const F_ERR As Long = 104           ' the error PeekChar met
Private Const F_LEN As Long = 108           ' the bytes of the character PeekChar gave
Private Const F_ID1 As Long = 112           ' which file it is (SysFileId); changed only under TableLock
Private Const F_ID2 As Long = 120
Private Const F_HASID As Long = 128
Private Const F_TEXT As Long = 136          ' room for the text being read, in units
Private Const F_TEXTROOM As Long = 144
Private Const F_LOCKS As Long = 152         ' the parts Lock has locked: pairs of position and length
Private Const F_LOCKCOUNT As Long = 160
Private Const F_LOCKROOM As Long = 168
Private Const F_AHEAD As Long = 176         ' how many bytes the next read may take at most; 0: as many as fit
Private Const F_SIZE As Long = 184

Private Const MAXLL As LongLong = 9223372036854775807^
Private Const WHOLE_FILE As LongLong = 9223372036854775000^     ' what Lock without a range locks
Private Const BUFFER_SIZE As LongLong = 8192

Private Const VT_EMPTY As Long = 0
Private Const VT_NULL As Long = 1
Private Const VT_DATE As Long = 7
Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_BOOLEAN As Long = 11
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_LONG128 As Long = 128
Private Const VT_BYTE As Long = 17
Private Const VT_ARRAY As Long = 8192

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

Private Type Boxes
    Item(0 To 15) As Box
End Type

Private Blocks(0 To 32767) As LongLong       ' the block of each number, or 0
Private Highest As Long                      ' the highest number that has one
Private DebugLock As LongLong                ' for Debug.Print: its column
Private DebugColumn As LongLong
Private TableLock As LongLong                ' for Blocks, Highest and F_ID1 to F_HASID; taken after a file's own lock
Private Ansi As LongLong                     ' 256 units: the characters of the ANSI code page (SysAnsiTable)

' ---------------------------------------------------------------- errors

' VB6's number for an error number of Windows (13-files.md "OS errors and VB errors").
Public Function OsError(ByVal Code As Long) As Long
    Select Case Code
    Case 0: OsError = 0
    Case 2: OsError = 53
    Case 3, 53: OsError = 76
    Case 4, 18, 82: OsError = 67
    Case 8, 14: OsError = 7
    Case 15: OsError = 68
    Case 17: OsError = 74
    Case 19, 32, 33: OsError = 70
    Case 21, 83: OsError = 71
    Case 29, 30, 31: OsError = 57
    Case 39, 112: OsError = 61
    Case 80, 183: OsError = 58
    Case 87, 123: OsError = 52
    Case Else: OsError = 75
    End Select
End Function

Private Sub Leave(ByVal F As LongLong)
    SysLockLeaveAt F + F_LOCK
End Sub

Public Sub FileLeave(ByVal F As LongLong)
    SysLockLeaveAt F + F_LOCK
End Sub

' The end of a statement: the file is free again, and the error is raised.
Public Sub FileDone(ByVal F As LongLong, ByVal Code As Long)
    SysLockLeaveAt F + F_LOCK
    If Code <> 0 Then RaiseNumber Code
End Sub

' ---------------------------------------------------------------- the table

' The block of the open file Number, locked for the caller. Modes: those the statement is for (else error 54), 0 any.
Public Function FileEnter(ByVal Number As Long, ByVal Modes As Long) As LongLong
    Dim f As LongLong
    If Number < 1 Or Number > 32767 Then RaiseNumber 52
    f = Blocks(Number)
    If f = 0 Then RaiseNumber 52
    SysLockEnterAt f + F_LOCK
#If LockCheck Then
    LockOuter
#End If
    If MemLong(f + F_MODE) = 0 Then FileDone f, 52
    If Modes <> 0 Then
        If (MemLong(f + F_MODE) And Modes) = 0 Then FileDone f, 54
    End If
    FileEnter = f
End Function

' The block of Number, made when there is none, locked.
Private Function BlockOf(ByVal Number As Long) As LongLong
    Dim f As LongLong, fresh As LongLong
    f = Blocks(Number)
    If f = 0 Then
        fresh = MemAlloc(F_SIZE)
        SysLockEnter TableLock
        f = Blocks(Number)
        If f = 0 Then
            f = fresh
            fresh = 0
            Blocks(Number) = f
            If Number > Highest Then Highest = Number
        End If
        SysLockLeave TableLock
        SysFree fresh
    End If
    SysLockEnterAt f + F_LOCK
#If LockCheck Then
    LockOuter
#End If
    BlockOf = f
End Function

' FreeFile: the lowest number that is free, in 1 to 255 or (Range not 0) in 256 to 32767.
Public Function FilesFree(ByVal Range As Long) As Long
    Dim n As Long, last As Long
    If Range = 0 Then n = 1: last = 255 Else n = 256: last = 32767
    Do While n <= last
        If Blocks(n) = 0 Then Exit Do
        If MemLong(Blocks(n) + F_MODE) = 0 Then Exit Do
        n = n + 1
    Loop
    If n > last Then RaiseNumber 67
    FilesFree = n
End Function

' Whether another number has the file open in a way that Mode does not go with: Input goes with Input, Random and Binary with
' each other. Called with TableLock held.
Private Function Clashes(ByVal Id1 As LongLong, ByVal Id2 As LongLong, ByVal Mode As Long) As Boolean
    Dim n As Long, f As LongLong, m As Long
    For n = 1 To Highest
        f = Blocks(n)
        If f <> 0 Then
            If MemLong(f + F_HASID) <> 0 Then
                If MemLongLong(f + F_ID2) = Id2 And MemLongLong(f + F_ID1) = Id1 Then
                    m = MemLong(f + F_MODE)
                    If Not ((m = 1 And Mode = 1) Or ((m And 36) <> 0 And (Mode And 36) <> 0)) Then Clashes = True: Exit Function
                End If
            End If
        End If
    Next
End Function

' Whether the program has the file Path open (Mode 1: in another way than For Input).
Public Function FileIsOpen(ByVal Path As String, ByVal Mode As Long) As Boolean
    Dim a As LongLong, b As LongLong
    If Highest = 0 Then Exit Function
    If Not SysPathId(Path, a, b) Then Exit Function
    SysLockEnter TableLock
    FileIsOpen = Clashes(a, b, Mode)
    SysLockLeave TableLock
End Function

' ---------------------------------------------------------------- Open

' Whether a path has a "*" or "?" (after the "\\?\" of a long one).
Public Function HasWildcard(Path As String) As Boolean
    If InStr(1, Path, "*") > 0 Then HasWildcard = True: Exit Function
    HasWildcard = (InStr(1, Path, "?") > 0 And Left$(Path, 4) <> "\\?\")
End Function

' Open. Mode as F_MODE; Access 0 when none was given; Deny 1 others may not read, 2 not write, 3 neither; RecLen -1: not given.
Public Sub FilesOpen(ByVal Path As String, ByVal Mode As Long, ByVal Access As Long, ByVal Deny As Long, ByVal Number As Long, _
    Optional ByVal RecLen As LongLong = -1)
    Dim f As LongLong, full As String, e As Long
    If Number < 1 Or Number > 32767 Then RaiseNumber 52
    If RecLen = 0 Or RecLen < -1 Then RaiseNumber 5
    If Path = "" Then RaiseNumber 75
    If HasWildcard(Path) Then RaiseNumber 52
    full = SysFullPath(Path)
    If full = "" Then RaiseNumber 76
    If Ansi = 0 Then AnsiStart
    f = BlockOf(Number)
    If MemLong(f + F_MODE) <> 0 Then e = 55 Else e = OpenIn(f, full, Mode, Access, Deny, RecLen)
    FileDone f, e
End Sub

' For the library itself, in a program with threads: opens Path under a number that is free and gives the number. (Between FreeFile and Open another thread could
' take it.) Access as in FilesOpen.
Public Function FilesOpenNext(ByVal Path As String, ByVal Mode As Long, ByVal Access As Long) As Long
    Dim n As Long, f As LongLong, full As String, e As Long
    If Path = "" Then RaiseNumber 75
    If HasWildcard(Path) Then RaiseNumber 52
    full = SysFullPath(Path)
    If full = "" Then RaiseNumber 76
    If Ansi = 0 Then AnsiStart
    Do
        n = FilesFree(1)
        f = BlockOf(n)
        If MemLong(f + F_MODE) = 0 Then Exit Do
        Leave f
    Loop
    e = OpenIn(f, full, Mode, Access, 0, -1)
    FileDone f, e
    FilesOpenNext = n
End Function

Private Sub AnsiStart()
    Dim t As LongLong
    t = MemAlloc(512)
    SysAnsiTable t
    ' (the first of several threads wins)
    If AtomicCompareExchange(Ansi, t, 0) <> 0 Then MemFree t
    FilesAtEnd = AddressOf FilesEnd
End Sub

Private Function OpenIn(ByVal F As LongLong, ByVal Path As String, ByVal Mode As Long, ByVal Access As Long, ByVal Deny As Long, _
    ByVal RecLen As LongLong) As Long
    Dim h As LongLong, device As Boolean, e As Long, a As Long, id1 As LongLong, id2 As LongLong, has As Boolean, size As LongLong
    Select Case Mode
    Case 1: a = 1
    Case 2, 8: a = 2
    Case Else: If Access = 0 Then a = 3 Else a = Access
    End Select
    e = SysFileOpen(Path, a, Deny, Mode <> 1, h, device)
    If e = 5 And (Mode And 36) <> 0 And Access = 0 Then
        ' one that may not be read and written: written, else read
        a = 2
        e = SysFileOpen(Path, a, Deny, True, h, device)
        If e = 5 Then a = 1: e = SysFileOpen(Path, a, Deny, True, h, device)
    End If
    If e = 32 Then
        ' (the program itself may be the other one)
        If FileIsOpen(Path, Mode) Then OpenIn = 55: Exit Function
    End If
    If e <> 0 Then OpenIn = OsError(e): Exit Function
    If Not device Then has = SysFileId(h, id1, id2)
    SysLockEnter TableLock
    If has Then
        If Clashes(id1, id2, Mode) Then e = 55
    End If
    If e = 0 Then
        MemLongLong(F + F_ID1) = id1
        MemLongLong(F + F_ID2) = id2
        MemLong(F + F_HASID) = -CLng(has)
        MemLong(F + F_MODE) = Mode
    End If
    SysLockLeave TableLock
    If e = 0 And Not device And (Mode = 2 Or Mode = 8) Then
        e = OsError(SysFileSize(h, size))
        If e = 0 And Mode = 2 And size > 0 Then size = 0: e = OsError(SysFileSetSize(h, 0))
    End If
    If e <> 0 Then
        Forget F
        a = SysFileClose(h)
        OpenIn = e
        Exit Function
    End If
    MemLong(F + F_ACCESS) = a
    MemLongLong(F + F_HANDLE) = h
    MemLong(F + F_DEVICE) = -CLng(device)
    If Mode = 32 Then
        RecLen = 1
    ElseIf RecLen = -1 Then
        If Mode = 4 Then RecLen = 128 Else RecLen = BUFFER_SIZE
    End If
    MemLongLong(F + F_RECLEN) = RecLen
    MemLongLong(F + F_POS) = size
End Function

' The file is no longer the one of its number.
Private Sub Forget(ByVal F As LongLong)
    SysLockEnter TableLock
    MemLong(F + F_HASID) = 0
    MemLong(F + F_MODE) = 0
    SysLockLeave TableLock
End Sub

' ---------------------------------------------------------------- Close, Reset, Flush

' Closes the file; ToDisk also makes the system write it to the disk.
Private Function CloseIn(ByVal F As LongLong, ByVal ToDisk As Boolean) As Long
    Dim h As LongLong
    h = MemLongLong(F + F_HANDLE)
    CloseIn = Flushed(F)
    If ToDisk And (MemLong(F + F_ACCESS) And 2) <> 0 Then SysFileSync h
    Forget F
    If SysFileClose(h) <> 0 And CloseIn = 0 Then CloseIn = 70
    SysFree MemLongLong(F + F_BUF)
    SysFree MemLongLong(F + F_TEXT)
    SysFree MemLongLong(F + F_LOCKS)
    ' everything but the lock, ready for the next file
    MemZero F + 8, F_SIZE - 8
End Function

' Close #Number. One that is not open, and 0, are passed over.
Public Sub FilesClose(ByVal Number As Long)
    Dim f As LongLong, e As Long
    If Number < 0 Or Number > 32767 Then RaiseNumber 52
    f = Blocks(Number)
    If f = 0 Then Exit Sub
    SysLockEnterAt f + F_LOCK
#If LockCheck Then
    LockOuter
#End If
    If MemLong(f + F_MODE) <> 0 Then e = CloseIn(f, False)
    FileDone f, e
End Sub

' Close and Reset (ToDisk) of every file: all are closed, then the first error is raised.
Public Sub FilesCloseAll(Optional ByVal ToDisk As Boolean = False)
    Dim e As Long
    e = EveryFile(1 - CLng(ToDisk))
    If e <> 0 Then RaiseNumber e
End Sub

' What: 0 writes what waits, 1 closes, 2 closes and writes to the disk. The first error.
Private Function EveryFile(ByVal What As Long) As Long
    Dim n As Long, f As LongLong, e As Long
    For n = 1 To Highest
        f = Blocks(n)
        If f <> 0 And What = 0 Then
            ' (one that is read has nothing that waits, and another thread may hold it while it waits for a key)
            If (MemLong(f + F_MODE) And 10) = 0 Then f = 0
        End If
        If f <> 0 Then
            SysLockEnterAt f + F_LOCK
#If LockCheck Then
            LockOuter
#End If
            e = 0
            If MemLong(f + F_MODE) <> 0 Then
                If What = 0 Then e = Flushed(f) Else e = CloseIn(f, What = 2)
            End If
            Leave f
            If EveryFile = 0 Then EveryFile = e
        End If
    Next
End Function

' At the end of the program (Runtime.FilesAtEnd holds its address): writes what waits. The system closes the files. Called as a C
' function by ObjDefault, whose first argument is the thread's block.
Public Function FilesEnd(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim e As Long
    e = EveryFile(0)
End Function

' Flush #Number: as Close, but the file stays open. All: every file.
Public Sub FilesFlush(ByVal Number As Long)
    Dim f As LongLong, e As Long
    If Number < 0 Or Number > 32767 Then RaiseNumber 52
    f = Blocks(Number)
    If f = 0 Then Exit Sub
    SysLockEnterAt f + F_LOCK
#If LockCheck Then
    LockOuter
#End If
    If MemLong(f + F_MODE) <> 0 Then e = Flushed(f)
    FileDone f, e
End Sub

Public Sub FilesFlushAll()
    Dim e As Long
    e = EveryFile(0)
    If e <> 0 Then RaiseNumber e
End Sub

' ---------------------------------------------------------------- the buffer

' Position for the system: -1 for a device.
Private Function Place(ByVal F As LongLong, ByVal Position As LongLong) As LongLong
    If MemLong(F + F_DEVICE) <> 0 Then Place = -1 Else Place = Position
End Function

' Writes the bytes that wait. On an error they are dropped, so Close does not meet it again.
Private Function Flushed(ByVal F As LongLong) As Long
    Dim n As LongLong, done As LongLong, h As LongLong, e As Long
    If (MemLong(F + F_MODE) And 10) = 0 Then Exit Function
    n = MemLongLong(F + F_USED)
    If n = 0 Then Exit Function
    h = MemLongLong(F + F_HANDLE)
    If SysFileBlocked(h, MemLongLong(F + F_POS), n) Then
        e = 33
    Else
        e = SysFileWrite(h, Place(F, MemLongLong(F + F_POS)), MemLongLong(F + F_BUF), n, done)
    End If
    MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + done
    MemLongLong(F + F_USED) = 0
    Flushed = OsError(e)
End Function

' Makes the buffer at its first use: at least 64 bytes, whatever Len= says.
Private Function BufferMade(ByVal F As LongLong) As Boolean
    Dim n As LongLong
    BufferMade = True
    If MemLongLong(F + F_BUF) <> 0 Then Exit Function
    n = MemLongLong(F + F_RECLEN)
    If MemLong(F + F_MODE) = 32 Then n = BUFFER_SIZE
    If n < 64 Then n = 64
    MemLongLong(F + F_BUF) = SysAlloc(n)
    MemLongLong(F + F_ROOM) = n
    BufferMade = (MemLongLong(F + F_BUF) <> 0)
End Function

' Writes the Units units at S as UTF-8 and counts the column.
Private Function PutUnits(ByVal F As LongLong, ByVal S As LongLong, ByVal Units As LongLong) As Long
    Dim i As LongLong, at As LongLong, limit As LongLong, buf As LongLong, u As Long, v As Long, col As LongLong
    If Units <= 0 Then Exit Function
    If Not BufferMade(F) Then PutUnits = 7: Exit Function
    buf = MemLongLong(F + F_BUF)
    at = buf + MemLongLong(F + F_USED)
    limit = buf + MemLongLong(F + F_ROOM) - 4
    col = MemLongLong(F + F_COLUMN)
    Do While i < Units
        If at > limit Then
            MemLongLong(F + F_USED) = at - buf
            PutUnits = Flushed(F)
            If PutUnits <> 0 Then Exit Do
            at = buf
        End If
        u = MemInteger(S + i * 2) And &HFFFF&
        i = i + 1
        If u < 128 Then
            MemByte(at) = u
            at = at + 1
            ' (control characters take no column; a CR starts the line again)
            If u >= 32 Then col = col + 1 Else If u = 13 Then col = 0
        ElseIf u < 2048 Then
            MemByte(at) = 192 Or (u \ 64)
            MemByte(at + 1) = 128 Or (u And 63)
            at = at + 2
            col = col + 1
        Else
            v = 0
            If (u And &HFC00&) = &HD800& And i < Units Then
                v = MemInteger(S + i * 2) And &HFFFF&
                If (v And &HFC00&) <> &HDC00& Then v = 0
            End If
            If v <> 0 Then
                i = i + 1
                u = 65536 + (u - &HD800&) * 1024 + v - &HDC00&
                MemByte(at) = 240 Or (u \ 262144)
                MemByte(at + 1) = 128 Or ((u \ 4096) And 63)
                MemByte(at + 2) = 128 Or ((u \ 64) And 63)
                MemByte(at + 3) = 128 Or (u And 63)
                at = at + 4
            Else
                ' (half a character alone cannot be written)
                If u >= &HD800& And u <= &HDFFF& Then u = &HFFFD&
                MemByte(at) = 224 Or (u \ 4096)
                MemByte(at + 1) = 128 Or ((u \ 64) And 63)
                MemByte(at + 2) = 128 Or (u And 63)
                at = at + 3
            End If
            col = col + 1
        End If
    Loop
    MemLongLong(F + F_USED) = at - buf
    MemLongLong(F + F_COLUMN) = col
    If PutUnits = 0 And at - buf >= MemLongLong(F + F_RECLEN) Then PutUnits = Flushed(F)
End Function

Private Function PutSpaces(ByVal F As LongLong, ByVal Count As LongLong) As Long
    Dim s As LongLong, n As LongLong
    s = StrPtr("                                ")
    Do While Count > 0 And PutSpaces = 0
        If Count > 32 Then n = 32 Else n = Count
        PutSpaces = PutUnits(F, s, n)
        Count = Count - n
    Loop
End Function

Private Function PutLineEnd(ByVal F As LongLong) As Long
    PutLineEnd = PutUnits(F, StrPtr(vbCrLf), 2)
End Function

' ---------------------------------------------------------------- Print # and Write #

' Whether one of the Count values at Items (Variants, or references to variables) is an object, whose default member runs code.
Private Function AnyObject(ByVal Items As LongLong, ByVal Count As LongLong) As Boolean
    Dim k As LongLong, t As Box
    For k = 0 To Count - 1
        If MemInteger(VarSeen(MemLongLong(Items + k * 8), VarPtr(t))) = VT_OBJECT Then AnyObject = True: Exit Function
    Next
End Function

' The text of a value for Print: numbers with a blank before (or "-") and after them, dates with one after them. Copy: not
' the variable's own text. Slot is the item's: +0 the text (or the number of Spc and Tab), +8 the String to be freed, or 0, +16 the
' length in units, +24 whether it goes in quotes (PutQuoted).
Private Sub PrintText(ByVal V As LongLong, ByVal Copy As Boolean, ByVal Slot As LongLong)
    Dim t As Box, d As Box, s As LongLong, k As Long
    V = VarSeen(V, VarPtr(t))
    If MemInteger(V) = VT_OBJECT Then VarDefault V, VarPtr(d): V = VarPtr(d)
    k = MemInteger(V)
    Select Case k
    Case VT_STRING
        If V <> VarPtr(d) And Not Copy Then MemLongLong(Slot) = MemLongLong(V + 8): Exit Sub
        s = VarToStr(V, 0)
        If V = VarPtr(d) Then VarFree V
    Case VT_EMPTY: Exit Sub
    Case VT_NULL: MemLongLong(Slot) = StrPtr("Null"): Exit Sub
    Case VT_BOOLEAN, VT_ERROR: s = VarToStr(V, 1)
    Case VT_DATE: s = Joined(VarToStr(V, 0), StrPtr(" "))
    Case Is >= VT_ARRAY
        If V = VarPtr(d) Then VarFree V
        RaiseNumber 13
    Case Else: s = Joined(TakeAndFree(VarToStr(V, 0)), StrPtr(" "))
    End Select
    MemLongLong(Slot + 8) = s
    MemLongLong(Slot) = s
End Sub

' S and T joined; S is freed.
Private Function Joined(ByVal S As LongLong, ByVal T As LongLong) As LongLong
    On Error GoTo Failed
    Joined = StrConcat(S, T)
    StrFree S
    Exit Function
Failed:
    StrFree S
    RaisePending
End Function

' The number text S (freed) with a blank before it when it is not negative.
Private Function TakeAndFree(ByVal S As LongLong) As LongLong
    On Error GoTo Failed
    TakeAndFree = StrSpaced(S)
    StrFree S
    Exit Function
Failed:
    StrFree S
    RaisePending
End Function

' The text of a value for Write: dates, True, False, Null and errors between #; ".5". Slot and Copy
' as in PrintText.
Private Sub WriteText(ByVal V As LongLong, ByVal Copy As Boolean, ByVal Slot As LongLong)
    Dim t As Box, d As Box, k As Long, s As String, p As LongLong
    V = VarSeen(V, VarPtr(t))
    If MemInteger(V) = VT_OBJECT Then VarDefault V, VarPtr(d): V = VarPtr(d)
    k = MemInteger(V)
    If k = VT_EMPTY Then Exit Sub
    If k = VT_STRING Then
        MemLongLong(Slot + 24) = 1
        If V <> VarPtr(d) And Not Copy Then
            MemLongLong(Slot) = MemLongLong(V + 8)
            MemLongLong(Slot + 16) = StrLenB(MemLongLong(Slot)) \ 2
            Exit Sub
        End If
    End If
    On Error GoTo Failed
    Select Case k
    Case VT_NULL: MemLongLong(Slot) = StrPtr("#NULL#"): MemLongLong(Slot + 16) = 6: Exit Sub
    Case VT_BOOLEAN
        If MemInteger(V + 8) <> 0 Then MemLongLong(Slot) = StrPtr("#TRUE#"): MemLongLong(Slot + 16) = 6 Else MemLongLong(Slot) = StrPtr("#FALSE#"): MemLongLong(Slot + 16) = 7
        Exit Sub
    Case VT_ERROR: s = "#ERROR " & Mid$(StrTake(VarToStr(V, 1)), 7) & "#"
    Case VT_DATE
        s = StrTake(VarToStr(V, 0))
        ' (a time alone gets its day too)
        If Len(s) = 8 Then
            If s = "00:00:00" Then s = "1899-12-30" Else s = "1899-12-30 " & s
        End If
        s = "#" & s & "#"
    Case VT_STRING, VT_ARRAY + VT_BYTE
        MemLongLong(Slot + 24) = 1
        s = StrTake(VarToStr(V, 0))
    Case Else
        s = StrTake(VarToStr(V, 0))
        ' (0.5 is written .5)
        p = StrPtr(s)
        If StrLenB(p) >= 6 Then
            If MemInteger(p) = 48 And MemInteger(p + 2) = 46 Then
                MemLongLong(Slot) = p + 2
            ElseIf MemInteger(p) = 45 And MemInteger(p + 2) = 48 And MemInteger(p + 4) = 46 Then
                MemInteger(p + 2) = 45
                MemLongLong(Slot) = p + 2
            End If
        End If
    End Select
    VarFree VarPtr(d)
    ' the text moves out of S
    MemLongLong(Slot + 8) = StrPtr(s)
    MemLongLong(VarPtr(s)) = 0
    MemLongLong(Slot + 16) = StrLenB(MemLongLong(Slot + 8)) \ 2
    If MemLongLong(Slot) = 0 Then MemLongLong(Slot) = MemLongLong(Slot + 8) Else MemLongLong(Slot + 16) = MemLongLong(Slot + 16) - 1
    Exit Sub
Failed:
    VarFree VarPtr(d)
    RaisePending
End Sub

' Print # (and Write # when Quoted). Codes has a character for every part of the statement: v a value, s Spc, t Tab(n), z Tab
' alone or a comma of Print, "," the comma of Write, n the end of the line. Items has the addresses of the Count values of v, s and
' t. The texts are made first: an item that has none leaves the file as it was.
Public Sub FilesPrint(ByVal Number As Long, ByVal Codes As LongLong, ByVal Items As LongLong, ByVal Count As LongLong, ByVal Quoted As Long)
    Dim few(0 To 63) As LongLong, all As LongLong, k As LongLong, i As LongLong, n As LongLong, c As Long, f As LongLong, e As Long
    Dim p As LongLong
    If Count > 16 Then all = MemAlloc(Count * 32) Else all = VarPtr(few(0))
    On Error GoTo Failed
    n = StrLenB(Codes) \ 2
    MakePieces Codes, n, Items, Count, Quoted, all
    f = FileEnter(Number, 10)
    On Error GoTo 0
    k = 0
    For i = 0 To n - 1
        c = MemInteger(Codes + i * 2)
        p = all + k * 32
        Select Case c
        Case 118
            If MemLongLong(p + 24) <> 0 Then
                e = PutQuoted(f, MemLongLong(p), MemLongLong(p + 16))
            Else
                e = PrintPiece(f, MemLongLong(p), MemLongLong(p + 16), Quoted)
            End If
            k = k + 1
        Case 115: e = PrintSpc(f, MemLongLong(p)): k = k + 1
        Case 116: e = PrintTab(f, MemLongLong(p)): k = k + 1
        Case 122: e = PrintZone(f)
        Case 44: e = PutUnits(f, StrPtr(","), 1)
        Case 110: e = PutLineEnd(f)
        End Select
        If e <> 0 Then Exit For
    Next
    Leave f
    PiecesFree all, Count
    If e <> 0 Then RaiseNumber e
    Exit Sub
Failed:
    PiecesFree all, Count
    RaisePending
End Sub

' The texts of the Count values at Items, at All: for each its text or number, what is to be freed, the length of the text, whether
' it goes in quotes.
Private Sub MakePieces(ByVal Codes As LongLong, ByVal N As LongLong, ByVal Items As LongLong, ByVal Count As LongLong, _
    ByVal Quoted As Long, ByVal All As LongLong)
    Dim copy As Boolean, t As Box, p As LongLong, k As LongLong, i As LongLong, c As Long
    copy = AnyObject(Items, Count)
    For i = 0 To n - 1
        c = MemInteger(Codes + i * 2)
        p = All + k * 32
        If c = 118 Then
            If Quoted <> 0 Then
                WriteText MemLongLong(Items + k * 8), copy, p
            Else
                PrintText MemLongLong(Items + k * 8), copy, p
                MemLongLong(p + 16) = StrLenB(MemLongLong(p)) \ 2
            End If
            k = k + 1
        ElseIf c = 115 Or c = 116 Then
            MemLongLong(p) = VarToWhole(VarSeen(MemLongLong(Items + k * 8), VarPtr(t)), 64, 0)
            k = k + 1
        End If
    Next
End Sub

' Debug.Print of a debug build (the compiler's -debug): as Print # without a Width, to the system's debug output.
Public Sub DebugPrint(ByVal Codes As LongLong, ByVal Items As LongLong, ByVal Count As LongLong)
    Dim few(0 To 63) As LongLong, all As LongLong, k As LongLong, i As LongLong, n As LongLong, p As LongLong, col As LongLong
    Dim s As String, one As String, at As LongLong
    If Count > 16 Then all = MemAlloc(Count * 32) Else all = VarPtr(few(0))
    On Error GoTo Failed
    n = StrLenB(Codes) \ 2
    MakePieces Codes, n, Items, Count, 0, all
    SysLockEnter DebugLock
    On Error GoTo Locked
    col = DebugColumn
    For i = 0 To n - 1
        p = all + k * 32
        one = ""
        Select Case MemInteger(Codes + i * 2)
        Case 118
            one = StrTake(StrConcat(MemLongLong(p), 0))
            k = k + 1
        Case 115
            If MemLongLong(p) > 0 Then one = Space$(MemLongLong(p))
            k = k + 1
        Case 116
            at = MemLongLong(p)
            If at < 1 Then at = 1
            If col > at - 1 Then one = SysLineEnd(): col = 0
            one = one & Space$(at - 1 - col)
            k = k + 1
        Case 122: one = Space$(14 - col Mod 14)
        Case 110: one = SysLineEnd()
        End Select
        s = s & one
        at = InStrRev(one, vbLf)
        If InStrRev(one, vbCr) > at Then at = InStrRev(one, vbCr)
        If at > 0 Then col = Len(one) - at Else col = col + Len(one)
    Next
    DebugColumn = col
    If Not DebugShown(s) Then SysDebugText s
    SysLockLeave DebugLock
    PiecesFree all, Count
    Exit Sub
Locked:
    SysLockLeave DebugLock
Failed:
    PiecesFree all, Count
    RaisePending
End Sub

' A Debug.Assert that is False: into the debugger when one watches (True: go on), else what Stop does, with Where in the message.
Public Function DebugAssert(ByVal Where As LongLong) As Long
    Dim s As String
    s = "Assertion failed in " & StrTake(StrCopy(Where))
    If SysDebugBreak() Then DebugAssert = 1: Exit Function
#If Win32 Then
    SysDebugText s & vbCrLf         ' (on Linux the debug output is where the message goes too)
#End If
    ShowError s, s
End Function

' The items of a Print on an object (Canvas.PrintAll), at Few (64 places) or in memory of their own; ItemsFree gives them back.
Public Function ItemTexts(ByVal Codes As LongLong, ByVal Items As LongLong, ByVal Count As LongLong, ByVal Few As LongLong) As LongLong
    Dim all As LongLong
    all = Few
    If Count > 16 Then all = MemAlloc(Count * 32)
    On Error GoTo Failed
    MakePieces Codes, StrLenB(Codes) \ 2, Items, Count, 0, all
    ItemTexts = all
    Exit Function
Failed:
    PiecesFree all, Count
    RaisePending
End Function

Public Sub ItemsFree(ByVal All As LongLong, ByVal Count As LongLong)
    PiecesFree All, Count
End Sub

Private Sub PiecesFree(ByVal All As LongLong, ByVal Count As LongLong)
    Dim k As LongLong
    For k = 0 To Count - 1
        StrFree MemLongLong(All + k * 32 + 8)
    Next
    If Count > 16 Then MemFree All
End Sub

' A text: on a new line when the line would be longer than Width allows.
Private Function PrintPiece(ByVal F As LongLong, ByVal S As LongLong, ByVal N As LongLong, ByVal Quoted As Long) As Long
    Dim w As LongLong
    w = MemLongLong(F + F_WIDTH)
    If w > 0 And Quoted = 0 Then
        If MemLongLong(F + F_COLUMN) > 0 And MemLongLong(F + F_COLUMN) + N > w Then PrintPiece = PutLineEnd(F)
        If PrintPiece <> 0 Then Exit Function
    End If
    PrintPiece = PutUnits(F, S, N)
End Function

' The N units at S in quotes; a quote in them is written twice.
Private Function PutQuoted(ByVal F As LongLong, ByVal S As LongLong, ByVal N As LongLong) As Long
    Dim q As LongLong, i As LongLong, from As LongLong
    q = StrPtr("""")
    PutQuoted = PutUnits(F, q, 1)
    For i = 0 To N - 1
        If MemInteger(S + i * 2) = 34 Then
            ' up to and with this quote; the next piece starts with it again
            If PutQuoted = 0 Then PutQuoted = PutUnits(F, S + from * 2, i + 1 - from)
            from = i
        End If
    Next
    If PutQuoted = 0 Then PutQuoted = PutUnits(F, S + from * 2, N - from)
    If PutQuoted = 0 Then PutQuoted = PutUnits(F, q, 1)
End Function

' To the next zone of 14 columns; to a new line when it does not fit within Width.
Private Function PrintZone(ByVal F As LongLong) As Long
    Dim col As LongLong, w As LongLong, goal As LongLong
    col = MemLongLong(F + F_COLUMN)
    w = MemLongLong(F + F_WIDTH)
    goal = (col \ 14 + 1) * 14
    If w > 0 And goal + 14 > w Then PrintZone = PutLineEnd(F) Else PrintZone = PutSpaces(F, goal - col)
End Function

Private Function PrintSpc(ByVal F As LongLong, ByVal N As LongLong) As Long
    Dim col As LongLong, w As LongLong
    If N <= 0 Then Exit Function
    col = MemLongLong(F + F_COLUMN)
    w = MemLongLong(F + F_WIDTH)
    If w > 0 Then
        N = N Mod w
        If col + N > w Then
            PrintSpc = PutLineEnd(F)
            If PrintSpc <> 0 Then Exit Function
            N = col + N - w
        End If
    End If
    PrintSpc = PutSpaces(F, N)
End Function

Private Function PrintTab(ByVal F As LongLong, ByVal N As LongLong) As Long
    Dim col As LongLong, w As LongLong
    w = MemLongLong(F + F_WIDTH)
    If w > 0 And N > w Then N = N Mod w
    If N < 1 Then N = 1
    col = MemLongLong(F + F_COLUMN)
    If col > N - 1 Then
        PrintTab = PutLineEnd(F)
        If PrintTab <> 0 Then Exit Function
        col = 0
    End If
    PrintTab = PutSpaces(F, N - 1 - col)
End Function

' Width #Number, Columns.
Public Sub FilesWidth(ByVal Number As Long, ByVal Columns As LongLong)
    Dim f As LongLong
    f = FileEnter(Number, 0)
    If Columns < 0 Or Columns > 32767 Then FileDone f, 5
    MemLongLong(f + F_WIDTH) = Columns
    Leave f
End Sub

' ---------------------------------------------------------------- characters out of a file

' Reads more bytes behind those that wait. False: there are none (or F_ERR says why not).
Private Function MoreBytes(ByVal F As LongLong) As Boolean
    Dim rest As LongLong, buf As LongLong, at As LongLong, k As LongLong, n As LongLong, h As LongLong, e As Long
    If Not BufferMade(F) Then MemLong(F + F_ERR) = 7: Exit Function
    buf = MemLongLong(F + F_BUF)
    at = MemLongLong(F + F_AT)
    rest = MemLongLong(F + F_USED) - at
    If at > 0 Then
        For k = 0 To rest - 1
            MemByte(buf + k) = MemByte(buf + at + k)
        Next
        MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + at
        MemLongLong(F + F_AT) = 0
        MemLongLong(F + F_USED) = rest
    End If
    h = MemLongLong(F + F_HANDLE)
    n = MemLongLong(F + F_ROOM) - rest
    If MemLongLong(F + F_AHEAD) > 0 And MemLongLong(F + F_AHEAD) < n Then n = MemLongLong(F + F_AHEAD)
    MemLongLong(F + F_AHEAD) = 0
    at = MemLongLong(F + F_POS) + rest
    If SysFileBlocked(h, at, n) Then e = 33 Else e = SysFileRead(h, Place(F, at), buf + rest, n, k)
    If e <> 0 Then MemLong(F + F_ERR) = OsError(e): Exit Function
    MemLongLong(F + F_USED) = rest + k
    If k = 0 Then MemLong(F + F_END) = 1
    MoreBytes = (k > 0)
End Function

' At least Count bytes wait (Count is small), after more were read when needed.
Private Function Waits(ByVal F As LongLong, ByVal Count As LongLong) As Boolean
    Do While MemLongLong(F + F_USED) - MemLongLong(F + F_AT) < Count
        If Not MoreBytes(F) Then Exit Function
    Loop
    Waits = True
End Function

Private Function ByteAt(ByVal F As LongLong, ByVal K As LongLong) As Long
    ByteAt = MemByte(MemLongLong(F + F_BUF) + MemLongLong(F + F_AT) + K)
End Function

' The next character, which stays there (F_LEN is how many bytes it has): -1 at the end of the file or after an error (F_ERR).
' UTF-8, and a byte that is none as a character of the ANSI code page. A byte-order mark at the start of the file is passed over.
Private Function PeekChar(ByVal F As LongLong) As Long
    Dim b As Long, c As Long
    PeekChar = -1
    If MemLong(F + F_HALF) <> 0 Then
        PeekChar = MemLong(F + F_HALF)
        MemLong(F + F_LEN) = 0
        Exit Function
    End If
    If MemLongLong(F + F_AT) >= MemLongLong(F + F_USED) Then
        If Not MoreBytes(F) Then Exit Function
    End If
    b = ByteAt(F, 0)
    If MemLong(F + F_SKIPLF) <> 0 Then
        MemLong(F + F_SKIPLF) = 0
        If b = 10 Then
            MemLongLong(F + F_AT) = MemLongLong(F + F_AT) + 1
            PeekChar = PeekChar(F)
            Exit Function
        End If
    End If
    If b < 128 Then
        MemLong(F + F_LEN) = 1
        PeekChar = b
        Exit Function
    End If
    c = Utf8At(F, b)
    If c = &HFEFF& Then
        If MemLongLong(F + F_POS) + MemLongLong(F + F_AT) = 0 Then
            MemLongLong(F + F_AT) = 3
            PeekChar = PeekChar(F)
            Exit Function
        End If
    ElseIf c = 0 Then
        MemLong(F + F_LEN) = 1
        c = MemInteger(Ansi + b * 2) And &HFFFF&
        If c = &HFFFF& Then
            c = 0
            If Waits(F, 2) Then c = SysAnsiPair(b, ByteAt(F, 1))
            If c = 0 Then c = 63 Else MemLong(F + F_LEN) = 2
        End If
    End If
    PeekChar = c
End Function

' The character that starts with the byte B, 128 or more, when it is right UTF-8; else 0.
Private Function Utf8At(ByVal F As LongLong, ByVal B As Long) As Long
    Dim n As Long, k As Long, c As Long, u As Long
    If B < 194 Or B > 244 Then Exit Function
    If B < 224 Then
        n = 2: u = B And 31
    ElseIf B < 240 Then
        n = 3: u = B And 15
    Else
        n = 4: u = B And 7
    End If
    If Not Waits(F, n) Then
        ' (fewer bytes to the end of the file)
        Exit Function
    End If
    For k = 1 To n - 1
        c = ByteAt(F, k)
        If (c And 192) <> 128 Then Exit Function
        u = u * 64 + (c And 63)
    Next
    If n = 3 And (u < 2048 Or (u >= &HD800& And u <= &HDFFF&)) Then Exit Function
    If n = 4 And (u < 65536 Or u > &H10FFFF) Then Exit Function
    MemLong(F + F_LEN) = n
    Utf8At = u
End Function

' Goes past the character PeekChar gave.
Private Sub PassChar(ByVal F As LongLong)
    MemLong(F + F_HALF) = 0
    MemLongLong(F + F_AT) = MemLongLong(F + F_AT) + MemLong(F + F_LEN)
End Sub

' Goes past the line end that starts with the character C (13 or 10).
Private Sub PassLineEnd(ByVal F As LongLong, ByVal C As Long)
    PassChar F
    If C <> 13 Then Exit Sub
    ' (a device would wait for the next line here)
    If MemLong(F + F_DEVICE) <> 0 Then
        If MemLongLong(F + F_AT) >= MemLongLong(F + F_USED) Then MemLong(F + F_SKIPLF) = 1: Exit Sub
    End If
    If PeekChar(F) = 10 Then PassChar F
End Sub

' Room for Units units of text in F_TEXT, what is there stays.
Private Function TextRoom(ByVal F As LongLong, ByVal Units As LongLong) As Boolean
    Dim n As LongLong, p As LongLong
    TextRoom = True
    n = MemLongLong(F + F_TEXTROOM)
    If Units <= n Then Exit Function
    n = n * 2
    If n < Units Then n = Units
    If n < 256 Then n = 256
    p = SysAlloc(n * 2)
    If p = 0 Then MemLong(F + F_ERR) = 7: TextRoom = False: Exit Function
    If MemLongLong(F + F_TEXT) <> 0 Then MemCopy p, MemLongLong(F + F_TEXT), MemLongLong(F + F_TEXTROOM) * 2
    SysFree MemLongLong(F + F_TEXT)
    MemLongLong(F + F_TEXT) = p
    MemLongLong(F + F_TEXTROOM) = n
End Function

' Puts the character C behind the N units in F_TEXT.
Private Function AddChar(ByVal F As LongLong, ByRef N As LongLong, ByVal C As Long) As Boolean
    Dim p As LongLong
    If N + 2 > MemLongLong(F + F_TEXTROOM) Then
        If Not TextRoom(F, N + 2) Then Exit Function
    End If
    p = MemLongLong(F + F_TEXT) + N * 2
    If C >= 65536 Then
        C = C - 65536
        MemInteger(p) = &HD800& + C \ 1024 - 65536
        MemInteger(p + 2) = &HDC00& + (C And 1023) - 65536
        N = N + 2
    Else
        If C > 32767 Then MemInteger(p) = C - 65536 Else MemInteger(p) = C
        N = N + 1
    End If
    AddChar = True
End Function

' After a statement: in Binary mode the position is where the text ended, and the next statement reads from the file again.
Private Sub TextDone(ByVal F As LongLong)
    If MemLong(F + F_MODE) <> 32 Then Exit Sub
    MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + MemLongLong(F + F_AT)
    MemLongLong(F + F_AT) = 0
    MemLongLong(F + F_USED) = 0
End Sub

' The N units in F_TEXT as a new String, and the end of the statement.
Private Function TextOut(ByVal F As LongLong, ByVal N As LongLong) As String
    Dim s As LongLong, e As Long
    TextDone F
    e = MemLong(F + F_ERR)
    MemLong(F + F_ERR) = 0
    If e <> 0 Then FileDone F, e
    On Error GoTo Failed
    s = StrAlloc(N * 2)
    On Error GoTo 0
    If N > 0 Then MemCopy s, MemLongLong(F + F_TEXT), N * 2
    Leave F
    TextOut = StrTake(s)
    Exit Function
Failed:
    Leave F
    RaisePending
End Function

' Line Input #: the text up to the next line end (CR LF, LF or CR), without it.
Public Function FilesLine(ByVal Number As Long) As String
    Dim f As LongLong, n As LongLong, p As LongLong, last As LongLong, t As LongLong, b As Long, c As Long
    f = FileEnter(Number, 33)
    c = PeekChar(f)
    If c < 0 And MemLong(f + F_ERR) = 0 Then TextDone f: FileDone f, 62
    Do While c >= 0
        If c = 13 Or c = 10 Then PassLineEnd f, c: Exit Do
        If c < 128 Then
            ' the ASCII characters that wait, at once
            p = MemLongLong(f + F_BUF) + MemLongLong(f + F_AT)
            last = MemLongLong(f + F_BUF) + MemLongLong(f + F_USED)
            If Not TextRoom(f, n + last - p) Then Exit Do
            t = MemLongLong(f + F_TEXT) + n * 2
            Do While p < last
                b = MemByte(p)
                If b >= 128 Or b = 13 Or b = 10 Then Exit Do
                MemInteger(t) = b
                t = t + 2
                p = p + 1
            Loop
            n = (t - MemLongLong(f + F_TEXT)) \ 2
            MemLongLong(f + F_AT) = p - MemLongLong(f + F_BUF)
        Else
            If Not AddChar(f, n, c) Then Exit Do
            PassChar f
        End If
        c = PeekChar(f)
    Loop
    FilesLine = TextOut(f, n)
End Function

' Input(Count, #Number): Count characters. Fewer to the end: error 62, in Binary mode a shorter text.
Public Function FilesText(ByVal Number As Long, ByVal Count As LongLong) As String
    Dim f As LongLong, n As LongLong, c As Long
    If Count < 0 Then RaiseNumber 5
    f = FileEnter(Number, 33)
    Do While n < Count
        c = PeekChar(f)
        If c < 0 Then Exit Do
        If c >= 65536 And n + 1 = Count Then
            ' half a character: the other half is the next one
            If Not AddChar(f, n, c) Then Exit Do
            PassChar f
            MemLong(f + F_HALF) = &HDC00& + ((c - 65536) And 1023)
            n = n - 1
        Else
            If Not AddChar(f, n, c) Then Exit Do
            PassChar f
        End If
    Loop
    If n < Count And MemLong(f + F_MODE) = 1 And MemLong(f + F_ERR) = 0 Then FileDone f, 62
    FilesText = TextOut(f, n)
End Function

' InputB(Count, #Number): Count bytes, as they are in the file.
Public Function FilesBytes(ByVal Number As Long, ByVal Count As LongLong) As String
    Dim f As LongLong, n As LongLong, k As LongLong, s As LongLong
    If Count < 0 Then RaiseNumber 5
    f = FileEnter(Number, 33)
    MemLong(f + F_HALF) = 0
    Do While n < Count
        If MemLongLong(f + F_AT) >= MemLongLong(f + F_USED) Then
            If Not MoreBytes(f) Then Exit Do
        End If
        k = MemLongLong(f + F_USED) - MemLongLong(f + F_AT)
        If k > Count - n Then k = Count - n
        If Not TextRoom(f, (n + k + 1) \ 2) Then Exit Do
        MemCopy MemLongLong(f + F_TEXT) + n, MemLongLong(f + F_BUF) + MemLongLong(f + F_AT), k
        MemLongLong(f + F_AT) = MemLongLong(f + F_AT) + k
        n = n + k
    Loop
    If n < Count And MemLong(f + F_MODE) = 1 And MemLong(f + F_ERR) = 0 Then FileDone f, 62
    If (n And 1) = 0 Then FilesBytes = TextOut(f, n \ 2): Exit Function
    TextDone f
    k = MemLong(f + F_ERR)
    MemLong(f + F_ERR) = 0
    If k <> 0 Then FileDone f, k
    On Error GoTo Failed
    s = StrAlloc(n)
    On Error GoTo 0
    MemCopy s, MemLongLong(f + F_TEXT), n
    Leave f
    FilesBytes = StrTake(s)
    Exit Function
Failed:
    Leave f
    RaisePending
End Function

' ---------------------------------------------------------------- Input #

' Input #Number, the Count variables whose references (Variants with VT_BYREF; a String * n with its length at +16) are at Refs.
' The fields are read and converted while the file is locked, so that a record goes to one thread; then the variables get them.
' A field that fails ends it: the variables before it have their values, as in VB6.
Public Sub FilesInput(ByVal Number As Long, ByVal Refs As LongLong, ByVal Count As LongLong)
    Dim few As Boxes, all As LongLong, k As LongLong, got As LongLong, f As LongLong, e As Long, ref As LongLong
    Dim t As Long, w As Long
    f = FileEnter(Number, 33)
    all = VarPtr(few)
    If Count > 16 Then
        all = SysAlloc(Count * 24)
        If all = 0 Then FileDone f, 7
    End If
    Do While got < Count
        e = FieldRead(f, MemInteger(MemLongLong(Refs + got * 8)) And &H3FFF&, all + got * 24)
        If e <> 0 Then Exit Do
        got = got + 1
    Loop
    TextDone f
    Leave f
    On Error GoTo Failed
    For k = 0 To got - 1
        ref = MemLongLong(Refs + k * 8)
        t = MemInteger(ref) And &H3FFF&
        w = MemInteger(all + k * 24)
        ' (FieldRead gives a number the type of its variable)
        If (t = 3 Or t = 4) And w = t Then
            MemLong(MemLongLong(ref + 8)) = MemLong(all + k * 24 + 8)
        ElseIf (t = 5 Or t = 6 Or t = 7 Or t = 20) And w = t Then
            MemLongLong(MemLongLong(ref + 8)) = MemLongLong(all + k * 24 + 8)
        ElseIf (t = 2 Or t = VT_BOOLEAN) And w = t Then
            MemInteger(MemLongLong(ref + 8)) = MemInteger(all + k * 24 + 8)
        ElseIf t = VT_STRING And MemLongLong(ref + 16) <> 0 Then
            StrFixSet MemLongLong(ref + 8), MemLongLong(ref + 16), MemLongLong(all + k * 24 + 8), 0
        Else
            VarRefMove ref, all + k * 24
        End If
    Next
    On Error GoTo 0
    FieldsFree all, got, Count
    If e <> 0 Then RaiseNumber e
    Exit Sub
Failed:
    FieldsFree all, got, Count
    RaisePending
End Sub

Private Sub FieldsFree(ByVal All As LongLong, ByVal Got As LongLong, ByVal Count As LongLong)
    Dim k As LongLong
    For k = 0 To Got - 1
        VarFree All + k * 24
    Next
    If Count > 16 Then SysFree All
End Sub

' Reads the next field for a variable of type word T into the Variant Out; gives an error number.
Private Function FieldRead(ByVal F As LongLong, ByVal T As Long, ByVal Out As LongLong) As Long
    Dim c As Long, n As LongLong, v As Box, s As String, w As LongLong, k As Long, d As Double
    On Error GoTo Failed
    Do
        c = PeekChar(F)
        If c <> 32 And c <> 9 Then Exit Do
        PassChar F
    Loop
    If c < 0 Then
        FieldRead = MemLong(F + F_ERR)
        If FieldRead = 0 Then FieldRead = 62
        MemLong(F + F_ERR) = 0
        Exit Function
    End If
    If T <> VT_STRING And (c = 45 Or (c >= 48 And c <= 57)) Then
        If WholeField(F, w) Then
            k = 20
            If w >= -2147483648^ And w <= 2147483647 Then k = 3
            If w >= -32768 And w <= 32767 Then k = 2
            If T = 20 Or ((T = 3 Or T = 2) And k <= T) Or T = 5 Then
                ' straight into the variable's type
                MemLongLong(Out) = T
                If T = 5 Then d = w: MemLongLong(Out + 8) = MemLongLong(VarPtr(d)) Else MemLongLong(Out + 8) = w
                FieldEnd F
                Exit Function
            End If
            PutWhole VarPtr(v), w, k
        End If
    End If
    If k <> 0 Then
        ' (a whole number: done)
    ElseIf c = 34 And (T = VT_STRING Or T = VT_VARIANT) Then
        ReadQuoted F, n
        s = TextSoFar(F, n)
        SetText VarPtr(v), s
    ElseIf c = 35 And (T = VT_DATE Or T = VT_BOOLEAN Or T = VT_VARIANT) Then
        HashField F, T, VarPtr(v)
    ElseIf T = VT_STRING Then
        ReadPlain F, n, False
        s = TextSoFar(F, n)
        SetText VarPtr(v), s
    ElseIf T = VT_VARIANT Then
        ReadPlain F, n, True
        If n > 0 Then
            If Not NumberField(MemLongLong(F + F_TEXT), n, VarPtr(v)) Then
                ReadPlain F, n, False
                s = TextSoFar(F, n)
                SetText VarPtr(v), s
            End If
        End If
    Else
        ReadPlain F, n, True
        TypedField F, n, T, VarPtr(v)
    End If
    FieldEnd F
    FieldRead = MemLong(F + F_ERR)
    MemLong(F + F_ERR) = 0
    If FieldRead <> 0 Then VarFree VarPtr(v): Exit Function
    If T = VT_VARIANT Or T = VT_STRING Then
        VarMove Out, VarPtr(v)
    ElseIf T = VT_DECIMAL Then
        VarPut Out, T, 0, VarPtr(v)
        MemLongLong(Out) = MemLongLong(Out) Or VT_DECIMAL
    Else
        VarPut Out + 8, T, 0, VarPtr(v)
        MemLongLong(Out) = T
    End If
    VarFree VarPtr(v)
    Exit Function
Failed:
    FieldRead = ErrNumber()
    VarFree VarPtr(v)
    FieldEnd F
    MemLong(F + F_ERR) = 0
End Function

' A field that is a whole number of at most 18 digits and waits in the buffer with what follows it: most numbers are. Another one
' is left as it was.
Private Function WholeField(ByVal F As LongLong, ByRef W As LongLong) As Boolean
    Dim p As LongLong, last As LongLong, b As Long, start As LongLong, neg As Boolean, n As LongLong
    If MemLong(F + F_HALF) <> 0 Then Exit Function
    p = MemLongLong(F + F_BUF) + MemLongLong(F + F_AT)
    last = MemLongLong(F + F_BUF) + MemLongLong(F + F_USED)
    If MemByte(p) = 45 Then neg = True: p = p + 1
    start = p
    Do While p < last
        b = MemByte(p)
        If b < 48 Or b > 57 Then Exit Do
        If p - start >= 18 Then Exit Function
        n = n * 10 + b - 48
        p = p + 1
    Loop
    If p = last Or p = start Then Exit Function
    If b <> 44 And b <> 13 And b <> 10 And b <> 32 And b <> 9 Then Exit Function
    If neg Then W = -n Else W = n
    MemLongLong(F + F_AT) = p - MemLongLong(F + F_BUF)
    WholeField = True
End Function

' V (which holds nothing) becomes the text S.
Private Sub SetText(ByVal V As LongLong, ByRef S As String)
    MemLongLong(V) = VT_STRING
    MemLongLong(V + 8) = StrPtr(S)
    MemLongLong(VarPtr(S)) = 0
End Sub

Private Function TextSoFar(ByVal F As LongLong, ByVal N As LongLong) As String
    Dim s As LongLong
    s = StrAlloc(N * 2)
    If N > 0 Then MemCopy s, MemLongLong(F + F_TEXT), N * 2
    TextSoFar = StrTake(s)
End Function

' Adds the ASCII characters that wait in the buffer to the text, up to one that a field may end with: a quote (Stops 0), a comma or
' a line end (1), these or a blank (2).
Private Sub AddRun(ByVal F As LongLong, ByRef N As LongLong, ByVal Stops As Long)
    Dim p As LongLong, last As LongLong, t As LongLong, b As Long
    If MemLong(F + F_HALF) <> 0 Or MemLong(F + F_SKIPLF) <> 0 Then Exit Sub
    p = MemLongLong(F + F_BUF) + MemLongLong(F + F_AT)
    last = MemLongLong(F + F_BUF) + MemLongLong(F + F_USED)
    ' (a field is short: no more than the room there is)
    If last - p > MemLongLong(F + F_TEXTROOM) - N Then
        If Not TextRoom(F, N + 256) Then Exit Sub
        If last - p > MemLongLong(F + F_TEXTROOM) - N Then last = p + MemLongLong(F + F_TEXTROOM) - N
    End If
    t = MemLongLong(F + F_TEXT) + N * 2
    Do While p < last
        b = MemByte(p)
        If b >= 128 Then Exit Do
        If Stops = 0 Then
            If b = 34 Then Exit Do
        ElseIf b = 44 Or b = 13 Or b = 10 Then
            Exit Do
        ElseIf Stops = 2 And (b = 32 Or b = 9) Then
            Exit Do
        End If
        MemInteger(t) = b
        t = t + 2
        p = p + 1
    Loop
    N = (t - MemLongLong(F + F_TEXT)) \ 2
    MemLongLong(F + F_AT) = p - MemLongLong(F + F_BUF)
End Sub

' The text between quotes; a quote that stands there twice is one of the text.
Private Sub ReadQuoted(ByVal F As LongLong, ByRef N As LongLong)
    Dim c As Long
    PassChar F
    Do
        AddRun F, N, 0
        c = PeekChar(F)
        If c < 0 Then Exit Sub
        PassChar F
        If c = 34 Then
            If PeekChar(F) <> 34 Then Exit Sub
            PassChar F
        End If
        If Not AddChar(F, N, c) Then Exit Sub
    Loop
End Sub

' More text behind the N units there: up to a comma or the end of the line, with Word also up to a blank. Without the blanks at its
' end.
Private Sub ReadPlain(ByVal F As LongLong, ByRef N As LongLong, ByVal Word As Boolean)
    Dim c As Long, u As Long
    Do
        AddRun F, N, 1 - CLng(Word)
        c = PeekChar(F)
        If c < 0 Or c = 44 Or c = 13 Or c = 10 Then Exit Do
        If Word And (c = 32 Or c = 9) Then Exit Do
        If Not AddChar(F, N, c) Then Exit Do
        PassChar F
    Loop
    Do While N > 0
        u = MemInteger(MemLongLong(F + F_TEXT) + N * 2 - 2)
        If u <> 32 And u <> 9 Then Exit Do
        N = N - 1
    Loop
End Sub

' After a field: blanks, then one comma or line end.
Private Sub FieldEnd(ByVal F As LongLong)
    Dim c As Long
    Do
        c = PeekChar(F)
        If c <> 32 And c <> 9 Then Exit Do
        PassChar F
    Loop
    If c = 44 Then
        PassChar F
    ElseIf c = 13 Or c = 10 Then
        PassLineEnd F, c
    End If
End Sub

' A field that starts with #: #TRUE#, #FALSE#, #NULL#, #ERROR n# or a date. Another text stays one in a Variant.
Private Sub HashField(ByVal F As LongLong, ByVal T As Long, ByVal V As LongLong)
    Dim c As Long, n As LongLong, s As String, closed As Boolean, day As LongLong, secs As LongLong, k As Long
    PassChar F
    Do
        c = PeekChar(F)
        If c < 0 Or c = 44 Or c = 13 Or c = 10 Then Exit Do
        PassChar F
        If c = 35 Then closed = True: Exit Do
        If Not AddChar(F, n, c) Then Exit Do
    Loop
    s = TextSoFar(F, n)
    If closed Then
        If s = "TRUE" Or s = "FALSE" Then
            k = VT_BOOLEAN
            MemLongLong(V + 8) = CLng(s = "TRUE") And 65535
        ElseIf s = "NULL" Then
            k = VT_NULL
        ElseIf Left$(s, 6) = "ERROR " Then
            If NumberField(StrPtr(s) + 12, n - 6, V) Then
                day = -1
                If MemInteger(V) = 2 Or MemInteger(V) = 3 Then day = VarToWhole(V, 32, 0)
                MemLongLong(V) = 0
                MemLongLong(V + 8) = 0
                If day >= 0 And day <= 65535 Then VarError V, day: k = VT_ERROR
            End If
        ElseIf DateField(s, day, secs) Then
            PutDate V, DateMake(day, secs)
            k = VT_DATE
        End If
    End If
    If T <> VT_VARIANT Then
        If k <> T Then RaiseNumber 13
    ElseIf k = 0 Then
        s = "#" & s
        If closed Then s = s & "#" Else s = RTrim$(s)
        SetText V, s
        Exit Sub
    End If
    If k <> VT_ERROR And k <> VT_DATE Then MemLongLong(V) = k
End Sub

' A date as Write # writes it, or as a literal of a program: month/day/year, a time with AM or PM.
Private Function DateField(ByVal S As String, ByRef Day As LongLong, ByRef Secs As LongLong) As Boolean
    Dim i As LongLong, j As LongLong, k As LongLong, late As Long, d As String, h As LongLong
    If DateRead(StrPtr(S), Day, Secs) Then DateField = True: Exit Function
    S = UCase$(Trim$(S))
    If Right$(S, 2) = "AM" Then late = 1
    If Right$(S, 2) = "PM" Then late = 2
    If late > 0 Then S = RTrim$(Left$(S, Len(S) - 2))
    i = InStr(1, S, "/")
    If i > 0 Then
        j = InStr(i + 1, S, "/")
        If j = 0 Then Exit Function
        k = InStr(j, S, " ")
        If k = 0 Then k = Len(S) + 1
        d = Mid$(S, j + 1, k - j - 1) & "-" & Left$(S, i - 1) & "-" & Mid$(S, i + 1, j - i - 1)
        S = LTrim$(Mid$(S, k))
        If S = "" Then DateField = (late = 0 And DateRead(StrPtr(d), Day, Secs)): Exit Function
    End If
    If late > 0 And InStr(1, S, ":") = 0 Then S = S & ":00"
    If d <> "" Then S = d & " " & S
    If Not DateRead(StrPtr(S), Day, Secs) Then Exit Function
    If late > 0 Then
        h = Secs \ 3600
        If h < 1 Or h > 12 Then Exit Function
        If h = 12 Then Secs = Secs - 43200
        If late = 2 Then Secs = Secs + 43200
    End If
    DateField = True
End Function

' The field of N units for a number, a Boolean or a Date.
Private Sub TypedField(ByVal F As LongLong, ByVal N As LongLong, ByVal T As Long, ByVal V As LongLong)
    Dim s As String, k As Long, day As LongLong, secs As LongLong, d As Double
    If N = 0 Then PutWhole V, 0, 2: Exit Sub
    If NumberField(MemLongLong(F + F_TEXT), N, V) Then
        ' (a number that a Currency, a Decimal or a Long128 can keep whole is read again as one)
        If MemInteger(V) <> 5 Or (T <> 6 And T <> VT_DECIMAL And T <> VT_LONG128) Then Exit Sub
        s = TextSoFar(F, N)
        If Right$(s, 1) = "#" Then Exit Sub
        SetText V, s
        Exit Sub
    End If
    ' (a date may have a blank before its time)
    If T = VT_DATE Then ReadPlain F, N, False
    s = TextSoFar(F, N)
    If T = VT_BOOLEAN Then
        k = BooleanWord(StrPtr(s))
        If k <> 0 Then PutWhole V, 2 - k, 2: Exit Sub
    ElseIf T = VT_DATE Then
        If DateRead(StrPtr(s), day, secs) Then PutDate V, DateMake(day, secs): Exit Sub
    End If
    ' what number it starts with, as Val
    MemLongLong(VarPtr(d)) = StrVal(StrPtr(s))
    PutDouble V, d
End Sub

' Whether the N units at S are a number from the first to the last, as a program writes one; it goes to the Variant V. A whole
' number is an Integer, a Long or a LongLong, the first that holds it, one with a point or an exponent a Double; a type character
' decides it.
Private Function NumberField(ByVal S As LongLong, ByVal N As LongLong, ByVal V As LongLong) As Boolean
    Dim i As LongLong, u As Long, digs(0 To 127) As Byte, at As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean
    Dim seen As Boolean, point As Boolean, used As Long, w As LongLong, last As LongLong, k As LongLong, d As Double, b As Long
    u = MemInteger(S)
    ' (most texts end here)
    If (u < 48 Or u > 57) And u <> 43 And u <> 45 And u <> 46 And u <> 38 Then Exit Function
    If N > 127 Then Exit Function
    last = MemInteger(S + N * 2 - 2)
    If u = 38 Then
        i = 1
        w = HexOctRead(S, N, i, used)
        If used < 0 Or used > 64 Then Exit Function
        b = 3
        If i = N Then
            If used <= 16 Then
                If w >= 32768 Then w = w - 65536
                b = 2
            ElseIf used <= 32 Then
                If w >= 2147483648^ Then w = w - 4294967296^
            Else
                b = 20
            End If
        ElseIf i = N - 1 And last = 38 And used <= 32 Then
            If w >= 2147483648^ Then w = w - 4294967296^
        ElseIf i = N - 1 And last = 37 And used <= 16 Then
            If w >= 32768 Then w = w - 65536
            b = 2
        ElseIf i = N - 1 And last = 94 Then
            b = 20
        Else
            Exit Function
        End If
        PutWhole V, w, b
        NumberField = True
        Exit Function
    End If
    at = VarPtr(digs(0))
    If u = 45 Or u = 43 Then neg = (u = 45): i = 1
    Do While i < N
        u = MemInteger(S + i * 2)
        If u >= 48 And u <= 57 Then
            seen = True
            If cnt > 0 Or u <> 48 Then MemByte(at + cnt) = u - 48: cnt = cnt + 1
            If point Then pwr = pwr - 1
        ElseIf u = 46 And Not point Then
            point = True
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    If Not seen Then Exit Function
    k = i
    i = NumExponent(S, i, N, pwr)
    If i < N - 1 Then Exit Function
    If k = N And Not point And cnt <= 19 Then
        ' summed as a negative number
        For k = 0 To cnt - 1
            b = MemByte(at + k)
            If w < (-MAXLL - 1 + b) \ 10 Then cnt = 99: Exit For
            w = w * 10 - b
        Next
        If w = -MAXLL - 1 And Not neg Then cnt = 99
        If cnt < 99 Then
            If Not neg Then w = -w
            b = 20
            If w >= -2147483648^ And w <= 2147483647 Then b = 3
            If w >= -32768 And w <= 32767 Then b = 2
            PutWhole V, w, b
            NumberField = True
            Exit Function
        End If
        cnt = 19                                   ' (too large: only 19 digits can be)
    End If
    NumTrim at, cnt, pwr
    b = 5
    If i = N - 1 Then
        Select Case last
        Case 37: b = 2: k = SuffixCheck(at, cnt, pwr, neg, 0, 32767)
        Case 38: b = 3: k = SuffixCheck(at, cnt, pwr, neg, 0, 2147483647)
        Case 94: b = 20: k = SuffixCheck(at, cnt, pwr, neg, 0, MAXLL)
        Case 64: b = 6: k = SuffixCheck(at, cnt, pwr, neg, 4, MAXLL)
        Case 33: b = 4: k = 0
        Case 35: k = 0
        Case Else: Exit Function
        End Select
        If k <> 0 Then Exit Function
    End If
    If b = 4 Or b = 5 Then
        w = DigitsToDouble(at, cnt, pwr, b = 4)
        If w < 0 Then Exit Function
        MemLongLong(VarPtr(d)) = w
        If neg Then d = -d
        If b = 4 Then PutSingle V, d Else PutDouble V, d
    Else
        If b = 6 Then pwr = pwr + 4
        w = 0
        For k = 0 To cnt + pwr - 1
            If k < cnt Then w = w * 10 - MemByte(at + k) Else w = w * 10
        Next
        If Not neg Then w = -w
        If b = 6 Then PutCurrency V, w Else PutWhole V, w, b
    End If
    NumberField = True
End Function

' ---------------------------------------------------------------- where a file is

' EOF.
Public Function FilesEof(ByVal Number As Long) As Boolean
    Dim f As LongLong, e As Long
    f = FileEnter(Number, 0)
    Select Case MemLong(f + F_MODE)
    Case 1
        FilesEof = (PeekChar(f) < 0)
        e = MemLong(f + F_ERR)
        MemLong(f + F_ERR) = 0
    Case 2, 8: FilesEof = True
    Case Else: FilesEof = (MemLong(f + F_END) <> 0)
    End Select
    FileDone f, e
End Function

' LOF: what waits is written first.
Public Function FilesLof(ByVal Number As Long) As LongLong
    Dim f As LongLong, e As Long
    f = FileEnter(Number, 0)
    If MemLong(f + F_DEVICE) = 0 Then
        e = Flushed(f)
        If e = 0 Then e = OsError(SysFileSize(MemLongLong(f + F_HANDLE), FilesLof))
    End If
    FileDone f, e
End Function

' The place of the next byte to be read or written, from 0.
Private Function PlaceNow(ByVal F As LongLong) As LongLong
    PlaceNow = MemLongLong(F + F_POS)
    If MemLong(F + F_MODE) = 1 Then PlaceNow = PlaceNow + MemLongLong(F + F_AT) Else PlaceNow = PlaceNow + MemLongLong(F + F_USED)
End Function

' Loc: the last record or byte; for text the 128 byte pieces, begun ones when it is read and whole ones when it is written.
Public Function FilesLoc(ByVal Number As Long) As LongLong
    Dim f As LongLong, n As LongLong
    f = FileEnter(Number, 0)
    n = PlaceNow(f)
    Select Case MemLong(f + F_MODE)
    Case 1
        n = (n + 127) \ 128
        If n = 0 Then n = 1
    Case 2, 8: n = n \ 128
    Case Else: n = n \ MemLongLong(f + F_RECLEN)
    End Select
    FilesLoc = n
    Leave f
End Function

' Seek: the next record or byte, from 1.
Public Function FilesSeek(ByVal Number As Long) As LongLong
    Dim f As LongLong
    f = FileEnter(Number, 0)
    FilesSeek = PlaceNow(f)
    If MemLong(f + F_MODE) = 4 Then FilesSeek = FilesSeek \ MemLongLong(f + F_RECLEN)
    FilesSeek = FilesSeek + 1
    Leave f
End Function

' Seek #Number, Position.
Public Sub FilesSeekTo(ByVal Number As Long, ByVal Position As LongLong)
    Dim f As LongLong, e As Long
    f = FileEnter(Number, 0)
    e = MovedTo(f, Position)
    FileDone f, e
End Sub

' The next record (Random) or byte is number Position.
Private Function MovedTo(ByVal F As LongLong, ByVal Position As LongLong) As Long
    Dim size As LongLong
    size = 1
    If MemLong(F + F_MODE) = 4 Then size = MemLongLong(F + F_RECLEN)
    If Position < 1 Or Position > MAXLL \ size Then MovedTo = 63: Exit Function
    MovedTo = Flushed(F)
    MemLongLong(F + F_POS) = (Position - 1) * size
    MemLongLong(F + F_USED) = 0
    MemLongLong(F + F_AT) = 0
    MemLong(F + F_END) = 0
    MemLong(F + F_HALF) = 0
    MemLong(F + F_SKIPLF) = 0
End Function

' FileAttr: 1 the mode, 2 the system's handle (what waits is written first).
Public Function FilesAttr(ByVal Number As Long, ByVal What As Long) As LongLong
    Dim f As LongLong, e As Long
    If What <> 1 And What <> 2 Then RaiseNumber 5
    f = FileEnter(Number, 0)
    If What = 1 Then
        FilesAttr = MemLong(f + F_MODE)
    Else
        e = Flushed(f)
        FilesAttr = MemLongLong(f + F_HANDLE)
    End If
    FileDone f, e
End Function

' ---------------------------------------------------------------- Lock and Unlock

' Lock (Undo 0) or Unlock of the records or bytes First to Last; Whole 1: all of the file, as always for text; 2: only First. Another program that
' has a part of it is waited for, 9 seconds as in VB6.
Public Sub FilesLock(ByVal Number As Long, ByVal First As LongLong, ByVal Last As LongLong, ByVal Whole As Long, ByVal Undo As Long)
    Dim f As LongLong, e As Long, tries As Long, w As Long, size As LongLong, at As LongLong, n As LongLong, passed As Boolean
    If Whole = 2 Then Last = First: Whole = 0
    Do
        f = FileEnter(Number, 0)
        If Whole <> 0 Or (MemLong(f + F_MODE) And 36) = 0 Then
            at = 0
            n = WHOLE_FILE
        Else
            size = MemLongLong(f + F_RECLEN)
            If First < 1 Or Last < First Or Last > WHOLE_FILE \ size Then FileDone f, 63
            at = (First - 1) * size
            n = (Last - First + 1) * size
        End If
        If Undo <> 0 Then
            e = 33
            If LockListed(f, at, n, True) Then e = SysFileUnlock(MemLongLong(f + F_HANDLE), at, n)
            FileDone f, OsError(e)
            Exit Sub
        End If
        If LockListed(f, at, n, False) Then FileDone f, 70
        e = SysFileLock(MemLongLong(f + F_HANDLE), at, n)
        If e = 0 Then
            If Not LockKept(f, at, n) Then
                e = SysFileUnlock(MemLongLong(f + F_HANDLE), at, n)
                e = 8
            End If
        End If
        Leave f
        If e <> 33 Or tries = 90 Then Exit Do
        tries = tries + 1
        passed = SysWaitWhile(VarPtr(w), 0, 100)
    Loop
    If e <> 0 Then RaiseNumber OsError(e)
End Sub

' Whether the program itself has locked a part of these bytes through this number; Remove: exactly these, and they leave the list.
Private Function LockListed(ByVal F As LongLong, ByVal At As LongLong, ByVal Length As LongLong, ByVal Remove As Boolean) As Boolean
    Dim k As LongLong, n As LongLong, p As LongLong
    n = MemLongLong(F + F_LOCKCOUNT)
    For k = 0 To n - 1
        p = MemLongLong(F + F_LOCKS) + k * 16
        If Remove Then
            If MemLongLong(p) = At And MemLongLong(p + 8) = Length Then
                MemLongLong(p) = MemLongLong(MemLongLong(F + F_LOCKS) + n * 16 - 16)
                MemLongLong(p + 8) = MemLongLong(MemLongLong(F + F_LOCKS) + n * 16 - 8)
                MemLongLong(F + F_LOCKCOUNT) = n - 1
                LockListed = True
                Exit Function
            End If
        ElseIf MemLongLong(p) < At + Length And At < MemLongLong(p) + MemLongLong(p + 8) Then
            LockListed = True
            Exit Function
        End If
    Next
End Function

Private Function LockKept(ByVal F As LongLong, ByVal At As LongLong, ByVal Length As LongLong) As Boolean
    Dim n As LongLong, p As LongLong
    n = MemLongLong(F + F_LOCKCOUNT)
    If n = MemLongLong(F + F_LOCKROOM) Then
        p = SysAlloc((n * 2 + 8) * 16)
        If p = 0 Then Exit Function
        If n > 0 Then MemCopy p, MemLongLong(F + F_LOCKS), n * 16
        SysFree MemLongLong(F + F_LOCKS)
        MemLongLong(F + F_LOCKS) = p
        MemLongLong(F + F_LOCKROOM) = n * 2 + 8
    End If
    p = MemLongLong(F + F_LOCKS) + n * 16
    MemLongLong(p) = At
    MemLongLong(p + 8) = Length
    MemLongLong(F + F_LOCKCOUNT) = n + 1
    LockKept = True
End Function

' ---------------------------------------------------------------- records, for FileRecords

' The start of a Get or Put (Given: with the number Record). A Get in a Random file reads the whole record; Ahead: how many bytes
' a Get in a Binary file reads at first.
Public Sub RecordStart(ByVal F As LongLong, ByVal Record As LongLong, ByVal Given As Long, ByVal Reads As Boolean, ByVal Ahead As LongLong)
    Dim e As Long, n As LongLong
    If Given <> 0 Then e = MovedTo(F, Record)
    If e <> 0 Then RaiseNumber e
    MemLong(F + F_HALF) = 0
    MemLongLong(F + F_AT) = 0
    MemLongLong(F + F_USED) = 0
    If Not Reads Then Exit Sub
    MemLongLong(F + F_AHEAD) = Ahead
    If MemLong(F + F_MODE) <> 4 Then Exit Sub
    If Not BufferMade(F) Then RaiseNumber 7
    n = MemLongLong(F + F_RECLEN)
    MemLongLong(F + F_USED) = n
    e = ReadAt(F, MemLongLong(F + F_POS), MemLongLong(F + F_BUF), n)
    If e <> 0 Then RaiseNumber e
End Sub

Public Function RecordIsRandom(ByVal F As LongLong) As Boolean
    RecordIsRandom = (MemLong(F + F_MODE) = 4)
End Function

' Reads Bytes bytes from Position on; zeros where the file has ended.
Private Function ReadAt(ByVal F As LongLong, ByVal Position As LongLong, ByVal Address As LongLong, ByVal Bytes As LongLong) As Long
    Dim done As LongLong, h As LongLong, e As Long
    h = MemLongLong(F + F_HANDLE)
    If SysFileBlocked(h, Position, Bytes) Then e = 33 Else e = SysFileRead(h, Place(F, Position), Address, Bytes, done)
    If done < Bytes And e = 0 Then
        MemZero Address + done, Bytes - done
        MemLong(F + F_END) = 1
    End If
    ReadAt = OsError(e)
End Function

' The next Bytes bytes of the record go to Address. Past the end of a Random record: error 59.
Public Sub RecordTake(ByVal F As LongLong, ByVal Address As LongLong, ByVal Bytes As LongLong)
    Dim k As LongLong, e As Long
    If Bytes <= 0 Then Exit Sub
    k = MemLongLong(F + F_USED) - MemLongLong(F + F_AT)
    If k < Bytes Then
        If MemLong(F + F_MODE) = 4 Then RaiseNumber 59
        If k = 0 And (Bytes >= BUFFER_SIZE Or (MemLongLong(F + F_AHEAD) > 0 And Bytes >= MemLongLong(F + F_AHEAD))) Then
            ' all of it at once
            MemLongLong(F + F_AHEAD) = 0
            e = ReadAt(F, MemLongLong(F + F_POS) + MemLongLong(F + F_AT), Address, Bytes)
            If e <> 0 Then RaiseNumber e
            MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + MemLongLong(F + F_AT) + Bytes
            MemLongLong(F + F_AT) = 0
            MemLongLong(F + F_USED) = 0
            Exit Sub
        End If
        Do While Bytes > 0
            k = MemLongLong(F + F_USED) - MemLongLong(F + F_AT)
            If k = 0 Then
                If Not MoreBytes(F) Then
                    e = MemLong(F + F_ERR)
                    MemLong(F + F_ERR) = 0
                    If e <> 0 Then RaiseNumber e
                    ' the file has ended: zeros, and the place goes on
                    MemZero Address, Bytes
                    MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + Bytes
                    Exit Sub
                End If
                k = MemLongLong(F + F_USED)
            End If
            If k > Bytes Then k = Bytes
            MemCopy Address, MemLongLong(F + F_BUF) + MemLongLong(F + F_AT), k
            MemLongLong(F + F_AT) = MemLongLong(F + F_AT) + k
            Address = Address + k
            Bytes = Bytes - k
        Loop
        Exit Sub
    End If
    MemCopy Address, MemLongLong(F + F_BUF) + MemLongLong(F + F_AT), Bytes
    MemLongLong(F + F_AT) = MemLongLong(F + F_AT) + Bytes
End Sub

' The end of a Get: the next record, or the byte after those taken.
Public Sub RecordTaken(ByVal F As LongLong)
    If MemLong(F + F_MODE) = 4 Then
        MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + MemLongLong(F + F_RECLEN)
    Else
        MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + MemLongLong(F + F_AT)
    End If
    MemLongLong(F + F_AT) = 0
    MemLongLong(F + F_USED) = 0
End Sub

' Whether Bytes bytes fit into a record.
Public Function RecordFits(ByVal F As LongLong, ByVal Bytes As LongLong) As Boolean
    RecordFits = (MemLong(F + F_MODE) <> 4 Or Bytes <= MemLongLong(F + F_RECLEN))
End Function

' Put: writes the bytes of the record from Skip on.
Public Sub RecordWrite(ByVal F As LongLong, ByVal Skip As LongLong, ByVal Address As LongLong, ByVal Bytes As LongLong)
    Dim done As LongLong, h As LongLong, e As Long, p As LongLong
    If Bytes <= 0 Then Exit Sub
    h = MemLongLong(F + F_HANDLE)
    p = MemLongLong(F + F_POS) + Skip
    If SysFileBlocked(h, p, Bytes) Then e = 33 Else e = SysFileWrite(h, Place(F, p), Address, Bytes, done)
    If e <> 0 Then RaiseNumber OsError(e)
End Sub

' The end of a Put of Bytes bytes.
Public Sub RecordWritten(ByVal F As LongLong, ByVal Bytes As LongLong)
    If MemLong(F + F_MODE) = 4 Then Bytes = MemLongLong(F + F_RECLEN)
    MemLongLong(F + F_POS) = MemLongLong(F + F_POS) + Bytes
End Sub

' The character of the ANSI byte B: -1 when it starts one of two bytes.
Public Function AnsiChar(ByVal B As Long) As Long
    AnsiChar = MemInteger(Ansi + B * 2)
End Function
