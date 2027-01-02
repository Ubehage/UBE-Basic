Attribute VB_Name = "Runtime"
' What the code the compiler makes calls: memory, strings, errors, the start and end of the program
' and of threads. Only std-lib sees these names (Internal= in UBECore.ube).
'
' A String is a pointer to its first UTF-16 unit; the 8 bytes before it hold its length in bytes, and
' two zero bytes follow it. A null pointer is vbNullString. (vb6-lang/00-foundations.md "String")
'
' The thread block (one per thread, given to every procedure as its hidden first argument):
'   +0  Err.Number (Long)      +8  Err.Description (String)      +16  Err.Source (String)
'   +24 Err.LastDllError (Long)  +32 Err.HelpFile (String)        +40  Err.HelpContext (Long)  +44 Erl (Long)
Option Explicit

Private Const TB_NUMBER As Long = 0
Private Const TB_DESCRIPTION As Long = 8
Private Const TB_SOURCE As Long = 16
Private Const TB_LASTDLLERROR As Long = 24
Private Const TB_HELPFILE As Long = 32
Private Const TB_HELPCONTEXT As Long = 40
Private Const TB_ERL As Long = 44          ' written by the compiler's code too (CodeGen.SetErl)
Private Const TB_ERRBYTES As Long = 48     ' Number to Erl: what Class_Terminate must not change
Public Const TB_FOREIGN As Long = 48      ' 1: the block of a thread UBE did not start (CallbackBlock made it)
Private Const TB_SEED As Long = 52         ' the seed of Rnd, 24 bits: each thread has its own sequence
Public Const TB_CALENDAR As Long = 56     ' the thread's Calendar property: 0 Gregorian, 1 Hijri
                                          ' (+60 is ObjectLocks' TB_LOCKER)
Public Const TB_DIRLIST As Long = 64      ' the names Dir has not given yet, a Chr(0) after each: a String or 0
Public Const TB_DIRAT As Long = 72        ' where the next one starts, in units
Private Const TB_LASTNUMBER As Long = 80         ' LastError: the last error raised on the thread
Private Const TB_LASTSOURCE As Long = 88
Private Const TB_LASTDESCRIPTION As Long = 96
Public Const TB_COM As Long = 104          ' SysCom: 2 the program's first thread, + 1 once the thread has told COM of itself, + 4 when COM counts it among those of the free apartment (OleStart)
' The stack (compiler/DESIGN.md "Out of stack space"); the compiler's code reads the first two and the last.
Private Const TB_LIMIT As Long = 112       ' the lowest address a procedure of the program may start at, else error 28
Private Const TB_LOWEST As Long = 120      ' the same for a Class_Terminate that runs when the stack is low already
Private Const TB_STACKEND As Long = 128    ' where the stack ends
Private Const TB_WAITING As Long = 136     ' the first object or array that waits to be freed (ObjLater)
Private Const TB_PLACE As Long = 144       ' the last one that came in while the present one is freed, 0: none
Private Const TB_FREEING As Long = 152     ' 1: ObjLater frees what waits, 2: the next one it is given is freed at once
Private Const TB_SIZE As Long = 160        ' CodeGen's TB_OWN (a multiple of 16: a Long128 may follow)
' What is kept of a stack: for code that does not look at the limit (std-lib, the system) below the lowest limit, and between the
' two limits for Class_Terminate while an error 28 is on its way. Of a small stack half.
Private Const STACK_KEPT As LongLong = 393216

Private ThreadListLock As LongLong     ' guards ThreadList (SysLockEnter/SysLockLeave)
Private ThreadList As LongLong         ' started threads: nodes of (handle, next)
Private LiveLock As LongLong           ' guards LiveHead and LibraryHead
Public FilesAtEnd As LongLong          ' Files.FilesEnd once a file was opened: what must run before the program ends, else 0

' A thread record: what a thread started by CallNew shares with its Thread object.
Private Const TR_STATE As Long = 0         ' Long: +1 when the thread has ended, +2 when its Thread object is gone
Private Const TR_ID As Long = 4            ' Long: the thread's id, 0 until the thread has started
Private Const TR_NUMBER As Long = 8        ' Long: the error that ended the thread, 0 for none
Private Const TR_TAKEN As Long = 12        ' Long: 1 once a Wait has raised that error
Private Const TR_SOURCE As Long = 16       ' String
Private Const TR_DESCRIPTION As Long = 24  ' String
Private Const TR_RESULT As Long = 32       ' Variant: what a Function gave (CodeGen.WriteThunk puts it here)
Private Const TR_GONE As Long = 56         ' Long: 1 once its Thread object is going
Private Const TR_FAILED As Long = 60       ' Long: 1 once the error is in the record
Private Const TR_SIZE As Long = 64

' CallNew's block: +0 the thread record, +8 how many Variants, +16 the target's address (for a method or a Declare), then the
' Variants: the object of a method (else Empty), and the arguments, which the new thread owns.
Private Const TA_COUNT As Long = 8
Private Const TA_ARGS As Long = 32
Private LiveHead As LongLong           ' the program's objects whose class has Class_Terminate, newest first
Private LibraryHead As LongLong        ' the same for std-lib's classes (Thread): ended after the program's

' ---------------------------------------------------------------- memory

' VB6's texts for its error numbers (vb6-lang/measure/m121-error-texts): number, text and |. In one constant: a Case for each is 10 KB of code.
Private Const ERROR_TEXTS As String = "3Return without GoSub|5Invalid procedure call or argument|6Overflow|7Out of memory|9Subscript out of range|" & _
    "10This array is fixed or temporarily locked|11Division by zero|13Type mismatch|14Out of string space|" & _
    "16Expression too complex|17Can't perform requested operation|18User interrupt occurred|20Resume without error|" & _
    "28Out of stack space|35Sub or Function not defined|47Too many DLL application clients|48Error in loading DLL|" & _
    "49Bad DLL calling convention|51Internal error|52Bad file name or number|53File not found|54Bad file mode|" & _
    "55File already open|57Device I/O error|58File already exists|59Bad record length|61Disk full|62Input past end of file|" & _
    "63Bad record number|67Too many files|68Device unavailable|70Permission denied|71Disk not ready|" & _
    "74Can't rename with different drive|75Path/File access error|76Path not found|" & _
    "91Object variable or With block variable not set|92For loop not initialized|93Invalid pattern string|" & _
    "94Invalid use of Null|" & _
    "96Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports|" & _
    "97Can not call friend function on object which is not an instance of defining class|" & _
    "98A property or method call cannot include a reference to a private object, either as an argument or as a return value|" & _
    "321Invalid file format|322Can't create necessary temporary file|325Invalid format in resource file|" & _
    "380Invalid property value|381Invalid property array index|382Set not supported at runtime|" & _
    "383Set not supported (read-only property)|385Need property array index|387Set not permitted|" & _
    "393Get not supported at runtime|394Get not supported (write-only property)|422Property not found|" & _
    "423Property or method not found|424Object required|429ActiveX component can't create object|" & _
    "430Class does not support Automation or does not support expected interface|" & _
    "432File name or class name not found during Automation operation|438Object doesn't support this property or method|" & _
    "440Automation error|" & _
    "442Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference.|" & _
    "443Automation object does not have a default value|445Object doesn't support this action|" & _
    "446Object doesn't support named arguments|447Object doesn't support current locale setting|448Named argument not found|" & _
    "449Argument not optional|450Wrong number of arguments or invalid property assignment|" & _
    "451Property let procedure not defined and property get procedure did not return an object|452Invalid ordinal|" & _
    "453Specified DLL function not found|454Code resource not found|455Code resource lock error|" & _
    "457This key is already associated with an element of this collection|" & _
    "458Variable uses an Automation type not supported in Visual Basic|459Object or class does not support the set of events|" & _
    "460Invalid clipboard format|461Method or data member not found|" & _
    "462The remote server machine does not exist or is unavailable|463Class not registered on local machine|" & _
    "481Invalid picture|482Printer error|735Can't save file to TEMP|744Search text not found|746Replacements too long|"

Public Function MemAlloc(ByVal Bytes As LongLong) As LongLong
    Dim p As LongLong
    p = SysAlloc(Bytes)
    If p = 0 Then RaiseNumber 7
    MemAlloc = p
End Function

Public Sub MemFree(ByVal Address As LongLong)
    SysFree Address
End Sub

' ---------------------------------------------------------------- events
' Event, RaiseEvent and WithEvents (compiler/DESIGN.md "Events"). A source's list of connections:
' +0 its lock, +8 the entries in use, +16 the room for entries, +24 the last serial number given, +32
' the entries, in a block of their own: (the handler's object, its handler table, its serial number),
' 24 bytes each, in the order they were connected. A RaiseEvent remembers the serial number of the
' last entry it called, so entries can be removed and added while events are being raised.

Private Const EV_USED As Long = 8
Private Const EV_ROOM As Long = 16
Private Const EV_SERIAL As Long = 24
Private Const EV_ENTRIES As Long = 32
Private Const EV_SIZE As Long = 40
Private Const EV_ENTRY As Long = 24

' Connects the handlers in Table of object Owner to the end of the list of source Src (its address at
' Src + Offset, made here at the first connection). Error 7 when memory runs out.
Public Sub EvAttach(ByVal Src As LongLong, ByVal Owner As LongLong, ByVal Table As LongLong, ByVal Offset As LongLong)
    Dim lst As LongLong, nw As LongLong, room As LongLong, used As LongLong, e As LongLong, old As LongLong
    lst = AtomicAdd(MemLongLong(Src + Offset), 0)
    If lst = 0 Then
        nw = MemAlloc(EV_SIZE)
        lst = AtomicCompareExchange(MemLongLong(Src + Offset), nw, 0)
        If lst = 0 Then lst = nw Else MemFree nw
    End If
    Do
        SysLockEnterAt lst
        used = MemLongLong(lst + EV_USED)
        room = MemLongLong(lst + EV_ROOM)
        If used < room Then
            e = MemLongLong(lst + EV_ENTRIES) + used * EV_ENTRY
            MemLongLong(lst + EV_SERIAL) = MemLongLong(lst + EV_SERIAL) + 1
            MemLongLong(e) = Owner
            MemLongLong(e + 8) = Table
            MemLongLong(e + 16) = MemLongLong(lst + EV_SERIAL)
            MemLongLong(lst + EV_USED) = used + 1
            SysLockLeaveAt lst
            Exit Sub
        End If
        SysLockLeaveAt lst
        ' more room, made outside the lock (MemAlloc may raise error 7)
        If room = 0 Then room = 4 Else room = room * 2
        nw = MemAlloc(room * EV_ENTRY)
        SysLockEnterAt lst
        If MemLongLong(lst + EV_ROOM) < room Then
            old = MemLongLong(lst + EV_ENTRIES)
            If old <> 0 Then MemCopy nw, old, MemLongLong(lst + EV_USED) * EV_ENTRY
            MemLongLong(lst + EV_ENTRIES) = nw
            MemLongLong(lst + EV_ROOM) = room
            nw = old
        End If
        SysLockLeaveAt lst
        MemFree nw
    Loop
End Sub

' Removes the connection of Owner's Table from the list of source Src, if it has one; the entries
' after it move up.
Public Sub EvDetach(ByVal Src As LongLong, ByVal Owner As LongLong, ByVal Table As LongLong, ByVal Offset As LongLong)
    Dim lst As LongLong, blk As LongLong, i As LongLong, n As LongLong, e As LongLong
    lst = AtomicAdd(MemLongLong(Src + Offset), 0)
    If lst = 0 Then Exit Sub
    SysLockEnterAt lst
    blk = MemLongLong(lst + EV_ENTRIES)
    n = MemLongLong(lst + EV_USED)
    For i = 0 To n - 1
        e = blk + i * EV_ENTRY
        If MemLongLong(e) = Owner Then
            If MemLongLong(e + 8) = Table Then
                Do While i < n - 1
                    MemLongLong(e) = MemLongLong(e + EV_ENTRY)
                    MemLongLong(e + 8) = MemLongLong(e + EV_ENTRY + 8)
                    MemLongLong(e + 16) = MemLongLong(e + EV_ENTRY + 16)
                    e = e + EV_ENTRY
                    i = i + 1
                Loop
                MemLongLong(lst + EV_USED) = n - 1
                Exit For
            End If
        End If
    Next
    SysLockLeaveAt lst
End Sub

' The handler of event number EventIndex in the first connection after serial number Last that has
' one, with a count taken on its object (Owner), and Last moved to it; 0 when none is left. An object
' whose count is already 0 is being destroyed and is passed over.
Public Function EvNext(ByVal Lst As LongLong, Last As LongLong, ByVal EventIndex As Long, Owner As LongLong) As LongLong
    Dim blk As LongLong, lo As LongLong, hi As LongLong, md As LongLong, n As LongLong, e As LongLong, f As LongLong
    SysLockEnterAt Lst
    blk = MemLongLong(Lst + EV_ENTRIES)
    n = MemLongLong(Lst + EV_USED)
    ' the first entry with a serial number after Last (they rise with the place)
    lo = 0: hi = n
    Do While lo < hi
        md = (lo + hi) \ 2
        If MemLongLong(blk + md * EV_ENTRY + 16) <= Last Then lo = md + 1 Else hi = md
    Loop
    Do While lo < n
        e = blk + lo * EV_ENTRY
        Last = MemLongLong(e + 16)
        ' (the table's length comes first: a variable of the class that this one extends knows fewer events)
        f = MemLongLong(e + 8)
        If EventIndex < MemLongLong(f) Then f = MemLongLong(f + 8 + EventIndex * 8) Else f = 0
        If f <> 0 Then
            If ObjTryAddRef(MemLongLong(e)) Then
                Owner = MemLongLong(e)
                EvNext = f
                SysLockLeaveAt Lst
                Exit Function
            End If
        End If
        lo = lo + 1
    Loop
    SysLockLeaveAt Lst
End Function

' The same for an event of a UserControl's own (compiler/DESIGN.md "UserControls"): first the handlers in the list of the object
' Outer, which its form sees and whose class counts the event as OuterIndex, then those in its own. Last is below 0 from there on.
Public Function EvNextOuter(ByVal Lst As LongLong, ByVal Outer As LongLong, ByVal Offset As LongLong, Last As LongLong, ByVal EventIndex As Long, _
    ByVal OuterIndex As Long, Owner As LongLong) As LongLong
    Dim n As LongLong
    If Last >= 0 Then
        If Outer <> 0 Then
            n = AtomicAdd(MemLongLong(Outer + Offset), 0)
            If n <> 0 Then EvNextOuter = EvNext(n, Last, OuterIndex, Owner)
            If EvNextOuter <> 0 Then Exit Function
        End If
        Last = -1
    End If
    If Lst = 0 Then Exit Function
    n = -1 - Last
    EvNextOuter = EvNext(Lst, n, EventIndex, Owner)
    Last = -1 - n
End Function

' The source Src is destroyed: its list goes.
Public Sub EvFree(ByVal Src As LongLong, ByVal Offset As LongLong)
    Dim lst As LongLong, gone As Long
    lst = MemLongLong(Src + Offset)
    If lst = 0 Then Exit Sub
    If ServeGone <> 0 Then gone = ComCall(ServeGone, -1, Src)
    MemLongLong(Src + Offset) = 0
    MemFree MemLongLong(lst + EV_ENTRIES)
    MemFree lst
End Sub

' A count on object Obj, unless it has none left (it is being destroyed).
#If LockCheck Then
' (-locks.) The library's locks are leaves: who has one uses plain memory and functions of the system that do not wait, and nothing else.
Public Sub LockBegins(ByVal At As LongLong)
    If ThreadBlock = 0 Then Exit Sub
    If LocksIn <> 0 Then LockBroken StrPtr("a lock inside a lock")                   ' (the text needs memory, and that a lock)
    LocksIn = At
End Sub

Public Sub LockOver()
    If ThreadBlock = 0 Then Exit Sub
    If LocksIn <> 0 Then LocksIn = 0 Else LocksOut = 0
End Sub

' The lock that was just taken is that of an open file, of the keys that are being typed, of what X shows of the windows, or of the console while it opens and closes: a leaf may come under it, and nothing else.
Public Sub LockOuter()
    LocksOut = LocksIn
    LocksIn = 0
End Sub

' Memory may be asked for under such a lock: its own locks are below all others. Gives what LocksBack gets afterwards.
Public Function LocksAside() As LongLong
    If ThreadBlock = 0 Then Exit Function
    LocksAside = LocksIn
    LocksIn = 0
End Function

Public Sub LocksBack(ByVal Was As LongLong)
    If ThreadBlock <> 0 Then LocksIn = Was
End Sub

' (Called at the start of every procedure of a library class. What is the address of a text: a String here would take memory each time.)
Public Sub LockFree(ByVal What As LongLong)
    If ThreadBlock = 0 Then Exit Sub
    If LocksIn <> 0 Or LocksOut <> 0 Then LockBroken What
End Sub

Private Sub LockBroken(ByVal What As LongLong)
    Dim s As String, i As Long, at As LongLong
    i = IIf(LocksIn <> 0, 1, 2)
    at = IIf(LocksIn <> 0, LocksIn, LocksOut)
    LocksIn = 0: LocksOut = 0
    s = Space$(StrLenB(What) \ 2)
    MemCopy StrPtr(s), What, Len(s) * 2&
    s = "LOCK RULE: " & s & " under a lock of the library, the one at " & Hex$(at) & IIf(i = 2, " (one that may have a leaf under it)", "")
    FaultRoom = SysAlloc(4096)
    FaultLength = 0
    For i = 1 To Len(s): FaultPutUnit Asc(Mid$(s, i, 1)): Next
    SysShowFault FaultRoom, FaultLength, FaultRoom + 264
    MemLong(1) = 0
End Sub
#End If

Public Function ObjTryAddRef(ByVal Obj As LongLong) As Boolean
    Dim n As LongLong
    Do
        n = AtomicAdd(MemLongLong(Obj + 8), 0)
        If n <= 0 Then Exit Function
        If AtomicCompareExchange(MemLongLong(Obj + 8), n + 1, n) = n Then ObjTryAddRef = True: Exit Function
    Loop
End Function

#If LockCheck Then
Public PerThread LocksIn As LongLong     ' the lock that this thread has,
Public PerThread LocksOut As LongLong    ' and that of a file (LockOuter)
#End If
Public AppExitCode As Long       ' App.ExitCode
Public ThreadsLive As Long       ' in a program whose threads have forms: how many run that CallNew started
Public FormLoop As LongLong      ' as FilesAtEnd: runs the program after Main, while a form is loaded
Public WakeThread As LongLong    ' and wakes a thread that waits for messages and has no window (SysApart)
Public FormsGone As LongLong     ' in a server with threads: the last form of the program is closed, or a thread offers the windows to the first one, which waits for messages (SysOffer)
Public InsideGate As LongLong    ' in a program with a home: of the addresses that ObjInside reads
Private PerFormThread mInsideHeld As LongLong    ' what ObjInside gave this thread, counted; 0: nothing
Public FontGate As LongLong      ' in such a program: one thread makes the handle of a font (StdFont)
Public MakeInside As LongLong    ' as FilesAtEnd: loads the form of the control whose address is its first argument (ObjInside)
Public FormMessage As LongLong   ' what DoEvents gives each message to, once there are forms
Public SessionOver As Boolean    ' the system ended the session (or a signal the program) and the forms are unloaded: see BoxOver
Public PerFormThread VisibleForms As Long
Public ShownForms As Long               ' those of all threads, in a program that has several
Public ComAtEnd As LongLong      ' as FilesAtEnd: the program leaves COM, once it used it
Public ServeInstance As LongLong ' of a component (SysServe): where it is in memory, else 0,
Public ServeObjects As LongLong  ' where the number of its objects is,
Public ServeLoop As LongLong     ' of an ActiveX EXE, as FormLoop: runs the program after Main (SysOffer),
Public ServeApart As LongLong    ' of one with several threads (SysApart): makes object number K of a class on the thread whose turn it is,
Public ServeOwn As LongLong      ' and does so for CreateObject with the name of one of its own classes
Public StartedMode As Long       ' and App.StartMode: 1 when it was started to give an object
Public ServeAsk As LongLong      ' as FilesAtEnd: what others ask its objects,
Public ServeGone As LongLong     ' and that an object with events is gone,
Public ServeStand As LongLong    ' and what makes a stand-in for an object of others (ObjStand)
Public StrayObjects As Long      ' others got objects that are not counted
Public CollFar As LongLong       ' once the program has a Collection of another program (CollStand): what its calls go to,
Public CollInfo As LongLong      ' the class info of Collection,
Public CollFarAt As LongLong     ' and where in one the address of the other is
Public GuiAtEnd As LongLong      ' as FilesAtEnd: gives 0 once nothing of the forms is left (FormData.GuiStop)
Public ClipAtEnd As LongLong     ' as FilesAtEnd: what the program put on the clipboard stays there
#If GtkControls Then
Public GtkAtEnd As LongLong      ' as FilesAtEnd: GTK's thread is to end
#End If
Public OthersAtModal As LongLong ' as FilesAtEnd: a window that all wait for is about to be shown (1) or has gone (2): the windows of the other
                                 ' programs and components on this thread cannot be used meanwhile. The second argument is a place to remember them
Public MetaPlayer As LongLong    ' once the program has a metafile: what draws it (Pictures.PlayMeta), so that others need no code for it
Public PrintAtEnd As LongLong    ' as FilesAtEnd: prints what is not finished
Public ConsoleAtExit As LongLong ' as FilesAtEnd: gives a terminal its settings back, once they were changed

' Ends the program: what waits in the buffers of open files is written first. App.ExitCode, when it is not 0, goes before Code (0,
' or 1 after an unhandled error).
Private Sub EndProgram(ByVal Code As Long)
    If AppExitCode <> 0 Then Code = AppExitCode
    If FilesAtEnd <> 0 Then ObjDefault FilesAtEnd, 0, 0
    If PrintAtEnd <> 0 Then ObjDefault PrintAtEnd, 0, 0
    If ClipAtEnd <> 0 Then ObjDefault ClipAtEnd, 0, 0
    If ConsoleAtExit <> 0 Then ObjDefault ConsoleAtExit, 0, 0
    If ComAtEnd <> 0 Then ObjDefault ComAtEnd, 0, 0
#If GtkControls Then
    If GtkAtEnd <> 0 Then ObjDefault GtkAtEnd, 0, 0
#End If
    SysExit Code
End Sub

' After a MsgBox or InputBox; Before: SessionOver when it was opened. A box that was closed because the program is to end has no answer: the code that
' asked does not go on with a wrong one, the program ends as with End.
Public Sub BoxOver(ByVal Before As Boolean)
    If ProjectCarried Then
        If BoxBegins() And Not Before Then CarryOver: EndProgram 0
    Else
        If SessionOver And Not Before Then EndProgram 0
    End If
    If ProjectCarried Then If FormMessage <> 0 Then ObjDefault FormMessage, 1, 0
End Sub

' (In a program with threads each one hears of the end at a moment of its own.)
Public Function BoxBegins() As Boolean
    If HomeNumber = 0 Then BoxBegins = SessionOver Else BoxBegins = CarryEnding()
End Function

' A handler returned Status, not 0: an unhandled error in it ends the program as in an event
' procedure (the message, exit code 1); End in it ends the program.
Public Sub EventEnd(ByVal Status As Long)
    If Status = 1 Then
#If DebugBuild Then
        DebugUnseen
#End If
        ReportUnhandled
        EndProgram 1
    End If
    EndProgram 0
End Sub

' ---------------------------------------------------------------- GoSub and Return
' A call's return points, newest first: a list on the heap, as VB6 (no depth limit but memory). Each
' point is 16 bytes: the next point, then the number of the GoSub it returns to.

' GoSub: a new point for GoSub number Site in front of List. Error 7 when memory runs out.
Public Sub GoSubPush(ByRef List As LongLong, ByVal Site As Long)
    Dim p As LongLong
    p = MemAlloc(16)
    MemLongLong(p) = List
    MemLong(p + 8) = Site
    List = p
End Sub

' Return: the number of the newest point's GoSub; the point is freed. Error 3 when there is none.
Public Function GoSubPop(ByRef List As LongLong) As Long
    Dim p As LongLong
    p = List
    If p = 0 Then RaiseNumber 3: Exit Function
    GoSubPop = MemLong(p + 8)
    List = MemLongLong(p)
    MemFree p
End Function

' The procedure ends: every point left is freed.
Public Sub GoSubFree(ByVal List As LongLong)
    Dim p As LongLong
    Do While List <> 0
        p = List
        List = MemLongLong(p)
        MemFree p
    Loop
End Sub

' ---------------------------------------------------------------- strings

' A new string of Bytes bytes (not filled in), with its two closing zero bytes.
Public Function StrAlloc(ByVal Bytes As LongLong) As LongLong
    Dim base As LongLong
    base = SysAllocRaw(Bytes + 10)
    If base = 0 Then RaiseNumber 14
    MemLongLong(base) = Bytes
    MemInteger(base + 8 + Bytes) = 0
    StrAlloc = base + 8
End Function

Public Sub StrFree(ByVal S As LongLong)
    If S <> 0 Then SysFree S - 8
End Sub

Public Function StrLenB(ByVal S As LongLong) As LongLong
    If S <> 0 Then StrLenB = MemLongLong(S - 8)
End Function

Public Function StrCopy(ByVal S As LongLong) As LongLong
    Dim n As LongLong, r As LongLong
    If S = 0 Then Exit Function
    n = MemLongLong(S - 8)
    r = StrAlloc(n)
    If n > 0 Then MemCopy r, S, n
    StrCopy = r
End Function

Public Function StrConcat(ByVal A As LongLong, ByVal B As LongLong) As LongLong
    Dim na As LongLong, nb As LongLong, r As LongLong
    na = StrLenB(A)
    nb = StrLenB(B)
    r = StrAlloc(na + nb)
    If na > 0 Then MemCopy r, A, na
    If nb > 0 Then MemCopy r + na, B, nb
    StrConcat = r
End Function

' Binary comparison, unit by unit: -1, 0 or 1. vbNullString counts as "".
Public Function StrCompare(ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim na As LongLong, nb As LongLong, n As LongLong, i As LongLong, ua As Long, ub As Long
    na = StrLenB(A)
    nb = StrLenB(B)
    If na < nb Then n = na Else n = nb
    For i = 0 To n - 2 Step 2
        ua = MemInteger(A + i) And &HFFFF&
        ub = MemInteger(B + i) And &HFFFF&
        If ua < ub Then StrCompare = -1: Exit Function
        If ua > ub Then StrCompare = 1: Exit Function
    Next
    If na < nb Then
        StrCompare = -1
    ElseIf na > nb Then
        StrCompare = 1
    End If
End Function

Public Function StrFromLongLong(ByVal Value As LongLong) As LongLong
    Dim n As Long, t As LongLong, q As LongLong, digit As LongLong, r As LongLong, pos As Long
    t = Value
    Do
        n = n + 1
        t = t \ 10
    Loop While t <> 0
    If Value < 0 Then n = n + 1
    r = StrAlloc(n * 2)
    pos = n - 1
    t = Value
    Do
        q = t \ 10
        digit = t - q * 10
        If digit < 0 Then digit = -digit
        MemInteger(r + pos * 2) = 48 + digit
        pos = pos - 1
        t = q
    Loop While t <> 0
    If Value < 0 Then MemInteger(r) = 45
    StrFromLongLong = r
End Function

Public Function StrFromBoolean(ByVal Value As Boolean) As LongLong
    If Value Then
        StrFromBoolean = StrCopy(StrPtr("True"))
    Else
        StrFromBoolean = StrCopy(StrPtr("False"))
    End If
End Function

' ---- a Double as text (vb6-lang/11-numbers.md "Number -> text")

Private PowerTable As LongLong          ' the powers of ten, made at first use (PowersOfTen)
Private Const PT_FIRST As Long = -350   ' the lowest and highest power in it
Private Const PT_LAST As Long = 345

Private Const BIG_BYTES As Long = 400   ' the size of a big number (BigAdd)

' The text of the Double with these Bits: its nearest number of Digits digits (15, for a Single 7; half
' is rounded up), rounded once. As VB6 in form: "0.5", "1E+15", "1.5E-15", but always with ".".
Public Function StrFromDouble(ByVal Bits As LongLong, ByVal Digits As Long) As LongLong
    Dim neg As Boolean, f As LongLong, ex As Long, d As LongLong, x As Long
    neg = Bits < 0
    Bits = Bits And 9223372036854775807^
    f = Bits And 4503599627370495^
    ex = Bits \ 4503599627370496^
    If ex = 2047 Then
        If f = 0 Then
            If neg Then StrFromDouble = StrCopy(StrPtr("-1.#INF")) Else StrFromDouble = StrCopy(StrPtr("1.#INF"))
        ElseIf neg And f = 2251799813685248^ Then
            StrFromDouble = StrCopy(StrPtr("-1.#IND"))
        ElseIf neg Then
            StrFromDouble = StrCopy(StrPtr("-1.#QNAN"))
        Else
            StrFromDouble = StrCopy(StrPtr("1.#QNAN"))
        End If
        Exit Function
    End If
    If Bits = 0 Then StrFromDouble = StrCopy(StrPtr("0")): Exit Function
    d = DoubleDigits(Bits, Digits, x)
    StrFromDouble = DigitsText(neg, d, x, Digits)
End Function

' The first Digits (up to 17) digits of a Double's value as a whole number, a half rounded away from zero, and
' the power of ten X of the first digit. Bits: the Double's, without its sign, not 0 and no infinity.
Public Function DoubleDigits(ByVal Bits As LongLong, ByVal Digits As Long, ByRef X As Long) As LongLong
    Dim f As LongLong, ex As Long, t As LongLong, e As Long, k As Long
    Dim limit As LongLong, pt As LongLong, h As LongLong, unit As LongLong, s As Long, d As LongLong
    f = Bits And 4503599627370495^
    ex = Bits \ 4503599627370496^
    If ex = 0 Then
        ex = 1
    Else
        f = f + 4503599627370496^
    End If
    ' the value is f * 2^(ex - 1075) = t * 2^e with t from 2^61 up to 2^62
    t = f * 512
    e = ex - 1084
    Do While t < 2305843009213693952^
        t = t * 2
        e = e - 1
    Loop
    limit = 1
    For s = 1 To Digits
        limit = limit * 10
    Next
    ' x: the power of ten of the first digit, or one less (then d comes out too large)
    x = ((e + 61) * 3010299957^ + 4000000000000^) \ 10000000000^ - 400
    pt = PowersOfTen()
    Do
        k = Digits - 1 - x
        ' h: the value * 10^k * 2^s, less than 3 too low
        h = MulHigh(t, MemLongLong(pt + (k - PT_FIRST) * 16))
        s = -(62 + e + MemLongLong(pt + (k - PT_FIRST) * 16 + 8))
        unit = 1
        Do While s > 0
            unit = unit * 2
            s = s - 1
        Loop
        d = h \ unit
        h = h - d * unit - unit \ 2
        If h >= 0 Then
            d = d + 1
        ElseIf h >= -3 Then
            If HalfOrMore(f, ex - 1075, k, d) Then d = d + 1
        End If
        If d < limit Then Exit Do
        x = x + 1
    Loop
    DoubleDigits = d
End Function

' Whether F * 2^E * 10^K is D + a half or more, worked out exactly: F * 2^(E + 1) * 10^K against 2 * D + 1.
Private Function HalfOrMore(ByVal F As LongLong, ByVal E As Long, ByVal K As Long, ByVal D As LongLong) As Boolean
    Dim a As LongLong, b As LongLong, i As Long
    a = MemAlloc(BIG_BYTES * 2)
    b = a + BIG_BYTES
    For i = 0 To BIG_BYTES * 2 - 4 Step 4
        MemLong(a + i) = 0
    Next
    BigAdd a, F
    BigAdd b, D * 2 + 1
    ' 10^K = 5^K * 2^K
    E = E + 1 + K
    If K >= 0 Then BigScale a, 5, K Else BigScale b, 5, -K
    If E >= 0 Then BigScale a, 2, E Else BigScale b, 2, -E
    HalfOrMore = BigCompare(a, b) >= 0
    MemFree a
End Function

' -1, 0 or 1.
Private Function BigCompare(ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim i As Long, x As Long, y As Long
    For i = BIG_BYTES - 4 To 0 Step -4
        x = MemLong(A + i)
        y = MemLong(B + i)
        If x <> y Then
            If x > y Then BigCompare = 1 Else BigCompare = -1
            Exit Function
        End If
    Next
End Function

' A big number: limbs of 30 bits, a Long each, lowest first. DecimalCompare's largest are below 2^2800.
Private Sub BigAdd(ByVal N As LongLong, ByVal V As LongLong)
    MemLong(N) = V And 1073741823^
    MemLong(N + 4) = (V \ 1073741824^) And 1073741823^
    MemLong(N + 8) = V \ 1152921504606846976^
End Sub

' N = N * Factor^Times (Factor 2 or 5).
Private Sub BigScale(ByVal N As LongLong, ByVal Factor As Long, ByVal Times As Long)
    Dim f As LongLong
    Do While Times > 0
        f = 1
        Do While Times > 0 And f < 200000000
            f = f * Factor
            Times = Times - 1
        Loop
        BigStep N, f, 0
    Loop
End Sub

' N = N * F + C (both below 2^30).
Private Sub BigStep(ByVal N As LongLong, ByVal F As LongLong, ByVal C As LongLong)
    Dim i As Long
    For i = 0 To BIG_BYTES - 4 Step 4
        C = C + MemLong(N + i) * F
        MemLong(N + i) = C And 1073741823^
        C = C \ 1073741824^
    Next
End Sub

' The text of D * 10^(X - Digits + 1), D having Digits digits.
Private Function DigitsText(ByVal Neg As Boolean, ByVal D As LongLong, ByVal X As Long, ByVal Digits As Long) As LongLong
    Dim n As Long, chars As Long, last As Long, dot As Long, r As LongLong, p As LongLong, i As Long, q As LongLong, xs As Long
    n = Digits
    Do While D Mod 10 = 0
        D = D \ 10
        n = n - 1
    Loop
    dot = -1
    If X >= Digits Or n - X > Digits + 1 Then
        ' d.dddE+xx
        If n > 1 Then dot = 1: last = n
        chars = last + 5
        xs = X
        If xs < 0 Then xs = -xs
        If xs > 99 Then chars = chars + 1
    ElseIf X < 0 Then
        dot = 1
        chars = n + 1 - X
        last = chars - 1
    ElseIf n > X + 1 Then
        dot = X + 1
        chars = n + 1
        last = n
    Else
        chars = X + 1
        last = n - 1
    End If
    If Neg Then
        r = StrAlloc((chars + 1) * 2)
        MemInteger(r) = 45
        p = r + 2
    Else
        r = StrAlloc(chars * 2)
        p = r
    End If
    If X >= Digits Or n - X > Digits + 1 Then
        MemInteger(p + last * 2 + 2) = 69
        If X < 0 Then MemInteger(p + last * 2 + 4) = 45 Else MemInteger(p + last * 2 + 4) = 43
        For i = chars - 1 To last + 3 Step -1
            MemInteger(p + i * 2) = 48 + xs Mod 10
            xs = xs \ 10
        Next
    Else
        For i = 0 To chars - 1
            MemInteger(p + i * 2) = 48
        Next
    End If
    If dot > 0 Then MemInteger(p + dot * 2) = 46
    For i = last To 0 Step -1
        If i <> dot Then
            q = D \ 10
            MemInteger(p + i * 2) = 48 + (D - q * 10)
            D = q
            If D = 0 Then Exit For
        End If
    Next
    DigitsText = r
End Function

' The table of 10^PT_FIRST to 10^PT_LAST, 16 bytes each: T (from 2^61 up to 2^62) and X with the power
' between T * 2^X and (T + 1) * 2^X. Made by the first thread that needs it, as Strings.CaseTable.
Private Function PowersOfTen() As LongLong
    Dim t As LongLong, old As LongLong
    t = AtomicAdd(PowerTable, 0)
    If t <> 0 Then PowersOfTen = t: Exit Function
    t = MemAlloc((PT_LAST - PT_FIRST + 1) * 16)
    PowersFill t, 0, PT_LAST, 1, 10, 1
    PowersFill t, 0, PT_FIRST, -1, 16, 10
    old = AtomicCompareExchange(PowerTable, t, 0)
    If old <> 0 Then
        MemFree t
        t = old
    End If
    PowersOfTen = t
End Function

' From 10^First to 10^Last: each is the one before * Factor / Divisor, kept to 150 bits in 5 limbs of 30
' (and a sixth for what a step adds).
Private Sub PowersFill(ByVal T As LongLong, ByVal First As Long, ByVal Last As Long, ByVal Stp As Long, _
    ByVal Factor As Long, ByVal Divisor As Long)
    Dim r(0 To 5) As LongLong, k As Long, i As Long, c As LongLong, e As Long, unit As LongLong
    r(4) = 536870912
    e = -149
    For k = First To Last Step Stp
        MemLongLong(T + (k - PT_FIRST) * 16) = r(4) * 4294967296^ + r(3) * 4 + r(2) \ 268435456
        MemLongLong(T + (k - PT_FIRST) * 16 + 8) = e + 88
        c = 0
        For i = 0 To 4
            c = c + r(i) * Factor
            r(i) = c And 1073741823^
            c = c \ 1073741824^
        Next
        r(5) = c
        If Divisor > 1 Then
            ' 16 / 10: the 2^4 of it goes to the exponent
            e = e - 4
            c = 0
            For i = 5 To 0 Step -1
                c = c * 1073741824^ + r(i)
                r(i) = c \ Divisor
                c = c - r(i) * Divisor
            Next
        End If
        ' back to 150 bits
        unit = 1
        Do While unit <= r(5)
            unit = unit * 2
            e = e + 1
        Loop
        For i = 0 To 4
            r(i) = r(i) \ unit + (r(i + 1) And (unit - 1)) * (1073741824^ \ unit)
        Next
    Next
End Sub

' ---------------------------------------------------------------- Currency: a LongLong of 1/10000ths
' (vb6-lang/11-numbers.md). Every result is the exact one rounded once, half to even.

' A * B, two Currencies: the exact product; error 6 when it is too large.
Public Function CurMul(ByVal A As LongLong, ByVal B As LongLong) As LongLong
    Dim neg As Boolean, ah As LongLong, al As LongLong, bh As LongLong, bl As LongLong
    Dim hh As LongLong, md As LongLong, lo As LongLong, v As LongLong, q As LongLong, r As LongLong
    If A >= -2147483648^ And A <= 2147483647 And B >= -2147483648^ And B <= 2147483647 Then
        CurMul = CurToWhole(A * B)
        Exit Function
    End If
    neg = (A < 0) <> (B < 0)
    ' the magnitudes in parts of 31 bits (the high part of the smallest LongLong is 2^32)
    CurSplit A, ah, al
    CurSplit B, bh, bl
    If bh <> 0 Then
        If ah > 1048576 \ bh Then RaiseNumber 6
    End If
    lo = al * bl
    md = ah * bl + al * bh + lo \ 2147483648^
    hh = ah * bh + md \ 2147483648^
    ' (hh * 2^62 + md * 2^31 + lo) \ 10000, summed as a negative number
    q = hh \ 10000
    If q > 2 Then RaiseNumber 6
    v = q * -4611686018427387904^
    r = (hh - q * 10000) * 2147483648^ + (md And 2147483647)
    q = r \ 10000
    v = v - q * 2147483648^
    r = (r - q * 10000) * 2147483648^ + (lo And 2147483647)
    q = r \ 10000
    v = v - q
    r = r - q * 10000
    If r > 5000 Or (r = 5000 And (q And 1) <> 0) Then v = v - 1
    If neg Then CurMul = v Else CurMul = -v
End Function

Private Sub CurSplit(ByVal V As LongLong, ByRef High As LongLong, ByRef Low As LongLong)
    High = V \ 2147483648^
    Low = V - High * 2147483648^
    If V < 0 Then High = -High: Low = -Low
End Sub

' V / 10000 as a whole number, half to even: a Currency as a LongLong.
Public Function CurToWhole(ByVal V As LongLong) As LongLong
    Dim q As LongLong, r As LongLong
    q = V \ 10000
    r = V - q * 10000
    If r < 0 Then r = -r
    If r > 5000 Or (r = 5000 And (q And 1) <> 0) Then
        If V < 0 Then q = q - 1 Else q = q + 1
    End If
    CurToWhole = q
End Function

' A Double as a Currency: D * 10000 is worked out exactly; error 6 when it is too large.
Public Function CurFromDouble(ByVal D As Double) As LongLong
    Dim b As LongLong, f As LongLong, e As Long
    b = MemLongLong(VarPtr(D)) And 9223372036854775807^
    e = b \ 4503599627370496^
    ' below 2^-15 it is less than half a unit
    If e < 1008 Then Exit Function
    ' D = f * 2^(e - 1075), so D * 10000 = f * 625 * 2^(e - 1071)
    f = ((b And 4503599627370495^) + 4503599627370496^) * 625
    If e >= 1071 Then
        If e > 1072 Then RaiseNumber 6
        If e = 1072 Then f = f * 2
    Else
        f = ShiftRound(f, 1071 - e)
    End If
    If D < 0 Then CurFromDouble = -f Else CurFromDouble = f
End Function

' V / 2^S rounded half to even (V > 0, S > 0).
Private Function ShiftRound(ByVal V As LongLong, ByVal S As Long) As LongLong
    Dim unit As LongLong, u As Double, q As LongLong, r As LongLong
    If S >= 63 Then
        ' 2^63 is no LongLong: 0 or 1
        If S = 63 And V > 4611686018427387904^ Then ShiftRound = 1
        Exit Function
    End If
    ' 2^S, made as a Double
    MemLongLong(VarPtr(u)) = (1023 + S) * 4503599627370496^
    unit = u
    q = V \ unit
    r = V - q * unit
    unit = unit \ 2
    If r > unit Or (r = unit And (q And 1) <> 0) Then q = q + 1
    ShiftRound = q
End Function

' A Currency as the nearest Double.
Public Function CurToDouble(ByVal V As LongLong) As Double
    Dim q As LongLong, r As LongLong, k As LongLong
    If V >= -9007199254740992^ And V <= 9007199254740992^ Then CurToDouble = V / 10000: Exit Function
    ' more digits than a Double holds: V / 10000 * k as a whole number of 55 to 63 bits, its last bit set
    ' when there is a rest, so that turning it into a Double rounds once and rightly
    q = V \ 10000
    r = V - q * 10000
    If V < 0 Then q = -q: r = -r
    If q < 4398046511104^ Then k = 65536 Else k = 8192
    r = r * k
    q = q * k + r \ 10000
    If r Mod 10000 <> 0 Then q = q Or 1
    If V < 0 Then q = -q
    CurToDouble = q / k
End Function

' A Currency as the nearest Single.
Public Function CurToSingle(ByVal V As LongLong) As Single
    Dim d As Double, b As LongLong, p As Double, c As Long
    d = CurToDouble(V)
    b = MemLongLong(VarPtr(d))
    If (b And 536870911) = 268435456 Then
        ' halfway between two Singles, but the Currency itself may not be: d * 10000 is exact here, and
        ' says on which side it is
        p = d * 10000
        If V >= -9007199254740992^ And V <= 9007199254740992^ Then
            c = (p < V) - (p > V)
        Else
            c = (CLngLng(p) < V) - (CLngLng(p) > V)
        End If
        If V < 0 Then c = -c
        MemLongLong(VarPtr(d)) = b - c
    End If
    CurToSingle = d
End Function

' Round(V, Places) of a Currency: no places half to even, else a half away from zero; error 6 when it is
' too large.
Public Function CurRound(ByVal V As LongLong, ByVal Places As Long) As LongLong
    Dim unit As LongLong, q As LongLong, r As LongLong, i As Long
    If Places < 0 Then RaiseNumber 5
    If Places = 0 Then CurRound = CurToWhole(V) * 10000: Exit Function
    If Places >= 4 Then CurRound = V: Exit Function
    unit = 1
    For i = Places To 3
        unit = unit * 10
    Next
    q = V \ unit
    r = V - q * unit
    If r * 2 >= unit Then
        q = q + 1
    ElseIf r * -2 >= unit Then
        q = q - 1
    End If
    CurRound = q * unit
End Function

' Round(D, Places) of a Double or (IsSingle) a Single: no places half to even as VB6. With places the
' number is rounded as it is written (owner, 2026-12-26): its 15 (7) digits, a half away from zero, then
' the nearest Double or Single to that. Places that need up to 17 (9) digits round the value itself; for
' more there is nothing to round.
Public Function RoundFloat(ByVal D As Double, ByVal Places As Long, ByVal IsSingle As Boolean) As Double
    Dim b As LongLong, n As LongLong, x As Long, shown As Long, digits As Long, sig As Long, unit As LongLong, q As LongLong
    Dim i As Long, buf As LongLong, r As Double, p As Double
    If Places < 0 Or Places > 22 Then RaiseNumber 5
    RoundFloat = D
    b = MemLongLong(VarPtr(D)) And 9223372036854775807^
    If b = 0 Or b >= 9218868437227405312^ Then Exit Function
    If D >= 1E+16 Or D <= -1E+16 Then Exit Function
    If IsSingle Then shown = 7 Else shown = 15
    If Places = 0 Then
        If b >= 4841369599423283200^ Then Exit Function      ' 2^52: no fraction
        q = D
        r = q
        If D < 0 And q = 0 Then MemLongLong(VarPtr(r)) = -9223372036854775807^ - 1
        RoundFloat = r
        Exit Function
    End If
    digits = shown
    Do
        n = DoubleDigits(b, digits, x)
        sig = x + 1 + Places
        If sig <= shown Then Exit Do
        If sig = digits Then Exit Do
        If sig > shown + 2 Then Exit Function
        digits = sig
    Loop
    ' n * 10^(x + 1 - digits), the digits after the last place dropped
    If sig < 0 Then
        n = 0
    ElseIf sig < digits Then
        unit = 1
        For i = sig + 1 To digits
            unit = unit * 10
        Next
        q = n \ unit
        If (n - q * unit) * 2 >= unit Then q = q + 1
        n = q
    End If
    If Not IsSingle And n <= 9007199254740992^ Then
        ' both are exact, so the division rounds once
        p = 1
        For i = 1 To Places
            p = p * 10
        Next
        r = n / p
    Else
        buf = MemAlloc(20)
        x = 0
        q = n
        Do While q > 0
            q = q \ 10
            x = x + 1
        Loop
        For i = x - 1 To 0 Step -1
            MemByte(buf + i) = n Mod 10
            n = n \ 10
        Next
        q = x
        NumTrimAt buf, q, sig, Places
        MemLongLong(VarPtr(r)) = DigitsToDouble(buf, q, sig, IsSingle)
        MemFree buf
    End If
    If D < 0 Then r = -r
    RoundFloat = r
End Function

' The Cnt digits at Digs with Places of them after the point, for DigitsToDouble: without the zeros at the
' end, times 10^Pwr.
Private Sub NumTrimAt(ByVal Digs As LongLong, ByRef Cnt As LongLong, ByRef Pwr As Long, ByVal Places As Long)
    Dim p As LongLong
    p = -Places
    NumTrim Digs, Cnt, p
    Pwr = p
End Sub

' ---- Currency with Double, and Currency / Currency: the nearest Double to the exact result. Making the
' Currency a Double first would round twice, and 0.3@ / 0.1@ would not be 3.

' A / B, two Currencies.
Public Function CurDiv(ByVal A As LongLong, ByVal B As LongLong) As Double
    Dim n As LongLong, d As LongLong, en As Long, ed As Long
    Const EXACT As LongLong = 9007199254740992^      ' up to here a LongLong is exact as a Double
    If (A >= -EXACT And A <= EXACT And B >= -EXACT And B <= EXACT) Or A = 0 Or B = 0 Then
        CurDiv = A / B
        Exit Function
    End If
    n = CurMagnitude(A, en)
    d = CurMagnitude(B, ed)
    CurDiv = Quotient((A < 0) <> (B < 0), n, d, en - ed)
End Function

' V * D, V / D and D / V: V a Currency.
Public Function CurMulDouble(ByVal V As LongLong, ByVal D As Double) As Double
    Dim f As LongLong, e As Long, n As LongLong, en As Long, ah As LongLong, al As LongLong, bh As LongLong, bl As LongLong
    Dim t As LongLong, md As LongLong, hh As LongLong, lo As LongLong, r As LongLong, q1 As LongLong
    If V = 0 Or Not FloatParts(D, f, e) Then CurMulDouble = CurToDouble(V) * D: Exit Function
    n = CurMagnitude(V, en)
    ShiftUp n, en
    ' n * f as hh * 2^62 + md * 2^31 + lo, at least 2^113
    ah = n \ 2147483648^: al = n And 2147483647
    bh = f \ 2147483648^: bl = f And 2147483647
    lo = al * bl
    t = al * bh + lo \ 2147483648^
    md = ah * bl
    hh = ah * bh + md \ 2147483648^ + t \ 2147483648^
    md = (md And 2147483647) + (t And 2147483647)
    hh = hh + md \ 2147483648^
    ' its 10000th part, of which the highest bits are kept: hh * 2^22, the top 22 bits of q1 and the rest
    t = hh \ 10000
    r = (hh - t * 10000) * 2147483648^ + (md And 2147483647)
    q1 = r \ 10000
    r = (r - q1 * 10000) * 2147483648^ + (lo And 2147483647)
    t = t * 4194304 + q1 \ 512
    If (q1 And 511) <> 0 Or r <> 0 Then t = t Or 1
    CurMulDouble = FloatOf((V < 0) <> (D < 0), t, en + e + 40)
End Function

Public Function CurOverDouble(ByVal V As LongLong, ByVal D As Double) As Double
    Dim f As LongLong, e As Long, n As LongLong, en As Long
    If V = 0 Or Not FloatParts(D, f, e) Then CurOverDouble = CurToDouble(V) / D: Exit Function
    n = CurMagnitude(V, en)
    ' 10000 = 625 * 2^4
    CurOverDouble = Quotient((V < 0) <> (D < 0), n, f * 625, en - e - 4)
End Function

Public Function DoubleOverCur(ByVal D As Double, ByVal V As LongLong) As Double
    Dim f As LongLong, e As Long, n As LongLong, en As Long
    If V = 0 Or Not FloatParts(D, f, e) Then DoubleOverCur = D / CurToDouble(V): Exit Function
    n = CurMagnitude(V, en)
    DoubleOverCur = Quotient((V < 0) <> (D < 0), f * 625, n, e + 4 - en)
End Function

' V without its sign, as the result * 2^E (E is 1 only for the smallest LongLong).
Private Function CurMagnitude(ByVal V As LongLong, ByRef E As Long) As LongLong
    E = 0
    If V >= 0 Then
        CurMagnitude = V
    ElseIf V = -9223372036854775807^ - 1 Then
        CurMagnitude = 4611686018427387904^
        E = 1
    Else
        CurMagnitude = -V
    End If
End Function

' D without its sign as F * 2^E, F from 2^52 up to 2^53. False: 0, an infinity or no number.
Public Function FloatParts(ByVal D As Double, ByRef F As LongLong, ByRef E As Long) As Boolean
    Dim b As LongLong
    b = MemLongLong(VarPtr(D)) And 9223372036854775807^
    E = b \ 4503599627370496^
    F = b And 4503599627370495^
    If b = 0 Or E = 2047 Then Exit Function
    If E = 0 Then
        E = 1
        Do While F < 4503599627370496^
            F = F * 2
            E = E - 1
        Loop
    Else
        F = F + 4503599627370496^
    End If
    E = E - 1075
    FloatParts = True
End Function

' Makes V (> 0) at least 2^61, keeping V * 2^E.
Public Sub ShiftUp(ByRef V As LongLong, ByRef E As Long)
    If V < 1073741824 Then V = V * 2147483648^: E = E - 31
    If V < 70368744177664^ Then V = V * 32768: E = E - 15
    Do While V < 2305843009213693952^
        V = V * 2
        E = E - 1
    Loop
End Sub

' N / D * 2^E (N, D > 0) as the nearest Double.
Private Function Quotient(ByVal Neg As Boolean, ByVal N As LongLong, ByVal D As LongLong, ByVal E As Long) As Double
    Dim en As Long, ed As Long, q As LongLong, f As LongLong, r As LongLong, dh As LongLong, dl As LongLong, h As LongLong, i As Long
    ShiftUp N, en
    ShiftUp D, ed
    q = N \ D
    r = N - q * D
    ' 62 bits of the fraction, 31 at a time: h is at most 2 too large at first
    dh = D \ 2147483648^
    dl = D And 2147483647
    For i = 1 To 2
        h = r \ dh
        r = (r - h * dh) * 2147483648^ - h * dl
        Do While r < 0
            h = h - 1
            r = r + D
        Loop
        f = f * 2147483648^ + h
    Next
    q = q * 1152921504606846976^ + f \ 4
    If (f And 3) <> 0 Or r <> 0 Then q = q Or 1
    Quotient = FloatOf(Neg, q, E + en - ed - 60)
End Function

' V * 2^E as the nearest Double: V has at least 55 bits, and its last bit is set when something smaller was
' dropped, so that one rounding is right. Error 6 when it is too large.
Public Function FloatOf(ByVal Neg As Boolean, ByVal V As LongLong, ByVal E As Long) As Double
    Dim d As Double, b As LongLong, x As LongLong
    d = V
    b = MemLongLong(VarPtr(d))
    x = b \ 4503599627370496^ + E
    If x >= 2047 Then RaiseNumber 6
    If x >= 1 Then
        b = b + E * 4503599627370496^
    Else
        ' below the normal Doubles: a whole number of 2^-1074
        b = ShiftRound(V, -1074 - E)
    End If
    If Neg Then b = b Or (-9223372036854775807^ - 1)
    MemLongLong(VarPtr(d)) = b
    FloatOf = d
End Function

' -1, 0 or 1: a Currency compared with a Double, which is rounded to a Currency first (as VB6: 0.1@ = 0.1);
' beyond the Currencies it is smaller or larger than all of them. Error 6 for a Double that is no number.
Public Function CurCompare(ByVal V As LongLong, ByVal D As Double) As Long
    Dim c As LongLong
    If D > 922337203685477.5 Then
        CurCompare = -1
    ElseIf D < -922337203685477.5 Then
        CurCompare = 1
    Else
        c = CurFromDouble(D)
        If V < c Then CurCompare = -1 Else If V > c Then CurCompare = 1
    End If
End Function

' V in base 16 (DigitBits 4) or 8 (3), of the 8, 16, 32 or 64 lower bits of V; Bits 0: 32 when V fits a Long, else 64.
Public Function StrFromBits(ByVal V As LongLong, ByVal Bits As Long, ByVal DigitBits As Long) As LongLong
    Dim t As LongLong, n As Long, r As LongLong, i As Long, d As Long, mask As Long
    If Bits = 0 Then
        Bits = 64
        If V >= -2147483648^ And V <= 2147483647 Then Bits = 32
    End If
    If Bits = 32 Then V = V And 4294967295^
    If Bits = 16 Then V = V And 65535
    t = V
    Do
        n = n + 1
        t = ShiftRight(t, DigitBits)
    Loop While t <> 0
    r = StrAlloc(n * 2)
    mask = 7
    If DigitBits = 4 Then mask = 15
    For i = n - 1 To 0 Step -1
        d = V And mask
        If d > 9 Then d = d + 7
        MemInteger(r + i * 2) = 48 + d
        V = ShiftRight(V, DigitBits)
    Next
    StrFromBits = r
End Function

' A Currency as text: up to 4 decimals, no zeros at their end.
Public Function StrFromCurrency(ByVal V As LongLong) As LongLong
    Dim dec As Long, n As Long, t As LongLong, q As LongLong, d As Long, r As LongLong, i As Long, neg As Long
    dec = 4
    Do While dec > 0
        If V Mod 10 <> 0 Then Exit Do
        V = V \ 10
        dec = dec - 1
    Loop
    t = V
    Do
        n = n + 1
        t = t \ 10
    Loop While t <> 0
    If n <= dec Then n = dec + 1
    If V < 0 Then neg = 1
    If dec > 0 Then n = n + 1
    r = StrAlloc((n + neg) * 2)
    If neg <> 0 Then MemInteger(r) = 45
    For i = n + neg - 1 To neg Step -1
        If dec > 0 And i = n + neg - 1 - dec Then
            MemInteger(r + i * 2) = 46
        Else
            q = V \ 10
            d = V - q * 10
            If d < 0 Then d = -d
            MemInteger(r + i * 2) = 48 + d
            V = q
        End If
    Next
    StrFromCurrency = r
End Function

' Str's form of a number's text: a space where "-" would stand, and no "0" before the ".".
Public Function StrSpaced(ByVal S As LongLong) As LongLong
    Dim n As LongLong, r As LongLong, sign As Long, skip As Long
    n = StrLenB(S)
    sign = 32
    If MemInteger(S) = 45 Then sign = 45: skip = 2
    If n >= skip + 4 Then
        If MemInteger(S + skip) = 48 And MemInteger(S + skip + 2) = 46 Then skip = skip + 2
    End If
    r = StrAlloc(n - skip + 2)
    MemInteger(r) = sign
    MemCopy r + 2, S + skip, n - skip
    StrSpaced = r
End Function

' A String variable that takes over the string at S (S must be owned by the caller). It is not copied.
Public Function StrTake(ByVal S As LongLong) As String
    MemLongLong(VarPtr(StrTake)) = S
End Function

' ---------------------------------------------------------------- errors

Private Sub SetText(ByVal Offset As Long, ByVal Text As String)
    Dim tb As LongLong, old As LongLong, nw As LongLong
    tb = ThreadBlock
    nw = StrCopy(StrPtr(Text))
    old = MemLongLong(tb + Offset)
    MemLongLong(tb + Offset) = nw
    StrFree old
End Sub

' Sets Err (a new number always brings its own text unless one is given; owner, 2026-12-26).
Public Sub ErrSet(ByVal Number As Long, ByVal Source As String, ByVal Description As String)
    MemLong(ThreadBlock + TB_NUMBER) = Number
    If Description = "" Then Description = ErrorText(Number)
    If Source = "" Then Source = ProjectNameText
    SetText TB_DESCRIPTION, Description
    SetText TB_SOURCE, Source
    LastErrorSet Number, Source, Description
End Sub

Private Sub LastErrorSet(ByVal Number As Long, Source As String, Description As String)
    MemLong(ThreadBlock + TB_LASTNUMBER) = Number
    SetText TB_LASTSOURCE, Source
    SetText TB_LASTDESCRIPTION, Description
End Sub

Public Function LastErrorNumber() As Long
    LastErrorNumber = MemLong(ThreadBlock + TB_LASTNUMBER)
End Function

Public Function LastErrorSource() As String
    LastErrorSource = StrTake(StrCopy(MemLongLong(ThreadBlock + TB_LASTSOURCE)))
End Function

Public Function LastErrorDescription() As String
    LastErrorDescription = StrTake(StrCopy(MemLongLong(ThreadBlock + TB_LASTDESCRIPTION)))
End Function

Public Function ErrLine() As Long
    ErrLine = MemLong(ThreadBlock + TB_ERL)
End Function

' A run-time error found by the code the compiler makes (6 overflow, 11 division by zero ...).
Public Sub RaiseNumber(ByVal Number As Long)
    ErrSet Number, "", ""
    RaisePending
End Sub

' The Error statement: 1 to 65535, else error 5.
Public Sub ErrorStatement(ByVal Number As Long)
    If Number < 1 Or Number > 65535 Then
        ErrSet 5, "", ""
    Else
        ErrSet Number, "", ""
    End If
    RaisePending
End Sub

' The clear of On Error, Resume and Exit from a handler: Number and HelpContext 0, Source, Description
' and HelpFile empty; LastDllError stays (measured in VB6; vb6-lang/14-interaction-info-errors.md "Clear").
Public Sub ErrClear()
    Dim tb As LongLong
    tb = ThreadBlock
    MemLong(tb + TB_NUMBER) = 0
    MemLong(tb + TB_HELPCONTEXT) = 0
    MemLong(tb + TB_ERL) = 0
    StrFree MemLongLong(tb + TB_DESCRIPTION)
    MemLongLong(tb + TB_DESCRIPTION) = 0
    StrFree MemLongLong(tb + TB_SOURCE)
    MemLongLong(tb + TB_SOURCE) = 0
    StrFree MemLongLong(tb + TB_HELPFILE)
    MemLongLong(tb + TB_HELPFILE) = 0
End Sub

' Err.Clear: the same, and LastDllError 0 (measured in VB6).
Public Sub ErrClearMethod()
    ErrClear
    MemLong(ThreadBlock + TB_LASTDLLERROR) = 0
End Sub

' Err.Raise. Source not given: the one set before, else the project's name. Description not given: the
' standard text for the number (owner, 2026-12-26). HelpFile and HelpContext not given: kept.
Public Sub ErrRaise(ByVal Number As Long, ByVal Source As String, ByVal Description As String, _
    ByVal HelpFile As String, ByVal HelpContext As Long, ByVal HasDescription As Boolean, ByVal HasHelpContext As Boolean)
    Dim tb As LongLong
    If Number = 0 Or Number > 65535 Then RaiseNumber 5
    tb = ThreadBlock
    If Source = "" Then Source = ErrSource()
    If Source = "" Then Source = ProjectNameText
    If Not HasDescription Then Description = ErrorText(Number)
    MemLong(tb + TB_NUMBER) = Number
    SetText TB_DESCRIPTION, Description
    SetText TB_SOURCE, Source
    If HelpFile <> "" Then SetText TB_HELPFILE, HelpFile
    If HasHelpContext Then MemLong(tb + TB_HELPCONTEXT) = HelpContext
    LastErrorSet Number, Source, Description
    RaisePending
End Sub

Public Function ErrNumber() As Long
    ErrNumber = MemLong(ThreadBlock + TB_NUMBER)
End Function

' Err.Number = Value: above 65535 is error 5; a different number brings its own text (owner,
' 2026-12-26); nothing else changes.
Public Sub ErrNumberLet(ByVal Value As Long)
    If Value > 65535 Then RaiseNumber 5
    If Value <> MemLong(ThreadBlock + TB_NUMBER) Then
        MemLong(ThreadBlock + TB_NUMBER) = Value
        SetText TB_DESCRIPTION, ErrorText(Value)
    End If
End Sub

Public Function ErrDescription() As String
    ErrDescription = StrTake(StrCopy(MemLongLong(ThreadBlock + TB_DESCRIPTION)))
End Function

Public Sub ErrDescriptionLet(ByVal Value As String)
    SetText TB_DESCRIPTION, Value
End Sub

Public Function ErrSource() As String
    ErrSource = StrTake(StrCopy(MemLongLong(ThreadBlock + TB_SOURCE)))
End Function

Public Sub ErrSourceLet(ByVal Value As String)
    SetText TB_SOURCE, Value
End Sub

Public Function ErrHelpFile() As String
    ErrHelpFile = StrTake(StrCopy(MemLongLong(ThreadBlock + TB_HELPFILE)))
End Function

Public Sub ErrHelpFileLet(ByVal Value As String)
    SetText TB_HELPFILE, Value
End Sub

Public Function ErrHelpContext() As Long
    ErrHelpContext = MemLong(ThreadBlock + TB_HELPCONTEXT)
End Function

Public Sub ErrHelpContextLet(ByVal Value As Long)
    MemLong(ThreadBlock + TB_HELPCONTEXT) = Value
End Sub

Public Function ErrLastDllError() As Long
    ErrLastDllError = MemLong(ThreadBlock + TB_LASTDLLERROR)
End Function

' (ERROR_TEXTS holds them.)
Public Function ErrorText(ByVal Number As Long) As String
    Dim at As LongLong, c As Long, n As Long, start As LongLong
    If Number = 0 Then Exit Function
    If Number < 0 Then ErrorText = "Automation error": Exit Function
    at = StrPtr(ERROR_TEXTS)
    Do While MemInteger(at) <> 0
        n = 0
        c = MemInteger(at)
        Do While c >= 48 And c <= 57
            n = n * 10 + c - 48
            at = at + 2
            c = MemInteger(at)
        Loop
        start = at
        Do While MemInteger(at) <> 124
            at = at + 2
        Loop
        If n = Number Then Exit Do
        at = at + 2
    Loop
    If MemInteger(at) = 0 Then ErrorText = "Application-defined or object-defined error": Exit Function
    MemLongLong(VarPtr(ErrorText)) = StrAlloc(at - start)
    MemCopy MemLongLong(VarPtr(ErrorText)), start, at - start
End Function

' Lives.LastWords, in a program that shows its controls to the IDE's designer: it tells the IDE instead of showing a box.
Public LiveLast As LongLong
Public LiveFolder As String                  ' the project's folder with its mark at the end: App.Path, and where its components are
Public LiveApplied As LongLong              ' and Lives.PagesApplied: Apply of a dialog of property pages

' The program's last word on an error nobody handled: "Run-time error 5: ..." to standard error, or
' VB6's box in a program without one (owner, 2026-12-26).
' Stop (compiler/DESIGN.md "Stop"): the message VB6 shows in a compiled program; the caller then ends
' the program as End does.
Public Sub StopMessage()
    ShowError "Stop statement encountered", "Stop statement encountered"
End Sub

Public Sub ReportUnhandled()
    ErrorShow ErrNumber(), ErrDescription()
End Sub

Private Sub ErrorShow(ByVal Number As Long, ByVal Description As String)
    ShowError "Run-time error " & Number & ": " & Description, "Run-time error '" & Number & "':" & vbCrLf & vbCrLf & Description
End Sub

' A program made for unattended use shows no box: its text goes to the log, as MsgBox's.
Public Sub ShowError(ByVal LineText As String, ByVal BoxText As String)
    If ProjectLive <> 0 Then If LiveLast <> 0 Then ObjDefault LiveLast, StrPtr(LineText), 0: Exit Sub
    If ProjectUnattended <> 0 Then
        If Not SysHasStdErr() Then LogLastWords BoxText: Exit Sub
    End If
    SysShowError LineText, BoxText
End Sub

' ---------------------------------------------------------------- random numbers
' VB6's generator (vb6-lang/11-numbers.md "Rnd"): the seed has 24 bits, a number is seed / 2^24.

Public Function RndNext(ByVal Number As Single) As Single
    Dim p As LongLong, s As LongLong, b As LongLong
    p = ThreadBlock + TB_SEED
    s = MemLong(p)
    If Number < 0 Then
        ' the same argument always gives the same number
        b = MemLong(VarPtr(Number)) And 4294967295^
        s = (b + b \ 16777216) And 16777215
    End If
    If Number <> 0 Then
        s = (s * 16598013 + 12820163) And 16777215
        MemLong(p) = s
    End If
    RndNext = s / 16777216
End Function

' Randomize Number: 16 bits made of the upper half of the Double replace bits 8 to 23 of the seed.
Public Sub RndSeed(ByVal Number As Double)
    RndMix MemLong(VarPtr(Number) + 4) And 4294967295^
End Sub

' Randomize without a number: the bits of the time of day as a Single.
Public Sub RndSeedTimer()
    Dim t As Single
    t = SysTimeOfDay() / 1000
    RndMix MemLong(VarPtr(t)) And 4294967295^
End Sub

Private Sub RndMix(ByVal T As LongLong)
    Dim p As LongLong
    p = ThreadBlock + TB_SEED
    MemLong(p) = (MemLong(p) And 255) Or ((T \ 65536 Xor T) And 65535) * 256
End Sub

' ---------------------------------------------------------------- threads and the program

Private Function ThreadBlockNew() As LongLong
    Dim p As LongLong
    p = SysBlockNew(TB_SIZE + ProjectThreadBytes)      ' the program's PerThread variables follow (CodeGen.ModuleVarRef)
    If p <> 0 Then
        MemLong(p + TB_SEED) = 327680                  ' VB6's first seed, &H50000
        StackLimits p
    End If
    ThreadBlockNew = p
End Function

' ---- out of stack space (compiler/DESIGN.md "Out of stack space")

Private Sub StackLimits(ByVal Block As LongLong)
    Dim last As LongLong, top As LongLong, kept As LongLong
    SysStack last, top
    kept = (top - last) \ 2
    If kept > STACK_KEPT Then kept = STACK_KEPT
    MemLongLong(Block + TB_STACKEND) = last
    MemLongLong(Block + TB_LOWEST) = last + kept \ 2
    MemLongLong(Block + TB_LIMIT) = last + kept
End Sub

' A procedure starts below the thread's limit: error 28; not when the program runs it on another stack (a coroutine's).
Public Sub StackOut()
    If StackIsOther() Then Exit Sub
    RaiseNumber 28
End Sub

' Error 28 when less than Bytes are left above the limit.
Public Sub StackRoom(ByVal Bytes As LongLong)
    Dim at As LongLong
    at = VarPtr(at)
    If at - Bytes < MemLongLong(ThreadBlock + TB_LIMIT) Then If Not StackIsOther() Then RaiseNumber 28
End Sub

Private Function StackIsOther() As Boolean
    Dim at As LongLong
    at = VarPtr(at)
    StackIsOther = at < MemLongLong(ThreadBlock + TB_STACKEND) Or at > MemLongLong(ThreadBlock + TB_LIMIT) + 65536
End Function

' Less is left than an array or a Type in it may need to be copied.
Public Function StackIsLow() As Boolean
    Dim at As LongLong
    at = VarPtr(at)
    If at < MemLongLong(ThreadBlock + TB_LIMIT) Then StackIsLow = Not StackIsOther()
End Function

' ---- a fault: a wild pointer, or code that does not look at the limit has used all of the stack
' SysFaultStart lets the system call SysWin's or SysLin's OnFault. It only writes the text down here and changes where the thread goes
' on: at FaultEnd, on a good stack, not inside the system's handler, which has little of it. No memory is asked for on this way: the
' fault may have been in the middle of that.

Private FaultRoom As LongLong              ' the text: +0 in bytes, +256 its length in bytes and +264 its units, as a String is kept
Private FaultLength As Long
Private FaultCount As Long
Private FaultThread As Long

Public Sub FaultReady()
    FaultRoom = SysAlloc(1024)
End Sub

' The first fault: True; one more while its text is shown ends the program (on the same thread), or its thread waits for the end.
Public Function FaultFirst() As Boolean
    If AtomicAdd(FaultCount, 1) = 1 Then FaultThread = SysThreadId(): FaultFirst = True: Exit Function
    If FaultThread = SysThreadId() Then SysAbandon
    Do
        SysPause
    Loop
End Function

' The text for a fault of the instruction at Address. Access: the address it wanted to reach, -1: not known. Sp: the stack pointer;
' gives the one to go on with.
Public Function FaultNote(ByVal Address As LongLong, ByVal Access As LongLong, ByVal Sp As LongLong, ByVal NoStack As Boolean) As LongLong
    Dim last As LongLong, room As LongLong
    last = MemLongLong(ThreadBlock + TB_STACKEND)
    FaultLength = 0
    If NoStack Or (Sp > last - 131072 And Sp < last + 131072) Then
        FaultPut StrPtr("Run-time error 28: Out of stack space")
        room = (MemLongLong(ThreadBlock + TB_LIMIT) - last) * 3
        Sp = last + room
    Else
        FaultPut StrPtr("Fatal error at address ")
        FaultPutHex Address
        If Access <> -1 Then
            FaultPut StrPtr(" (access to address ")
            FaultPutHex Access
            FaultPut StrPtr(")")
        End If
    End If
    MemLongLong(FaultRoom + 256) = FaultLength * 2
    FaultNote = ((Sp - 512) And Not 15^) - 8
End Function

Private Sub FaultPut(ByVal S As LongLong)
    Dim k As LongLong
    For k = 0 To StrLenB(S) - 2 Step 2
        FaultPutUnit MemInteger(S + k)
    Next
End Sub

Private Sub FaultPutHex(ByVal Value As LongLong)
    Dim k As Long, d As Long
    For k = 60 To 0 Step -4
        d = CLng(ShiftRight(Value, k) And 15)
        If d < 10 Then FaultPutUnit 48 + d Else FaultPutUnit 55 + d
    Next
End Sub

Private Sub FaultPutUnit(ByVal Unit As Integer)
    MemByte(FaultRoom + FaultLength) = Unit
    MemInteger(FaultRoom + 264 + FaultLength * 2) = Unit
    FaultLength = FaultLength + 1
End Sub

' Where the thread goes on after a fault.
Public Sub FaultEnd()
    If ConsoleAtExit <> 0 Then ObjDefault ConsoleAtExit, 0, 0
    If ProjectLive <> 0 Then If LiveLast <> 0 Then ObjDefault LiveLast, FaultRoom + 264, 0: SysAbandon
    SysShowFault FaultRoom, FaultLength, FaultRoom + 264
    SysAbandon
End Sub

' Item is to be freed and little stack is left: an object whose count is 0, an array (its address + 1) or a Type of a
' Variant (its address + 2, its type info in the 8 bytes before it). What it holds is not
' freed inside it, however long the chain, but waits here, and the first call frees all that waits. What one item brings in comes
' before what waited already, so Class_Terminate runs in the order it has without this.
' The link to the next one is in the object's count, as a negative number (an object that is being destroyed has none: ObjTryAddRef),
' in the array's number of locks and in the Type's count.
Public Sub ObjLater(ByVal Item As LongLong)
    Dim tb As LongLong, place As LongLong, outer As LongLong
    tb = ThreadBlock
    If MemLongLong(tb + TB_FREEING) <> 0 Then
        place = MemLongLong(tb + TB_PLACE)
        If place = 0 Then
            LinkLater Item, MemLongLong(tb + TB_WAITING)
            MemLongLong(tb + TB_WAITING) = Item
        Else
            LinkLater Item, NextLater(place)
            LinkLater place, Item
        End If
        MemLongLong(tb + TB_PLACE) = Item
        Exit Sub
    End If
    Do While Item <> 0
        MemLongLong(tb + TB_PLACE) = 0
        If (Item And 1) <> 0 Then
            MemLongLong(tb + TB_FREEING) = 1
            ArrFreeNow Item - 1
        ElseIf (Item And 2) <> 0 Then
            MemLongLong(tb + TB_FREEING) = 1
            RecFreeNow Item - 2, MemLongLong(Item - 2 - 8)
        Else
            MemLongLong(tb + TB_FREEING) = 2
            MemLongLong(Item + 8) = 1
            ObjRelease Item
            MemLongLong(tb + TB_FREEING) = 1
        End If
        Item = MemLongLong(tb + TB_WAITING)
        If Item <> 0 Then MemLongLong(tb + TB_WAITING) = NextLater(Item): LinkLater Item, 0
    Loop
    MemLongLong(tb + TB_PLACE) = 0
    MemLongLong(tb + TB_FREEING) = 0
End Sub

Private Function NextLater(ByVal Item As LongLong) As LongLong
    NextLater = -MemLongLong(LinkOf(Item))
End Function

Private Sub LinkLater(ByVal Item As LongLong, ByVal Following As LongLong)
    MemLongLong(LinkOf(Item)) = -Following
End Sub

Private Function LinkOf(ByVal Item As LongLong) As LongLong
    If (Item And 1) <> 0 Then
        LinkOf = Item - 1 + AD_LOCKS
    ElseIf (Item And 2) <> 0 Then
        LinkOf = Item - 2 - 16
    Else
        LinkOf = Item + 8
    End If
End Function

Private Sub ThreadBlockFree(ByVal Block As LongLong)
    StrFree MemLongLong(Block + TB_DESCRIPTION)
    StrFree MemLongLong(Block + TB_SOURCE)
    StrFree MemLongLong(Block + TB_HELPFILE)
    StrFree MemLongLong(Block + TB_DIRLIST)
    StrFree MemLongLong(Block + TB_LASTSOURCE)
    StrFree MemLongLong(Block + TB_LASTDESCRIPTION)
    SysBlockFree Block
End Sub

' Called by the program's entry (without a thread block yet).
Public Function ProgramStart(ByVal Argc As LongLong, ByVal Argv As LongLong) As LongLong
    Dim tb As LongLong
    SysStart Argc, Argv
    tb = ThreadBlockNew()
    If tb = 0 Then SysExit 1
    MemLong(tb + TB_COM) = 2
    ProgramStart = tb
End Function

' The start of a component (CodeGen.ComponentEntry), on a thread of the program that uses it, without a thread block yet. Objects: where
' the number of the component's objects is.
Public Function ServerStart(ByVal Instance As LongLong, ByVal Destructor As LongLong, ByVal Objects As LongLong, ByVal Argc As LongLong, _
    ByVal Argv As LongLong) As LongLong
    SysOwnHeap
    SysStart Argc, Argv
    ServeInstance = Instance
    ServeObjects = Objects
    SysTlsStart Destructor
    ServerStart = CallbackBlock()
End Function

' Called by the entry after ProgramStart: the thread's slot, with Destructor (@ube.threadgone, which
' calls ForeignEnd), and the first thread's block in it.
Public Sub TlsStart(ByVal Destructor As LongLong)
    SysTlsStart Destructor
    SysTlsSet ThreadBlock
    FaultReady
    SysFaultStart
    SysThreadReady
End Sub

' The first thing an AddressOf thunk does (called without a thread block: nothing here may raise an
' error): the thread's block; a thread UBE did not start gets one, freed when it ends (ForeignEnd).
Public Function CallbackBlock() As LongLong
    Dim tb As LongLong
    tb = SysTlsGet()
    If tb = 0 Then
        tb = ThreadBlockNew()
        If tb = 0 Then SysExit 1
        MemLong(tb + TB_FOREIGN) = 1
        SysTlsSet tb
        If ProjectHomes Then
            If ServeThread <> 0 Then ObjDefault ServeThread, 0, 0
        End If
    End If
    CallbackBlock = tb
End Function

' The same for the functions of a library that the system calls (CodeGen.ComponentEntry): no code of the library runs for that, so its Main has time.
Public Function ServerBlock() As LongLong
    Dim tb As LongLong
    tb = SysTlsGet()
    If tb = 0 Then
        tb = ThreadBlockNew()
        If tb = 0 Then SysExit 1
        MemLong(tb + TB_FOREIGN) = 1
        SysTlsSet tb
    End If
    ServerBlock = tb
End Function

' A thread ends whose slot holds a block: frees it when CallbackBlock made it (UBE's own threads empty
' their slot in ThreadExit; the first thread's block lives until the program ends).
Public Sub ForeignEnd()
    Dim k As Long
    If MemLong(ThreadBlock + TB_FOREIGN) <> 1 Then Exit Sub
    If ProjectHomes Then
        ' (the library leaves memory: what the threads have goes with its heap)
        If ServeInstance <> 0 And ServeThread = 0 Then Exit Sub
        ' (what ends now may call thunks, which look for the block)
        SysTlsSet ThreadBlock
        If ServeThread <> 0 Then ObjDefault ServeThread, 1, 0
        SysTlsSet 0
        ' (the whole process ends, and no code of objects may run any more)
        If ServeInstance <> 0 And ServeThread = 0 Then Exit Sub
    End If
    k = ProjectThreadEnd      ' frees what the PerThread variables hold
    ThreadBlockFree ThreadBlock
End Sub

' What the PerThread variables of this thread hold is freed before the thread ends: while it still has COM.
Public Sub ThreadVarsDone()
    Dim k As Long
    k = ProjectThreadEnd
End Sub

' The same, and the program's own are as in a new thread: this one may come back (SysServe.HereEnd).
Public Sub ThreadVarsNew()
    ThreadVarsDone
    If ProjectOwnThreadBytes > 0 Then MemZero ThreadBlock + TB_SIZE, ProjectOwnThreadBytes
End Sub

' After Main: an unhandled error is reported and ends the program; after a normal end the program runs on while a form
' is loaded, and waits for its threads. Then the entry runs Class_Terminate of every object still alive (ObjTakeNewest).
Public Sub ProgramWait(ByVal Status As Long)
    If Status = 1 Then
        ReportUnhandled
        EndProgram 1
    End If
    If Status = 0 Then
        If ServeLoop <> 0 Then
            ObjDefault ServeLoop, 0, 0
        ElseIf FormLoop <> 0 Then
            ObjDefault FormLoop, 0, 0
        End If
        If ProjectCarried Then CarryEnd Else ThreadsWaitAll
    End If
End Sub

' Status: what Main returned with (0, 1 an unhandled error, 2 End). The exit code is Main's value when
' Main is a Function, else App.ExitCode; 1 after an unhandled error (owner, 2026-12-26).
Public Sub ProgramEnd(ByVal Status As Long, ByVal ExitCode As Long, ByVal IsFunction As Long)
    If Status = 1 Then
        ReportUnhandled
        EndProgram 1
    End If
    If IsFunction <> 0 And Status = 0 Then AppExitCode = 0: EndProgram ExitCode
    EndProgram 0
End Sub

' A block for CallNew with room for Count Variants, all Empty.
Public Function ThreadArgs(ByVal Count As LongLong) As LongLong
    ThreadArgs = MemAlloc(TA_ARGS + 24 * Count)
    MemLongLong(ThreadArgs + TA_COUNT) = Count
End Function

' Frees the block with the arguments that are left in it.
Public Sub ThreadArgsFree(ByVal Block As LongLong)
    Dim k As LongLong
    For k = 0 To MemLongLong(Block + TA_COUNT) - 1
        VarFree Block + TA_ARGS + 24 * k
    Next
    MemFree Block
End Sub

' Threads that CallNew started still run.
Public Function ThreadsRunning() As Boolean
    SysLockEnter ThreadListLock
    ThreadsReap
    ThreadsRunning = (ThreadList <> 0)
    SysLockLeave ThreadListLock
End Function

' CallNew: starts the thread and keeps its handle, so the end of the program can wait for it. Block's
' first 8 bytes get the thread record; the Thread object is the value of CallNew. The target's result will be of the Variant
' type Word (0 for a Sub or a Variant) with the type info Info.
Public Function ThreadStart(ByVal Entry As LongLong, ByVal Block As LongLong, ByVal Word As LongLong, ByVal Info As LongLong) As Thread
    Dim h As LongLong, node As LongLong, rec As LongLong, t As Thread, k As Long
    On Error GoTo Failed
    ' Until the thread is started the record counts as ended (state 1), so that if anything here fails
    ' (out of memory) releasing t frees the record.
    Set t = New Thread
    rec = MemAlloc(TR_SIZE)
    MemLong(rec + TR_STATE) = 1
    t.Attach rec
    If Word = 36 Then MemLongLong(rec + TR_RESULT + 8) = RecAlloc(Info)      ' a Type: the target fills it
    MemLongLong(rec + TR_RESULT) = Word
    MemLongLong(rec + TR_RESULT + 16) = Info
    node = MemAlloc(24)
    MemLongLong(Block) = rec
    MemLong(rec + TR_STATE) = 0
    If ProjectCarried Then
        AtomicAdd ThreadsLive, 1
        If CrossProc <> 0 Then k = ComCall(CrossProc, -1, CROSS_GIVE, 0, Block, 0)
    End If
    h = SysThreadCreate(Entry, Block)
    If h = 0 Then
        If ProjectCarried Then
            AtomicAdd ThreadsLive, -1
            If CrossProc <> 0 Then k = ComCall(CrossProc, -1, CROSS_ARRIVE, 0, Block, 0)
        End If
        MemFree node
        MemLong(rec + TR_STATE) = 1       ' as if it had ended: the record goes with the object
        RaiseNumber 7
    End If
    MemLongLong(node) = h
    MemLongLong(node + 16) = rec
    SysLockEnter ThreadListLock
    MemLongLong(node + 8) = ThreadList
    ThreadList = node
    ThreadsReap
    SysLockLeave ThreadListLock
    Set ThreadStart = t
    Exit Function
Failed:
    ThreadArgsFree Block
    RaisePending
End Function

' The end of the program does not wait for this thread any more. (Its node is the first one with this record: older ones are of threads that ended.)
Public Sub ThreadLetGo(ByVal Rec As LongLong)
    Dim prev As LongLong, node As LongLong
    SysLockEnter ThreadListLock
    node = ThreadList
    Do While node <> 0
        If MemLongLong(node + 16) = Rec Then Exit Do
        prev = node
        node = MemLongLong(node + 8)
    Loop
    If node <> 0 Then
        If prev = 0 Then ThreadList = MemLongLong(node + 8) Else MemLongLong(prev + 8) = MemLongLong(node + 8)
    End If
    SysLockLeave ThreadListLock
    If node = 0 Then Exit Sub
    SysThreadForget MemLongLong(node)
    MemFree node
End Sub

' Thread.Wait: True when the thread has ended (the first Wait raises the error that ended it), False when
' Milliseconds ran out first; -1 waits as long as it takes.
Public Function ThreadRecWait(ByVal Rec As LongLong, ByVal Milliseconds As Long) As Boolean
    If Milliseconds < -1 Then RaiseNumber 5
    If ProjectCarried Then
        If Not WaitWhile(Rec + TR_STATE, 0, Milliseconds, WAIT_THREAD, ThreadRecId(Rec)) Then Exit Function
    Else
        If Not SysWaitWhile(Rec + TR_STATE, 0, Milliseconds) Then Exit Function
    End If
    ThreadRecWait = True
    If MemLong(Rec + TR_NUMBER) <> 0 Then
        If AtomicExchange(MemLong(Rec + TR_TAKEN), 1) = 0 Then
            ErrRaise MemLong(Rec + TR_NUMBER), StrTake(StrCopy(MemLongLong(Rec + TR_SOURCE))), _
                StrTake(StrCopy(MemLongLong(Rec + TR_DESCRIPTION))), "", 0, True, False
        End If
    End If
End Function

Public Function ThreadRecRunning(ByVal Rec As LongLong) As Boolean
    ThreadRecRunning = (AtomicAdd(MemLong(Rec + TR_STATE), 0) And 1) = 0
End Function

' The thread's id; the thread writes it first thing, so this waits only that long.
Public Function ThreadRecId(ByVal Rec As LongLong) As Long
    Dim ok As Boolean
    ok = SysWaitWhile(Rec + TR_ID, 0, -1)
    ThreadRecId = AtomicAdd(MemLong(Rec + TR_ID), 0)
End Function

' Thread.Result: a copy of what the thread's Function gave; Empty while it runs, after an error and for a Sub.
Public Sub ThreadRecResult(ByVal Rec As LongLong, ByVal Out As LongLong)
    If Not ThreadRecRunning(Rec) Then VarCopy Out, Rec + TR_RESULT
End Sub

' The Thread object is gone. When the thread has ended too, the record goes.
Public Sub ThreadRecRelease(ByVal Rec As LongLong)
    Dim was As Long
    If ProjectHomes Then
        ' (it failed, and only its forms are still there. Either this or ThreadExit sees what the other one wrote)
        was = AtomicExchange(MemLong(Rec + TR_GONE), 1)
        If AtomicAdd(MemLong(Rec + TR_FAILED), 0) <> 0 Then ThreadRecReport Rec
    End If
    If AtomicAdd(MemLong(Rec + TR_STATE), 2) = 3 Then ThreadRecEnd Rec
End Sub

' Both sides are done with the record. An error nobody waited for is reported and ends the program
' (03-threads.md "Errors in threads").
Private Sub ThreadRecEnd(ByVal Rec As LongLong)
    If MemLong(Rec + TR_NUMBER) <> 0 Then ThreadRecReport Rec
    StrFree MemLongLong(Rec + TR_SOURCE)
    StrFree MemLongLong(Rec + TR_DESCRIPTION)
    VarFree Rec + TR_RESULT
    MemFree Rec
End Sub

' Nobody can wait for the thread whose error that is: unless a Wait had it, it is reported, once, and ends the program.
Private Sub ThreadRecReport(ByVal Rec As LongLong)
    If AtomicExchange(MemLong(Rec + TR_TAKEN), 1) <> 0 Then Exit Sub
    ErrorShow MemLong(Rec + TR_NUMBER), StrTake(StrCopy(MemLongLong(Rec + TR_DESCRIPTION)))
    EndProgram 1
End Sub

' Takes finished threads off the list and gives back what they held (called with the lock held), so a
' program that starts many threads keeps only the running ones.
Private Sub ThreadsReap()
    Dim prev As LongLong, node As LongLong, nxt As LongLong
    node = ThreadList
    Do While node <> 0
        nxt = MemLongLong(node + 8)
        If SysThreadDone(MemLongLong(node)) Then
            SysThreadClose MemLongLong(node)
            If prev = 0 Then
                ThreadList = nxt
            Else
                MemLongLong(prev + 8) = nxt
            End If
            MemFree node
        Else
            prev = node
        End If
        node = nxt
    Loop
End Sub

' The first thing a new thread does: its own thread block, and its id in the record (called before the
' thread has a block: nothing here may raise an error).
Public Function ThreadEnter(ByVal Block As LongLong) As LongLong
    Dim tb As LongLong, rec As LongLong, id As Long
    tb = ThreadBlockNew()
    If tb = 0 Then SysExit 1
    SysThreadReady
    rec = MemLongLong(Block)
    id = AtomicExchange(MemLong(rec + TR_ID), SysThreadId())
    SysWakeAll rec + TR_ID
    SysTlsSet tb
    If ProjectCarried Then If CrossProc <> 0 Then id = ComCall(CrossProc, -1, CROSS_ARRIVE, 0, Block, 0)
    ThreadEnter = tb
End Function

' The last thing a thread does. An unhandled error is kept for the Thread object's first Wait; when
' nobody can wait for it any more it is reported and ends the program, as in an event procedure
' (vb6-lang/03-threads.md "Errors in threads"). End on any thread ends the program at once.
Public Sub ThreadExit(ByVal Status As Long, ByVal Block As LongLong)
    Dim rec As LongLong, k As Long, again As LongLong
    rec = MemLongLong(Block)
    If Status = 2 Then EndProgram 0
    If ProjectCarried Then If Status = 0 Then VarFreed rec + TR_RESULT
    If Status = 1 Then
        MemLong(rec + TR_NUMBER) = MemLong(ThreadBlock + TB_NUMBER)
        MemLongLong(rec + TR_SOURCE) = StrCopy(MemLongLong(ThreadBlock + TB_SOURCE))
        MemLongLong(rec + TR_DESCRIPTION) = StrCopy(MemLongLong(ThreadBlock + TB_DESCRIPTION))
        If MemLong(rec + TR_NUMBER) = 0 Then MemLong(rec + TR_NUMBER) = 5
        VarFree rec + TR_RESULT
        If ProjectHomes Then
            ' (now: its forms may stay open for long. When somebody lets the Thread object go meanwhile, that is where it is reported)
            k = AtomicExchange(MemLong(rec + TR_FAILED), 1)
            If AtomicAdd(MemLong(rec + TR_GONE), 0) <> 0 Then ThreadRecReport rec
        End If
    End If
    If ProjectHomes Then
        ' (its forms are its own: it stays until they are closed, then its variables go, and last the hidden window)
        Do
            If FormLoop <> 0 Then ObjDefault FormLoop, 0, 0
            If ProjectCarried Then CarryLeave
            k = ProjectThreadEnd
            ' (Class_Terminate of an object that went with them may have loaded a form)
            again = 0
            If ProjectCarried Then again = HomeNumber
        Loop While again <> 0
        If GuiAtEnd <> 0 Then k = ComCall(GuiAtEnd, -1, 0, 0)
    End If
    k = ProjectThreadEnd      ' frees what the PerThread variables hold
    ThreadArgsFree Block      ' before a Wait returns: what the arguments held is gone then
    If ProjectCarried Then If CrossProc <> 0 Then k = ComCall(CrossProc, -1, CROSS_LEFT, 0, 0, 0)
    ' After the add a waiter may return and let the record go before the wake below runs; the wake
    ' then names freed memory. WaitOnAddress and FUTEX_WAKE use the address only as a key and never
    ' read it, so at worst a later wait on that memory wakes once early, and every wait loop checks
    ' its condition again.
    If AtomicAdd(MemLong(rec + TR_STATE), 1) = 3 Then
        ThreadRecEnd rec
    Else
        If ProjectCarried Then WakeAll rec + TR_STATE Else SysWakeAll rec + TR_STATE
    End If
    If ProjectCarried Then If AtomicAdd(ThreadsLive, -1) = 0 Then WakeAll VarPtr(ThreadsLive)
    SysTlsSet 0
    SysThreadLeave
    ThreadBlockFree ThreadBlock
End Sub

' (for Carry.CarryEnd)
Public Sub ThreadsWait()
    ThreadsWaitAll
End Sub

' Waits until every thread the program started has ended, also threads started meanwhile.
Private Sub ThreadsWaitAll()
    Dim node As LongLong
    Do
        SysLockEnter ThreadListLock
        node = ThreadList
        If node <> 0 Then ThreadList = MemLongLong(node + 8)
        SysLockLeave ThreadListLock
        If node = 0 Then Exit Do
        SysThreadWait MemLongLong(node)
        SysThreadClose MemLongLong(node)
        MemFree node
    Loop
End Sub

' ---------------------------------------------------------------- objects
' The layout is in compiler/DESIGN.md "Objects": +0 vtable, +8 count, +16 next, +24 previous (the live
' list), +32 flags (1: Class_Terminate has run or must not run). A vtable's [-2] is the class info,
' [-1] the distance of its pointer from the object's start. The class info has the class's interfaces
' from +48 on: (class info, offset) pairs, their number at +32; at +40 the procedure that gives the default
' value (Variants.VarDefault), or 0.

' A new object joins the live list (only classes with Class_Terminate do).
Public Sub ObjTrack(ByVal Obj As LongLong)
    SysLockEnter LiveLock
    MemLongLong(Obj + 24) = 0
    MemLongLong(Obj + 16) = LiveHead
    If LiveHead <> 0 Then MemLongLong(LiveHead + 24) = Obj
    LiveHead = Obj
    SysLockLeave LiveLock
End Sub

' The same for an object of a std-lib class. At the end of the program these are ended after every
' object of the program, so a program's Class_Terminate finds the std-lib objects it holds working.
Public Sub ObjTrackLibrary(ByVal Obj As LongLong)
    SysLockEnter LiveLock
    MemLongLong(Obj + 24) = 0
    MemLongLong(Obj + 16) = LibraryHead
    If LibraryHead <> 0 Then MemLongLong(LibraryHead + 24) = Obj
    LibraryHead = Obj
    SysLockLeave LiveLock
End Sub

Public Sub ObjUntrack(ByVal Obj As LongLong)
    SysLockEnter LiveLock
    Unlink Obj
    SysLockLeave LiveLock
End Sub

Private Sub Unlink(ByVal Obj As LongLong)
    Dim nxt As LongLong, prv As LongLong
    nxt = MemLongLong(Obj + 16)
    prv = MemLongLong(Obj + 24)
    If prv = 0 Then
        If LiveHead = Obj Then
            LiveHead = nxt
        ElseIf LibraryHead = Obj Then
            LibraryHead = nxt
        End If
    Else
        MemLongLong(prv + 16) = nxt
    End If
    If nxt <> 0 Then MemLongLong(nxt + 24) = prv
    MemLongLong(Obj + 16) = 0
    MemLongLong(Obj + 24) = 0
End Sub

' The end of the program: the newest object of the program still alive, when none is left the newest
' of std-lib's, marked so that its Class_Terminate runs only this once; 0 when none is left.
Public Function ObjTakeNewest() As LongLong
    Dim o As LongLong
    SysLockEnter LiveLock
    o = LiveHead
    If o = 0 Then o = LibraryHead
    If o <> 0 Then
        Unlink o
        MemLongLong(o + 32) = MemLongLong(o + 32) Or 1
    End If
    SysLockLeave LiveLock
    ObjTakeNewest = o
End Function

' A Is B, in a program that may have objects of others.
Public Function ObjSame(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim fa As Boolean, fb As Boolean
    If A = B Then ObjSame = True: Exit Function
    If A = 0 Or B = 0 Then Exit Function
    A = ObjReal(A): B = ObjReal(B)
    fa = ObjForeign(A)
    fb = ObjForeign(B)
    If fa Or fb Then
        ObjSame = SysComSame(A, B)
    Else
        ObjSame = (A - MemLongLong(MemLongLong(A) - 8) = B - MemLongLong(MemLongLong(B) - 8))
    End If
End Function

' In a component a variable of one of its classes that others see can hold an object of others that has the class's interface: through a
' stand-in, an object of the class Class~ (compiler/ComServer.cls). Object variables and Variants hold the object itself.

' The object of others that the object P stands for (not counted: P holds it), or P.
Public Function ObjReal(ByVal P As LongLong) As LongLong
    Dim s As LongLong, hr As Long
    ObjReal = P
    If P = 0 Or (ServeStand = 0 And CollInfo = 0) Then Exit Function
    If ObjForeign(P) Then Exit Function
    s = MemLongLong(MemLongLong(P) - 16)
    If s = CollInfo Then
        If MemLongLong(P + CollFarAt) <> 0 Then ObjReal = MemLongLong(P + CollFarAt)
        Exit Function
    End If
    If ServeStand = 0 Then Exit Function
    s = MemLongLong(s)                                 ' the name of its class
    If MemInteger(s + StrLenB(s) - 2) <> 126 Then Exit Function
    hr = ComCall(ServeStand, -1, -1, P - MemLongLong(MemLongLong(P) - 8), VarPtr(ObjReal))
End Function

Public Sub CollFarCall(ByVal What As Long, ByVal Far As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong)
    Dim n As Long
    n = ComCall(CollFar, -1, What, Far, A, B, C, D)
    If n <> 0 Then RaiseNumber n
End Sub

' The object P as Object variables hold it, counted.
Public Function ObjPlain(ByVal P As LongLong) As LongLong
    If P = 0 Then Exit Function
    ObjPlain = ObjReal(P)
    If Not ObjForeign(ObjPlain) Then ObjPlain = P - MemLongLong(MemLongLong(P) - 8)
    ObjAddRef ObjPlain
End Function

' A stand-in of the component's class ClassInfo for the object P of others, counted; 0: P does not have its interface. Ask: only whether
' it has: gives P.
Private Function ObjStand(ByVal P As LongLong, ByVal ClassInfo As LongLong, ByVal Ask As Boolean) As LongLong
    Dim face As LongLong, q As LongLong
    If MemLongLong(ClassInfo + 8) < 0 Or MemLongLong(ClassInfo + 32) = 0 Then Exit Function
    face = MemLongLong(ClassInfo + 64)
    If MemLongLong(face + 8) <> -3 Then Exit Function
    If MemLongLong(face + 112) = 0 Then Exit Function
    P = ObjReal(P)
    If Not ObjForeign(P) Then Exit Function
    q = SysComQuery(P, face + 64)
    If q = 0 Then Exit Function
    If Ask Then
        ObjStand = P
    ElseIf ComCall(ServeStand, -1, MemLongLong(face + 112) - 1, q, VarPtr(ObjStand)) <> 0 Then
        ObjStand = 0
    Else
        ObjStand = ObjOwn(ObjStand, ClassInfo)       ' (its count goes along)
    End If
    ObjRelease q
End Function

' The pointer of interface (or class) ClassInfo in the object P points into, or 0 when the object has
' none. P is not 0. No AddRef: the object has one count for all its pointers.
' (Of a class of a type library, or an object of others, the pointer only tells that the object has it: ObjAsk and ObjTake give one to use.)
Public Function ObjCast(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    If [@Handled]("@FACES", "") Then
        If MemLongLong(ClassInfo + 8) = -2 Then
            ObjCast = SysComQuery(ObjReal(P), ClassInfo + 64)
            If ObjCast <> 0 Then ObjRelease ObjCast
            Exit Function
        End If
    End If
    ObjCast = ObjOwn(P, ClassInfo)
    If ObjCast <> 0 Then Exit Function
    If [@Handled]("@FACES", "") Then
        If ServeStand <> 0 Then ObjCast = ObjStand(P, ClassInfo, True)
    End If
    If ObjCast = 0 Then ObjCast = ObjLooks(P, ClassInfo)
End Function

' The StdFont or StdPicture for the font or picture P of others, borrowed; 0: ClassInfo is none of these classes, or P is no such thing.
Private Function ObjLooks(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    Dim k As Long
    If LooksCast <> 0 Then If ObjForeign(P) Then k = ComCall(LooksCast, -1, P, ClassInfo, VarPtr(ObjLooks))
End Function

Private Function ObjOwn(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    Dim vt As LongLong, obj As LongLong, ci As LongLong, n As LongLong, k As LongLong
    ' (what COM sees of an object of the program is that object)
    If ObjForeign(P) Then vt = SysComInner(P): If vt <> 0 Then P = vt
    If ObjForeign(P) Then
        ' an object of another program is only an Object
        If MemLongLong(ClassInfo + 8) = -1 Then ObjOwn = P
        Exit Function
    End If
    vt = MemLongLong(P)
    obj = P - MemLongLong(vt - 8)
    ci = MemLongLong(MemLongLong(obj) - 16)
    If ci = ClassInfo Then ObjOwn = obj: Exit Function
    If MemLongLong(ClassInfo + 8) = -1 Then ObjOwn = obj: Exit Function        ' As Object: where the object starts
    n = MemLongLong(ci + 32)
    For k = 0 To n - 1
        If MemLongLong(ci + 64 + 16 * k) = ClassInfo Then
            If MemLongLong(ci + 72 + 16 * k) < 0 Then ObjOwn = ObjInside(obj) Else ObjOwn = obj + MemLongLong(ci + 72 + 16 * k)
            Exit Function
        End If
    Next
    ' what a UserControl implements
    If n = 0 Then Exit Function
    If MemLongLong(ci + 72 + 16 * (n - 1)) >= 0 Then Exit Function
    obj = ObjInside(obj)
    If obj = 0 Then Exit Function
    ci = MemLongLong(MemLongLong(obj) - 16)
    For k = 0 To MemLongLong(ci + 32) - 1
        If MemLongLong(ci + 64 + 16 * k) = ClassInfo Then
            If MemLongLong(ci + 72 + 16 * k) > 0 Then ObjOwn = obj + MemLongLong(ci + 72 + 16 * k)
            Exit Function
        End If
    Next
End Function

' The object P (0: Nothing) as one of the class ClassInfo of a type library, or of the component's own, counted; error 13 when it does not
' have that interface.
Public Function ObjAsk(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    If P = 0 Then Exit Function
    If [@Handled]("@FACES", "") Then
        If MemLongLong(ClassInfo + 8) = -2 Then
            ObjAsk = SysComQuery(ObjReal(P), ClassInfo + 64)
            If ObjAsk = 0 Then RaiseNumber 13
            Exit Function
        End If
    End If
    ObjAsk = ObjOwn(P, ClassInfo)
    If ProjectCarried Then
        If ObjAsk <> 0 Then ObjAddRef ObjAsk
        InsideDone
        If ObjAsk <> 0 Then Exit Function
    Else
        If ObjAsk <> 0 Then ObjAddRef ObjAsk: Exit Function
    End If
    If [@Handled]("@FACES", "") Then
        ObjAsk = ObjStand(P, ClassInfo, False)
        If ObjAsk <> 0 Then Exit Function
    End If
    ObjAsk = ObjLooks(P, ClassInfo)
    If ObjAsk = 0 Then RaiseNumber 13
    ObjAddRef ObjAsk
End Function

' The object whose address is at Slot, counted, is stored where other threads can get at it (CodeGen.OthersReach). When it is one of another program and belongs to this
' thread, the one of no thread comes in its place. ClassInfo: what the pointer is of.
Public Sub ObjFree(ByVal Slot As LongLong, ByVal ClassInfo As LongLong)
    Dim k As Long, g(0 To 1) As LongLong, iid As LongLong
    If CrossProc = 0 Or MemLongLong(Slot) = 0 Then Exit Sub
    If Not ObjForeign(MemLongLong(Slot)) Then Exit Sub
    If ClassInfo <> 0 Then If MemLongLong(ClassInfo + 8) = -2 Then iid = ClassInfo + 64
    If iid = 0 Then g(0) = &H20400: g(1) = &H46000000000000C0^: iid = VarPtr(g(0))      ' IDispatch
    k = ComCall(CrossProc, -1, CROSS_KEEP, iid, Slot, 0)
End Sub

' The same for what the Variant at V holds.
Public Sub VarFreed(ByVal V As LongLong)
    If CrossProc = 0 Then Exit Sub
    If MemInteger(V) <> 9 Then Exit Sub
    If MemInteger(V + 2) = 1 Then ObjFree V + 8, MemLongLong(V + 16) Else ObjFree V + 8, 0
End Sub

' New of a class of a type library.
Public Function ObjMakeOther(ByVal ClassInfo As LongLong) As LongLong
    ObjMakeOther = SysComNew(ClassInfo + 80, ClassInfo + 64, MemLongLong(ClassInfo + 96))
End Function

' The UserControl inside the object at Obj (where it starts), which is what a form sees of it; 0: Obj is no such object, or its form is gone.
' (Its class info has it as the last of the classes, with the place of its address below 0. compiler/DESIGN.md "UserControls")
Public Function ObjInside(ByVal Obj As LongLong) As LongLong
    Dim ci As LongLong, at As LongLong
#If LockCheck Then
    LockFree StrPtr("the inside of a UserControl")
#End If
    ci = MemLongLong(MemLongLong(Obj) - 16)
    at = MemLongLong(ci + 32)
    If at = 0 Then Exit Function
    at = MemLongLong(ci + 56 + 16 * at)
    If at >= 0 Then Exit Function
    If ProjectCarried Then
        ObjInside = ObjInsideCounted(Obj - at, Obj)
        InsideDone
        mInsideHeld = ObjInside
        Exit Function
    End If
    ObjInside = MemLongLong(Obj - at)
    If ObjInside = 0 And MakeInside <> 0 Then
        ObjDefault MakeInside, Obj, 0
        ObjInside = MemLongLong(Obj - at)
    End If
End Function

' The same, counted for the caller, in a program with a home: that may close the form at any time, and the UserControl goes with it. Place has its address.
Public Function ObjInsideCounted(ByVal Place As LongLong, ByVal Obj As LongLong) As LongLong
    Dim k As Long, p As LongLong
    For k = 1 To 1000
        SysLockEnter InsideGate
        p = MemLongLong(Place)
        If p <> 0 Then ObjAddRef p
        SysLockLeave InsideGate
        If p <> 0 Then ObjInsideCounted = p: Exit Function
        If MakeInside = 0 Then Exit Function
        ObjDefault MakeInside, Obj, 0            ' (its form may be closed again before this thread goes on)
    Next
    RaiseNumber 364
End Function

' The object cannot go before the caller of ObjInside has counted it itself or is done with it.
Public Sub InsideDone()
    Dim p As LongLong
    p = mInsideHeld
    If p = 0 Then Exit Sub
    mInsideHeld = 0
    ObjRelease p
End Sub

' ObjCast of an object whose count goes along with its address: of another object (ObjInside) one is taken, and that of Obj given back.
Public Function ObjTake(ByVal Obj As LongLong, ByVal ClassInfo As LongLong) As LongLong
    Dim p As LongLong
    If [@Handled]("@FACES", "") Then
        If MemLongLong(ClassInfo + 8) = -2 Then
            ObjTake = SysComQuery(Obj, ClassInfo + 64)
            If ObjTake <> 0 Then ObjRelease Obj
            Exit Function
        End If
        If ServeStand <> 0 Then
            p = ObjCast(Obj, ClassInfo)
            If p <> 0 Then ObjTake = ObjAsk(Obj, ClassInfo): ObjRelease Obj
            Exit Function
        End If
    End If
    p = ObjCast(Obj, ClassInfo)
    If p <> 0 And p <> Obj Then
        If ObjForeign(Obj) Or Not ObjSame(p, Obj) Then ObjAddRef p: ObjRelease Obj
    End If
    If ProjectCarried Then InsideDone
    ObjTake = p
End Function

' Before Class_Terminate: the caller's Err (Number to Erl, TB_ERRBYTES bytes) is moved to Where,
' so Class_Terminate starts with none.
Public Sub ErrSave(ByVal Where As LongLong)
    Dim tb As LongLong, k As Long
    tb = ThreadBlock
    MemCopy Where, tb, TB_ERRBYTES
    For k = 0 To TB_ERRBYTES - 8 Step 8
        MemLongLong(tb + k) = 0
    Next
End Sub

' After Class_Terminate (Status is what it returned): an unhandled error or End in it ends the program;
' otherwise the caller's Err is put back.
Public Sub TerminateEnd(ByVal Status As Long, ByVal Saved As LongLong)
    Dim tb As LongLong
    If Status = 1 Then
        ReportUnhandled
        EndProgram 1
    End If
    If Status = 2 Then EndProgram 0
    tb = ThreadBlock
    StrFree MemLongLong(tb + TB_DESCRIPTION)
    StrFree MemLongLong(tb + TB_SOURCE)
    StrFree MemLongLong(tb + TB_HELPFILE)
    MemCopy tb, Saved, TB_ERRBYTES
End Sub

' The Err that ErrSave moved to Saved is put back.
Public Sub ErrRestore(ByVal Saved As LongLong)
    ErrClear
    MemCopy ThreadBlock, Saved, TB_ERRBYTES
End Sub

' ---------------------------------------------------------------- arrays
' compiler/DESIGN.md "Arrays". An array variable holds the address of a descriptor, 0 when it has none:
'   +0 dimensions  +8 flags (1: fixed size, 2: embedded)  +16 locks (elements passed ByRef)
'   +24 element size  +32 element kind (0 plain, 1 String, 2 object, 5 a Variant, 3 a user-defined type holding
'   something to free)  +40 the elements' type info (of a class or a Type, else 0)  +48 the data (0 when empty)
'   then per dimension k, first first: +56+16k the count, +64+16k the lower bound.
' The data is column-major (the first index changes fastest) and starts zeroed. An embedded descriptor
' describes a fixed array inside a user-defined type: the data and its elements are the Type's.

Private Const AD_DIMS As Long = 0
Private Const AD_FLAGS As Long = 8
Private Const AD_LOCKS As Long = 16
Private Const AD_ESIZE As Long = 24
Private Const AD_EKIND As Long = 32
Private Const AD_INFO As Long = 40
Private Const AD_DATA As Long = 48
Private Const AD_BOUNDS As Long = 56

' The number of elements.
Public Function ArrTotal(ByVal D As LongLong) As LongLong
    Dim k As LongLong, n As LongLong
    n = 1
    For k = 0 To MemLongLong(D + AD_DIMS) - 1
        n = n * MemLongLong(D + AD_BOUNDS + 16 * k)
    Next
    ArrTotal = n
End Function

' A new array. Bounds is the address of Dims (lower, upper) pairs of LongLong; upper may be lower - 1
' (no elements). An upper below lower - 1 is error 9; more elements or bytes than a LongLong can count
' are error 7 (out of memory), as an allocation that fails.
Public Function ArrNew(ByVal Dims As LongLong, ByVal ElemSize As LongLong, ByVal ElemKind As LongLong, _
    ByVal Info As LongLong, ByVal Flags As LongLong, ByVal Bounds As LongLong) As LongLong
    Dim k As LongLong, lo As LongLong, hi As LongLong, total As LongLong, bytes As LongLong
    Dim d As LongLong, data As LongLong, cnt As LongLong
    Const MAXLL As LongLong = 9223372036854775807^
    total = 1
    For k = 0 To Dims - 1
        lo = MemLongLong(Bounds + 16 * k)
        hi = MemLongLong(Bounds + 16 * k + 8)
        If hi < lo Then
            ' here lo is above the smallest LongLong, so lo - 1 cannot overflow
            If hi <> lo - 1 Then RaiseNumber 9
            cnt = 0
        Else
            If lo < 0 Then
                If hi > MAXLL + lo - 1 Then RaiseNumber 7
            End If
            cnt = hi - lo + 1
        End If
        If cnt <> 0 Then
            If total > MAXLL \ cnt Then RaiseNumber 7
        End If
        total = total * cnt
    Next
    If total > MAXLL \ ElemSize Then RaiseNumber 7
    bytes = total * ElemSize
    If bytes > 0 Then
        data = SysAlloc(bytes)
        If data = 0 Then RaiseNumber 7
    End If
    d = SysAlloc(AD_BOUNDS + 16 * Dims)
    If d = 0 Then
        SysFree data
        RaiseNumber 7
    End If
    MemLongLong(d + AD_DIMS) = Dims
    MemLongLong(d + AD_FLAGS) = Flags
    MemLongLong(d + AD_ESIZE) = ElemSize
    MemLongLong(d + AD_EKIND) = ElemKind
    MemLongLong(d + AD_INFO) = Info
    MemLongLong(d + AD_DATA) = data
    For k = 0 To Dims - 1
        lo = MemLongLong(Bounds + 16 * k)
        hi = MemLongLong(Bounds + 16 * k + 8)
        MemLongLong(d + AD_BOUNDS + 16 * k) = hi - lo + 1
        MemLongLong(d + AD_BOUNDS + 16 * k + 8) = lo
    Next
    ArrNew = d
End Function

' An embedded descriptor (fixed) of the fixed array at Data inside a user-defined type; its bounds are
' constants the compiler checked. Freeing it frees only the descriptor.
Public Function ArrEmbed(ByVal Dims As LongLong, ByVal ElemSize As LongLong, ByVal ElemKind As LongLong, _
    ByVal Info As LongLong, ByVal Data As LongLong, ByVal Bounds As LongLong) As LongLong
    Dim d As LongLong, k As LongLong, lo As LongLong
    d = MemAlloc(AD_BOUNDS + 16 * Dims)
    MemLongLong(d + AD_DIMS) = Dims
    MemLongLong(d + AD_FLAGS) = 3
    MemLongLong(d + AD_ESIZE) = ElemSize
    MemLongLong(d + AD_EKIND) = ElemKind
    MemLongLong(d + AD_INFO) = Info
    MemLongLong(d + AD_DATA) = Data
    For k = 0 To Dims - 1
        lo = MemLongLong(Bounds + 16 * k)
        MemLongLong(d + AD_BOUNDS + 16 * k) = MemLongLong(Bounds + 16 * k + 8) - lo + 1
        MemLongLong(d + AD_BOUNDS + 16 * k + 8) = lo
    Next
    ArrEmbed = d
End Function

' Frees the Strings and objects of elements First to Last (each slot is cleared before its value goes).
Private Sub ArrFreeElems(ByVal D As LongLong, ByVal First As LongLong, ByVal Last As LongLong)
    Dim kind As LongLong, data As LongLong, i As LongLong, p As LongLong, v As LongLong, es As LongLong
    kind = MemLongLong(D + AD_EKIND)
    If kind = 0 Then Exit Sub
    data = MemLongLong(D + AD_DATA)
    If kind = 3 Then
        es = MemLongLong(D + AD_ESIZE)
        For i = First To Last
            UdtFreeRefs data + es * i, MemLongLong(D + AD_INFO)
        Next
        Exit Sub
    ElseIf kind = 5 Then
        For i = First To Last
            VarFree data + 24 * i
        Next
        Exit Sub
    End If
    For i = First To Last
        p = data + 8 * i
        v = MemLongLong(p)
        If v <> 0 Then
            MemLongLong(p) = 0
            If kind = 1 Then StrFree v Else ObjRelease v
        End If
    Next
End Sub

' Frees an array and everything in it (0: nothing).
Public Sub ArrFree(ByVal D As LongLong)
    If D = 0 Then Exit Sub
    If (MemLongLong(D + AD_FLAGS) And 2) <> 0 Then SysFree D: Exit Sub     ' embedded
    If MemLongLong(D + AD_EKIND) >= 3 Then If StackIsLow() Then ObjLater D + 1: Exit Sub
    ArrFreeNow D
End Sub

Private Sub ArrFreeNow(ByVal D As LongLong)
    ArrFreeElems D, 0, ArrTotal(D) - 1
    SysFree MemLongLong(D + AD_DATA)
    SysFree D
End Sub

' A deep copy (dynamic, unlocked) of an array; 0 for 0.
Public Function ArrCopy(ByVal D As LongLong) As LongLong
    Dim hdr As LongLong, r As LongLong, bytes As LongLong, data As LongLong, src As LongLong
    Dim kind As LongLong, i As LongLong, total As LongLong, v As LongLong
    If D = 0 Then Exit Function
    If MemLongLong(D + AD_EKIND) >= 3 Then If StackIsLow() Then RaiseNumber 28
    hdr = AD_BOUNDS + 16 * MemLongLong(D + AD_DIMS)
    r = MemAlloc(hdr)
    MemCopy r, D, hdr
    MemLongLong(r + AD_FLAGS) = 0
    MemLongLong(r + AD_LOCKS) = 0
    MemLongLong(r + AD_DATA) = 0
    total = ArrTotal(D)
    bytes = total * MemLongLong(D + AD_ESIZE)
    If bytes = 0 Then ArrCopy = r: Exit Function
    data = SysAlloc(bytes)
    If data = 0 Then
        SysFree r
        RaiseNumber 7
    End If
    MemLongLong(r + AD_DATA) = data
    src = MemLongLong(D + AD_DATA)
    kind = MemLongLong(D + AD_EKIND)
    If kind = 0 Then
        MemCopy data, src, bytes
    ElseIf kind = 2 Then
        MemCopy data, src, bytes
        For i = 0 To total - 1
            ObjAddRef MemLongLong(src + 8 * i)
        Next
    ElseIf kind = 3 Then
        ' the plain members at once, then what each element holds (on a failure the copies made so far
        ' are freed with the new array; the rest is zero)
        Dim es As LongLong, info As LongLong
        es = MemLongLong(D + AD_ESIZE)
        info = MemLongLong(D + AD_INFO)
        MemCopy data, src, bytes
        For i = 0 To total - 1
            UdtZeroRefs data + es * i, info
        Next
        On Error GoTo Failed
        For i = 0 To total - 1
            UdtCopyRefs data + es * i, src + es * i, info
        Next
    ElseIf kind = 5 Then
        On Error GoTo Failed
        For i = 0 To total - 1
            VarCopy data + 24 * i, src + 24 * i
        Next
    Else
        ' Strings one by one: on a failure the copies made so far are freed with the new array
        On Error GoTo Failed
        For i = 0 To total - 1
            v = MemLongLong(src + 8 * i)
            If v <> 0 Then MemLongLong(data + 8 * i) = StrCopy(v)
        Next
    End If
    ArrCopy = r
    Exit Function
Failed:
    ArrFree r
    RaisePending
End Function

' Error 10 when the array in the variable is fixed or locked.
Private Sub ArrCheckChange(ByVal D As LongLong)
    If D = 0 Then Exit Sub
    If (MemLongLong(D + AD_FLAGS) And 1) <> 0 Then RaiseNumber 10
    If MemLongLong(D + AD_LOCKS) <> 0 Then RaiseNumber 10
End Sub

' ReDim [Preserve] of the array variable at Slot. Preserve keeps the elements: only the upper bound of
' the last dimension may change (else error 9); elements cut off are freed.
Public Sub ArrRedim(ByVal Slot As LongLong, ByVal Keeping As Long, ByVal Dims As LongLong, _
    ByVal ElemSize As LongLong, ByVal ElemKind As LongLong, ByVal Info As LongLong, ByVal Bounds As LongLong)
    Dim old As LongLong, nw As LongLong, k As LongLong, keep As LongLong, oldTotal As LongLong
    old = MemLongLong(Slot)
    ArrCheckChange old
    If Keeping = 0 Or old = 0 Then
        ' the old array goes first; a ReDim that fails leaves the variable with none (as VB6)
        MemLongLong(Slot) = 0
        ArrFree old
        MemLongLong(Slot) = ArrNew(Dims, ElemSize, ElemKind, Info, 0, Bounds)
        Exit Sub
    End If
    If MemLongLong(old + AD_DIMS) <> Dims Then RaiseNumber 9
    For k = 0 To Dims - 1
        If MemLongLong(Bounds + 16 * k) <> MemLongLong(old + AD_BOUNDS + 16 * k + 8) Then RaiseNumber 9
        If k < Dims - 1 Then
            If MemLongLong(Bounds + 16 * k + 8) - MemLongLong(Bounds + 16 * k) + 1 <> MemLongLong(old + AD_BOUNDS + 16 * k) Then RaiseNumber 9
        End If
    Next
    nw = ArrNew(Dims, ElemSize, ElemKind, Info, 0, Bounds)
    ' with only the last dimension changed, the elements kept are the first ones
    oldTotal = ArrTotal(old)
    keep = ArrTotal(nw)
    If oldTotal < keep Then keep = oldTotal
    If keep > 0 Then MemCopy MemLongLong(nw + AD_DATA), MemLongLong(old + AD_DATA), keep * ElemSize
    MemLongLong(Slot) = nw
    ArrFreeElems old, keep, oldTotal - 1
    SysFree MemLongLong(old + AD_DATA)
    SysFree old
End Sub

' Erase: a fixed array gets its elements cleared, a dynamic one is freed (the variable gets none).
Public Sub ArrErase(ByVal Slot As LongLong)
    Dim d As LongLong, bytes As LongLong, data As LongLong, i As LongLong
    d = MemLongLong(Slot)
    If d = 0 Then Exit Sub
    If MemLongLong(d + AD_LOCKS) <> 0 Then RaiseNumber 10
    If (MemLongLong(d + AD_FLAGS) And 1) = 0 Then
        MemLongLong(Slot) = 0
        ArrFree d
        Exit Sub
    End If
    ' Strings and objects: each slot is cleared before its value goes (a Class_Terminate that puts a new
    ' object into an element already cleared keeps it); plain elements are zeroed
    If MemLongLong(d + AD_EKIND) = 3 Then
        ' user-defined types: every element is reset (an element holding a locked array: error 10)
        bytes = MemLongLong(d + AD_ESIZE)
        data = MemLongLong(d + AD_DATA)
        For i = 0 To ArrTotal(d) - 1
            UdtCheckLocks data + bytes * i, MemLongLong(d + AD_INFO)
        Next
        For i = 0 To ArrTotal(d) - 1
            UdtFree data + bytes * i, MemLongLong(d + AD_INFO)
        Next
        Exit Sub
    End If
    If MemLongLong(d + AD_EKIND) <> 0 Then
        ArrFreeElems d, 0, ArrTotal(d) - 1
        Exit Sub
    End If
    MemZero MemLongLong(d + AD_DATA), ArrTotal(d) * MemLongLong(d + AD_ESIZE)
End Sub

' a = b for the array variable at Slot: Src is moved in (Move, a temporary) or copied.
Public Sub ArrAssign(ByVal Slot As LongLong, ByVal Src As LongLong, ByVal Move As Long)
    Dim old As LongLong, nw As LongLong
    old = MemLongLong(Slot)
    ArrCheckChange old
    If Move <> 0 Then nw = Src Else nw = ArrCopy(Src)
    MemLongLong(Slot) = nw
    ArrFree old
End Sub

' ---------------------------------------------------------------- user-defined types
' compiler/DESIGN.md "User-defined types". Info is the type info the compiler writes for a Type: +0 its
' size, +8 the number of entries, +16 its name (a String), then per member that holds something to free or copy 40 bytes: +0 its
' offset, +8 its kind (1 String, 2 object, 3 a nested Type, 4 a dynamic array, 5 a Variant), +16 its elements (a fixed
' array's, else 1), +24 the distance between them, +32 a nested Type's info.

Private Const UI_SIZE As Long = 0
Private Const UI_COUNT As Long = 8
Private Const UI_FIRST As Long = 32          ' (+16 its name, +24 the names of its fields: Records)
Private Const UE_BYTES As Long = 40

' Frees everything the Type at Addr holds (each slot is cleared before its value goes); the plain
' members are kept.
Private Sub UdtFreeRefs(ByVal Addr As LongLong, ByVal Info As LongLong)
    Dim k As LongLong, j As LongLong, e As LongLong, p As LongLong, v As LongLong, kind As LongLong
    For k = 0 To MemLongLong(Info + UI_COUNT) - 1
        e = Info + UI_FIRST + UE_BYTES * k
        kind = MemLongLong(e + 8)
        p = Addr + MemLongLong(e)
        For j = 1 To MemLongLong(e + 16)
            If kind = 3 Then
                UdtFreeRefs p, MemLongLong(e + 32)
            ElseIf kind = 5 Then
                VarFree p
            Else
                v = MemLongLong(p)
                If v <> 0 Then
                    MemLongLong(p) = 0
                    If kind = 1 Then
                        StrFree v
                    ElseIf kind = 2 Then
                        ObjRelease v
                    Else
                        ArrFree v
                    End If
                End If
            End If
            p = p + MemLongLong(e + 24)
        Next
    Next
End Sub

' Sets every slot of the Type at Addr that holds something to 0 (its bytes were copied from elsewhere).
Private Sub UdtZeroRefs(ByVal Addr As LongLong, ByVal Info As LongLong)
    Dim k As LongLong, j As LongLong, e As LongLong, p As LongLong
    For k = 0 To MemLongLong(Info + UI_COUNT) - 1
        e = Info + UI_FIRST + UE_BYTES * k
        p = Addr + MemLongLong(e)
        For j = 1 To MemLongLong(e + 16)
            If MemLongLong(e + 8) = 3 Then
                UdtZeroRefs p, MemLongLong(e + 32)
            ElseIf MemLongLong(e + 8) = 5 Then
                MemZero p, 24
            Else
                MemLongLong(p) = 0
            End If
            p = p + MemLongLong(e + 24)
        Next
    Next
End Sub

' Dst (its slots 0) gets its own copy of everything the Type at Src holds. On a failure what was copied
' stays in Dst, for the caller to free.
Private Sub UdtCopyRefs(ByVal Dst As LongLong, ByVal Src As LongLong, ByVal Info As LongLong)
    Dim k As LongLong, j As LongLong, e As LongLong, off As LongLong, v As LongLong, kind As LongLong
    For k = 0 To MemLongLong(Info + UI_COUNT) - 1
        e = Info + UI_FIRST + UE_BYTES * k
        kind = MemLongLong(e + 8)
        off = MemLongLong(e)
        For j = 1 To MemLongLong(e + 16)
            If kind = 3 Then
                UdtCopyRefs Dst + off, Src + off, MemLongLong(e + 32)
            ElseIf kind = 5 Then
                VarCopy Dst + off, Src + off
            Else
                v = MemLongLong(Src + off)
                If v <> 0 Then
                    If kind = 1 Then
                        MemLongLong(Dst + off) = StrCopy(v)
                    ElseIf kind = 2 Then
                        ObjAddRef v
                        MemLongLong(Dst + off) = v
                    Else
                        MemLongLong(Dst + off) = ArrCopy(v)
                    End If
                End If
            End If
            off = off + MemLongLong(e + 24)
        Next
    Next
End Sub

' Error 10 when the Type at Addr holds an array that is locked (an element of it passed ByRef).
Private Sub UdtCheckLocks(ByVal Addr As LongLong, ByVal Info As LongLong)
    Dim k As LongLong, j As LongLong, e As LongLong, p As LongLong, v As LongLong, kind As LongLong
    For k = 0 To MemLongLong(Info + UI_COUNT) - 1
        e = Info + UI_FIRST + UE_BYTES * k
        kind = MemLongLong(e + 8)
        If kind = 3 Or kind = 4 Or kind = 5 Then
            p = Addr + MemLongLong(e)
            For j = 1 To MemLongLong(e + 16)
                If kind = 3 Then
                    UdtCheckLocks p, MemLongLong(e + 32)
                ElseIf kind = 5 Then
                    VarCheckChange p
                Else
                    v = MemLongLong(p)
                    If v <> 0 Then
                        If MemLongLong(v + AD_LOCKS) <> 0 Then RaiseNumber 10
                    End If
                End If
                p = p + MemLongLong(e + 24)
            Next
        End If
    Next
End Sub

' Exchanges Bytes bytes at A and B.
Private Sub MemSwap(ByVal A As LongLong, ByVal B As LongLong, ByVal Bytes As LongLong)
    Dim i As LongLong, t As LongLong, tb As Byte
    For i = 0 To Bytes - 8 Step 8
        t = MemLongLong(A + i)
        MemLongLong(A + i) = MemLongLong(B + i)
        MemLongLong(B + i) = t
    Next
    For i = i To Bytes - 1
        tb = MemByte(A + i)
        MemByte(A + i) = MemByte(B + i)
        MemByte(B + i) = tb
    Next
End Sub

' Frees what the Type at Addr holds and zeroes all of it.
Public Sub UdtFree(ByVal Addr As LongLong, ByVal Info As LongLong)
    UdtFreeRefs Addr, Info
    MemZero Addr, MemLongLong(Info + UI_SIZE)
End Sub

' Dest = Src for a Type: a deep copy of Src is made first (a failure changes nothing), then it takes
' Dest's place and Dest's old contents are freed. Error 10 when Dest holds a locked array.
Public Sub UdtAssign(ByVal Dest As LongLong, ByVal Src As LongLong, ByVal Info As LongLong)
    Dim size As LongLong, t As LongLong
    size = MemLongLong(Info + UI_SIZE)
    If MemLongLong(Info + UI_COUNT) = 0 Then MemCopy Dest, Src, size: Exit Sub
    If Dest = Src Then Exit Sub
    UdtCheckLocks Dest, Info
    t = MemAlloc(size)
    MemCopy t, Src, size
    UdtZeroRefs t, Info
    On Error GoTo Failed
    UdtCopyRefs t, Src, Info
    On Error GoTo 0
    MemSwap Dest, t, size
    UdtFreeRefs t, Info
    SysFree t
    Exit Sub
Failed:
    UdtFreeRefs t, Info
    SysFree t
    RaisePending
End Sub

' Dest = Src where Src is a temporary: its contents move to Dest (Src is left zeroed) and Dest's old
' contents are freed. Error 10 when Dest holds a locked array.
Public Sub UdtMove(ByVal Dest As LongLong, ByVal Src As LongLong, ByVal Info As LongLong)
    UdtCheckLocks Dest, Info
    MemSwap Dest, Src, MemLongLong(Info + UI_SIZE)
    UdtFree Src, Info
End Sub

' The memory of a Type in a Variant: 16 bytes before it count who uses it (Records.VarHold).
Public Function RecAlloc(ByVal Info As LongLong) As LongLong
    RecAlloc = MemAlloc(MemLongLong(Info + UI_SIZE) + 16) + 16
    MemLongLong(RecAlloc - 16) = 1
End Function

Public Sub RecShare(ByVal P As LongLong)
    Dim n As LongLong
    n = AtomicAdd(MemLongLong(P - 16), 1)
End Sub

Public Sub RecFree(ByVal P As LongLong, ByVal Info As LongLong)
    If AtomicAdd(MemLongLong(P - 16), -1) <> 0 Then Exit Sub
    If StackIsLow() Then MemLongLong(P - 8) = Info: ObjLater P + 2: Exit Sub
    RecFreeNow P, Info
End Sub

Private Sub RecFreeNow(ByVal P As LongLong, ByVal Info As LongLong)
    UdtFree P, Info
    MemFree P - 16
End Sub

' LBound (Upper = 0) or UBound of dimension Dimension (from 1). Error 9 for no array or no such dimension.
Public Function ArrBound(ByVal D As LongLong, ByVal Dimension As LongLong, ByVal Upper As Long) As LongLong
    Dim k As LongLong
    If D = 0 Then RaiseNumber 9
    If Dimension < 1 Or Dimension > MemLongLong(D + AD_DIMS) Then RaiseNumber 9
    k = AD_BOUNDS + 16 * (Dimension - 1)
    If Upper = 0 Then
        ArrBound = MemLongLong(D + k + 8)
    Else
        ArrBound = MemLongLong(D + k + 8) + MemLongLong(D + k) - 1
    End If
End Function

' ---------------------------------------------------------------- Declares of programs

' The address of a program's Declare'd procedure (00-foundations.md "Declare statements"): the one kept in
' Slot, or else Lib is loaded (once, and kept loaded) and Entry found in it, a name or "#" and an
' ordinal. Errors as VB6: 53 file not found, 76 path not found, 7 out of memory, 48 another failure to
' load, 453 no such entry, 452 a bad ordinal. Threads that find it at the same time keep one answer.
Public Function DeclAddress(Slot As LongLong, ByVal Lib As LongLong, ByVal Entry As LongLong) As LongLong
    Dim a As LongLong, h As LongLong, e As Long, ord As LongLong, k As LongLong, u As Long, n As LongLong
    a = AtomicAdd(Slot, 0)
    If a <> 0 Then DeclAddress = a: Exit Function
    Select Case LCase$(StrTake(StrCopy(Lib)))
    Case "msvbvm60", "msvbvm60.dll": RaiseNumber 453      ' (the entries there are here, the compiler makes itself)
    End Select
    e = SysLoadLibrary(StrTake(StrCopy(Lib)), h)
    If e <> 0 Then RaiseNumber e
    n = StrLenB(Entry) \ 2
    If n > 0 Then
        If MemInteger(Entry) = 35 Then
            ' "#12": an ordinal, 1 to 65535
            If n < 2 Then RaiseNumber 452
            For k = 1 To n - 1
                u = MemInteger(Entry + k * 2)
                If u < 48 Or u > 57 Then RaiseNumber 452
                If ord <= 65535 Then ord = ord * 10 + u - 48
            Next
            If ord < 1 Or ord > 65535 Then RaiseNumber 452
        End If
    End If
    a = SysProcAddress(h, StrTake(StrCopy(Entry)), ord)
    If a = 0 Then RaiseNumber 453
    AtomicCompareExchange Slot, a, 0
    DeclAddress = a
End Function

' After a call of a program's Declare: Err.LastDllError (GetLastError on Windows, errno on Linux).
Public Sub DeclDone()
    MemLong(ThreadBlock + TB_LASTDLLERROR) = SysLastError()
End Sub

' ---------------------------------------------------------------- strings for Strings and conversions

' Count copies of the unit Unit (0 to 65535). Count < 0: error 5.
Public Function StrRepeatUnit(ByVal Count As LongLong, ByVal Unit As Long) As String
    Dim r As LongLong, k As LongLong, v As Integer
    If Count < 0 Then RaiseNumber 5
    If Count > 4611686018427387000^ Then RaiseNumber 14
    r = StrAlloc(Count * 2)
    If Unit > 32767 Then v = Unit - 65536 Else v = Unit
    For k = 0 To Count - 1
        MemInteger(r + k * 2) = v
    Next
    StrRepeatUnit = StrTake(r)
End Function

' String(Number, Character) with a String: Number copies of its first unit. Number is checked first, then
' an empty Character is error 5.
Public Function StrRepeatFirst(ByVal Number As LongLong, ByVal S As LongLong) As String
    If Number < 0 Then RaiseNumber 5
    If StrLenB(S) < 2 Then RaiseNumber 5
    StrRepeatFirst = StrRepeatUnit(Number, MemInteger(S) And &HFFFF&)
End Function

' String(Number, CharCode) with a character code: the character Chr gives (0 to 65535, else error 5).
' Number is checked first.
Public Function StrRepeatCode(ByVal Number As LongLong, ByVal CharCode As LongLong) As String
    If Number < 0 Then RaiseNumber 5
    If CharCode < 0 Or CharCode > 65535 Then RaiseNumber 5
    StrRepeatCode = StrRepeatUnit(Number, CharCode)
End Function

' InStr(String1, String2): from the first character.
Public Function StrInStr2(String1 As String, String2 As String) As LongLong
    StrInStr2 = Strings.InStr(1, String1, String2)
End Function

' InStrB with two arguments.
Public Function StrInStrB2(String1 As String, String2 As String) As LongLong
    StrInStrB2 = Strings.InStrB(1, String1, String2)
End Function

' The Mid statement, Mid(Target, Start[, Length]) = Replacement: as many characters of Replacement as
' Length and the rest of Target allow are written over Target, in place; Target never grows.
' Start < 1, Length < 0, or Start past the last character: error 5.
Public Sub StrMidAssign(Target As String, ByVal Start As LongLong, Optional ByVal Length As LongLong = 9223372036854775807^, _
    Optional Replacement As String)
    StrMidWrite StrPtr(Target), Start, Length, StrPtr(Replacement)
End Sub

' The same with the strings at S and R.
Public Sub StrMidWrite(ByVal S As LongLong, ByVal Start As LongLong, ByVal Length As LongLong, ByVal R As LongLong)
    Dim n As LongLong, k As LongLong
    If Start < 1 Or Length < 0 Then RaiseNumber 5
    n = StrLenB(S) \ 2
    If Start - 1 >= n Then RaiseNumber 5
    k = StrLenB(R) \ 2
    If k > Length Then k = Length
    If k > n - (Start - 1) Then k = n - (Start - 1)
    If k > 0 Then MemCopy S + (Start - 1) * 2, R, k * 2
End Sub

' The MidB statement: the same in bytes.
Public Sub StrMidBAssign(Target As String, ByVal Start As LongLong, Optional ByVal Length As LongLong = 9223372036854775807^, _
    Optional Replacement As String)
    StrMidBWrite StrPtr(Target), Start, Length, StrPtr(Replacement)
End Sub

Public Sub StrMidBWrite(ByVal S As LongLong, ByVal Start As LongLong, ByVal Length As LongLong, ByVal R As LongLong)
    Dim n As LongLong, k As LongLong
    If Start < 1 Or Length < 0 Then RaiseNumber 5
    n = StrLenB(S) - (Start - 1)
    If n <= 0 Then RaiseNumber 5
    k = StrLenB(R)
    If k > Length Then k = Length
    If k > n Then k = n
    If k > 0 Then MemCopy S + Start - 1, R, k
End Sub

' LSet (AtRight 0) or RSet on the String variable at Slot: it keeps its length; Source is written at its
' start or end, cut to fit (RSet keeps Source's first characters), and the rest is filled with spaces.
Public Sub StrPadSet(ByVal Slot As LongLong, ByVal Source As LongLong, ByVal AtRight As Long)
    Dim t As LongLong
    t = MemLongLong(Slot)
    If StrLenB(t) = 0 Then Exit Sub
    StrFixSet t, StrLenB(t) \ 2, Source, AtRight
End Sub

' A String * W at T (compiler/DESIGN.md "Fixed-length strings"): its W characters as a new String.
Public Function StrFromFixed(ByVal T As LongLong, ByVal W As LongLong) As LongLong
    Dim r As LongLong
    r = StrAlloc(W * 2)
    MemCopy r, T, W * 2
    StrFromFixed = r
End Function

' The W characters at T get Source: at their start (AtRight 0: an assignment to a String * W, LSet) or
' end (RSet), cut to fit (RSet keeps Source's first characters), the rest filled with spaces.
Public Sub StrFixSet(ByVal T As LongLong, ByVal W As LongLong, ByVal Source As LongLong, ByVal AtRight As Long)
    Dim n As LongLong, k As LongLong
    n = StrLenB(Source) \ 2
    If n > W Then n = W
    If AtRight = 0 Then
        If n > 0 Then MemCopy T, Source, n * 2
        For k = n To W - 1
            MemInteger(T + k * 2) = 32
        Next
    Else
        If n > 0 Then MemCopy T + (W - n) * 2, Source, n * 2
        For k = 0 To W - n - 1
            MemInteger(T + k * 2) = 32
        Next
    End If
End Sub

' The blanks a number in text may have around it (11-numbers.md "Text -> number", measured).
Public Function IsNumBlank(ByVal U As Long) As Boolean
    Select Case U
    Case 9 To 13, 32, &H85&, &HA0&, &H1680&, &H2000& To &H200A&, &H2028&, &H2029&, &H202F&, &H205F&, &H3000&
        IsNumBlank = True
    End Select
End Function

' The UTF-16 unit I of the text at S; the full-width forms count as the ASCII characters they stand for.
Public Function NumUnit(ByVal S As LongLong, ByVal I As LongLong) As Long
    Dim u As Long
    u = MemInteger(S + I * 2) And &HFFFF&
    If u >= &HFF01& And u <= &HFF5E& Then u = u - &HFEE0&
    NumUnit = u
End Function

' Reads a number in text by the fixed en-US rules of 11-numbers.md "Text -> number" (OLE's parser with
' every syntax allowed, the whole text used): blanks around; + or - before or after; parentheses for
' negative; $ before or after; "," anywhere after the first digit; "." as the decimal point; an E, e, D or
' d exponent; &H hex, &O and & + digit octal. The text ends at its first Chr(0), as OLE reads it.
' Bad text: error 13. The number is its Cnt digits (one per byte at Digs, which the caller frees; no zeros
' at either end) * 10^Pwr. N: the length of the text. For &H, &O and & the result is the place after the
' "&" and nothing else is read; else 0.
Public Function NumScan(ByVal S As LongLong, ByRef N As LongLong, ByRef Digs As LongLong, ByRef Cnt As LongLong, _
    ByRef Pwr As LongLong, ByRef Neg As Boolean) As LongLong
    Dim i As LongLong, u As Long, sign As Long, paren As Boolean, cur As Boolean
    Dim point As Boolean, seen As Boolean
    N = StrLenB(S) \ 2
    For i = 0 To N - 1
        If MemInteger(S + i * 2) = 0 Then N = i: Exit For
    Next
    If N = 0 Then RaiseNumber 13
    i = 0
    Do While i < N
        If Not IsNumBlank(NumUnit(S, i)) Then Exit Do
        i = i + 1
    Loop
    If i < N Then
        If NumUnit(S, i) = 38 Then NumScan = i + 1: Exit Function
    End If
    ' the leading part: blanks, one sign or parenthesis, one $
    Do
        If i >= N Then RaiseNumber 13
        u = NumUnit(S, i)
        If u >= 48 And u <= 57 Then Exit Do
        If IsNumBlank(u) Then
        ElseIf u = 43 Or u = 45 Or u = 40 Then
            If sign <> 0 Or paren Then RaiseNumber 13
            If u = 43 Then sign = 1
            If u = 45 Then sign = -1
            If u = 40 Then paren = True
        ElseIf u = 46 Then
            If i + 1 >= N Then RaiseNumber 13
            u = NumUnit(S, i + 1)
            If u < 48 Or u > 57 Then RaiseNumber 13
            Exit Do
        ElseIf u = 36 And Not cur Then
            cur = True
        Else
            RaiseNumber 13
        End If
        i = i + 1
    Loop
    Digs = MemAlloc(N + 1)
    On Error GoTo Failed
    ' the digits: the significant ones are kept, Pwr is the power of ten of the last
    Do While i < N
        u = NumUnit(S, i)
        If u >= 48 And u <= 57 Then
            seen = True
            If Cnt > 0 Or u <> 48 Then MemByte(Digs + Cnt) = u - 48: Cnt = Cnt + 1
            If point Then Pwr = Pwr - 1
        ElseIf u = 44 And seen Then
        ElseIf u = 46 And Not point Then
            point = True
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    i = NumExponent(S, i, N, Pwr)
    ' the trailing part: blanks, the closing parenthesis, one sign, $
    Do While i < N
        u = NumUnit(S, i)
        If IsNumBlank(u) Then
        ElseIf u = 41 And paren Then
            paren = False
            sign = -2
        ElseIf u = 43 And sign = 0 Then
            sign = 2
        ElseIf u = 45 And sign = 0 And Not paren Then
            sign = -2
        ElseIf u = 36 Then
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    If i < N Or paren Then RaiseNumber 13
    NumTrim Digs, Cnt, Pwr
    Neg = (sign < 0)
    Exit Function
Failed:
    MemFree Digs
    RaisePending
End Function

' The exponent at unit I, if one is there with a digit, is added to Pwr; the result is the place after it
' (else I). One too long to matter counts as 10^8: the number is then too large, or 0.
Public Function NumExponent(ByVal S As LongLong, ByVal I As LongLong, ByVal N As LongLong, ByRef Pwr As LongLong) As LongLong
    Dim j As LongLong, u As Long, down As Boolean, ex As LongLong
    NumExponent = I
    If I >= N Then Exit Function
    u = NumUnit(S, I)
    If u <> 69 And u <> 101 And u <> 68 And u <> 100 Then Exit Function
    j = I + 1
    If j >= N Then Exit Function
    u = NumUnit(S, j)
    If u = 43 Or u = 45 Then
        down = (u = 45)
        j = j + 1
        If j >= N Then Exit Function
        u = NumUnit(S, j)
    End If
    If u < 48 Or u > 57 Then Exit Function
    Do While j < N
        u = NumUnit(S, j)
        If u < 48 Or u > 57 Then Exit Do
        If ex < 100000000 Then ex = ex * 10 + u - 48
        j = j + 1
    Loop
    If down Then Pwr = Pwr - ex Else Pwr = Pwr + ex
    NumExponent = j
End Function

' The trailing zeros say only where the point is.
Public Sub NumTrim(ByVal Digs As LongLong, ByRef Cnt As LongLong, ByRef Pwr As LongLong)
    Do While Cnt > 0
        If MemByte(Digs + Cnt - 1) <> 0 Then Exit Do
        Cnt = Cnt - 1
        Pwr = Pwr + 1
    Loop
End Sub

' Text to an integer of Bits bits (16 for Integer and Byte, 32 for Long, 64 for LongLong; NumScan's
' rules, &H and &O give the bit pattern of the size). Fractions round half to even on the decimal digits.
' Too large: error 6.
Public Function StrToInteger(ByVal S As LongLong, ByVal Bits As Long) As LongLong
    Dim n As LongLong, digs As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, p As LongLong
    Dim v As LongLong, lim As LongLong
    p = NumScan(S, n, digs, cnt, pwr, neg)
    If p > 0 Then StrToInteger = HexOctToInteger(S, n, p, Bits): Exit Function
    v = DigitsToWhole(digs, cnt, pwr, neg)
    If Bits < 64 Then
        If Bits = 16 Then lim = 32768 Else lim = 2147483648^
        If v >= lim Or v < -lim Then RaiseNumber 6
    End If
    StrToInteger = v
End Function

' Text to a Currency, in its units of 1/10000: the digits rounded half to even at the fourth decimal.
Public Function StrToCurrency(ByVal S As LongLong) As LongLong
    Dim n As LongLong, digs As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, p As LongLong, v As LongLong
    p = NumScan(S, n, digs, cnt, pwr, neg)
    If p > 0 Then
        ' a 32-bit pattern is a Long, as in StrToDouble
        v = HexOctToInteger(S, n, p, 64)
        If v >= 2147483648^ And v <= 4294967295^ Then v = v - 4294967296^
        StrToCurrency = v * 10000
    Else
        StrToCurrency = DigitsToWhole(digs, cnt, pwr + 4, neg)
    End If
End Function

' The Cnt digits at Digs * 10^Pwr (NumScan's; freed here) as a LongLong, rounded half to even; error 6
' when it is too large.
Private Function DigitsToWhole(ByVal Digs As LongLong, ByVal Cnt As LongLong, ByVal Pwr As LongLong, ByVal Neg As Boolean) As LongLong
    Dim j As LongLong, v As LongLong, k As LongLong, d As Long, up As Boolean
    Const MINLL As LongLong = -9223372036854775807^ - 1
    On Error GoTo Failed
    ' k: the number of digits before the point; they are summed as a negative number (which reaches
    ' the smallest LongLong)
    k = cnt + pwr
    If cnt = 0 Then k = 0
    If k > 19 Then RaiseNumber 6
    For j = 0 To k - 1
        If j < cnt Then d = MemByte(digs + j) Else d = 0
        If v < (MINLL + d) \ 10 Then RaiseNumber 6
        v = v * 10 - d
    Next
    ' half to even on the first digit after the point
    If k >= 0 And k < cnt Then
        d = MemByte(digs + k)
        If d > 5 Then
            up = True
        ElseIf d = 5 Then
            If k + 1 < cnt Then up = True Else up = ((v Mod 2) <> 0)
        End If
        If up Then
            If v = MINLL Then RaiseNumber 6
            v = v - 1
        End If
    End If
    On Error GoTo 0
    MemFree digs
    If Not neg Then
        If v = MINLL Then RaiseNumber 6
        v = -v
    End If
    DigitsToWhole = v
    Exit Function
Failed:
    MemFree digs
    RaisePending
End Function

' Text to a Double's bits (IsSingle: those of the nearest Single, as a Double): the nearest one, half to
' even, rounded once from all the digits. &H and &O give the number of a Long's pattern ("&HFFFFFFFF" is
' -1, as VB6), more digits than that a LongLong's. Too large: error 6.
Public Function StrToDouble(ByVal S As LongLong, ByVal IsSingle As Boolean) As LongLong
    Dim n As LongLong, digs As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, p As LongLong
    Dim v As LongLong, d As Double, f As Single
    p = NumScan(S, n, digs, cnt, pwr, neg)
    If p > 0 Then
        v = HexOctToInteger(S, n, p, 64)
        If v >= 2147483648^ And v <= 4294967295^ Then v = v - 4294967296^
        If IsSingle Then f = v: d = f Else d = v
        StrToDouble = MemLongLong(VarPtr(d))
        Exit Function
    End If
    v = DigitsToDouble(digs, cnt, pwr, IsSingle)
    MemFree digs
    If v < 0 Then RaiseNumber 6
    If neg Then v = v Or (-9223372036854775807^ - 1)
    StrToDouble = v
End Function

' Text to Boolean: a word of BooleanWord, else a number that is not 0.
Public Function StrToBoolean(ByVal S As LongLong) As Boolean
    Dim w As Long
    w = BooleanWord(S)
    If w <> 0 Then StrToBoolean = (w = 1): Exit Function
    StrToBoolean = (StrToDouble(S, False) And 9223372036854775807^) <> 0
End Function

' 1 for the text True, 2 for False, 0 for any other: True, False, #TRUE# and #FALSE# in any case, blanks around them
' allowed (owner, 2026-12-26).
Public Function BooleanWord(ByVal S As LongLong) As Long
    Dim n As LongLong, i As LongLong, j As LongLong, u As Long, t As String
    n = StrLenB(S) \ 2
    Do While i < n
        If Not IsNumBlank(NumUnit(S, i)) Then Exit Do
        i = i + 1
    Loop
    Do While n > i
        If Not IsNumBlank(NumUnit(S, n - 1)) Then Exit Do
        n = n - 1
    Loop
    If n - i >= 4 And n - i <= 7 Then
        For j = i To n - 1
            u = NumUnit(S, j)
            If u >= 97 And u <= 122 Then u = u - 32
            t = t & ChrW(u)
        Next
        If t = "TRUE" Or t = "#TRUE#" Then BooleanWord = 1
        If t = "FALSE" Or t = "#FALSE#" Then BooleanWord = 2
    End If
End Function

' The Double nearest to Cnt digits (no zeros at either end) * 10^Pwr, as its bits; -1 when it is too large.
' The digits' first 18 times a power of ten, both cut to 62 bits, decide nearly always; when the rest lies
' too close to a half the exact numbers are compared (DecimalCompare).
Public Function DigitsToDouble(ByVal Digs As LongLong, ByVal Cnt As LongLong, ByVal Pwr As LongLong, ByVal IsSingle As Boolean) As LongLong
    Dim w As LongLong, used As Long, i As Long, pt As LongLong, e As Long, er As LongLong, h As LongLong
    Dim be As Long, p As Long, lowest As Long, unit As LongLong, d As LongLong, r As LongLong, up As Boolean, c As Long
    If Cnt = 0 Then Exit Function
    If Cnt + Pwr > 310 Then DigitsToDouble = -1: Exit Function
    If Cnt + Pwr < -330 Then Exit Function
    If Cnt > 18 Then used = 18 Else used = Cnt
    For i = 0 To used - 1
        w = w * 10 + MemByte(Digs + i)
    Next
    ' w * 2^e from 2^61 up to 2^62; er: how much h may be too low
    er = 3
    If Cnt > used Then er = 100
    Do While w < 2147483648^
        w = w * 1073741824^
        e = e - 30
    Loop
    Do While w < 2305843009213693952^
        w = w * 2
        e = e - 1
    Loop
    pt = PowersOfTen() + (Pwr + Cnt - used - PT_FIRST) * 16
    h = MulHigh(w, MemLongLong(pt))
    e = e + MemLongLong(pt + 8) + 62
    If h < 2305843009213693952^ Then h = h * 2: er = er * 2: e = e - 1
    ' the number is h * 2^e; p: how many bits it keeps
    be = e + 61
    If IsSingle Then p = 24: lowest = -149 Else p = 53: lowest = -1074
    If be - lowest + 1 < p Then p = be - lowest + 1
    If p < -1 Then Exit Function
    If p = -1 Then
        ' below half the smallest number, or just that half and more
        If h <= 4611686018427387904^ - er Then Exit Function
        unit = 0
        c = DecimalCompare(Digs, Cnt, Pwr, 1, lowest - 1)
        up = c > 0
        e = lowest
    Else
        unit = 1
        For i = 1 To 62 - p
            unit = unit * 2
        Next
        d = h \ unit
        r = h - d * unit
        If r > unit \ 2 Then
            up = True
        ElseIf r + er > unit \ 2 Then
            c = DecimalCompare(Digs, Cnt, Pwr, 2 * d + 1, e + 61 - p)
            If c = 0 Then up = (d And 1) = 1 Else up = c > 0
        End If
        e = e + 62 - p
    End If
    If up Then d = d + 1
    If d = 0 Then Exit Function
    ' d * 2^e as a Double
    If IsSingle Then
        If be > 127 Or (be = 127 And d = 16777216) Then DigitsToDouble = -1: Exit Function
        Do While d < 4503599627370496^
            d = d * 2
            e = e - 1
        Loop
    ElseIf p < 53 Then
        DigitsToDouble = d
        Exit Function
    End If
    d = (e + 1074) * 4503599627370496^ + d
    If d >= 9218868437227405312^ Then d = -1
    DigitsToDouble = d
End Function

' The digits * 10^Pwr against M * 2^E, exactly: -1, 0 or 1. Beyond 800 digits it only matters that more
' follow.
Private Function DecimalCompare(ByVal Digs As LongLong, ByVal Cnt As LongLong, ByVal Pwr As LongLong, ByVal M As LongLong, ByVal E As Long) As Long
    Dim a As LongLong, b As LongLong, i As Long, n As Long, c As LongLong, f As LongLong, r As Long
    a = MemAlloc(BIG_BYTES * 2)
    b = a + BIG_BYTES
    For i = 0 To BIG_BYTES * 2 - 4 Step 4
        MemLong(a + i) = 0
    Next
    If Cnt > 800 Then n = 800 Else n = Cnt
    Pwr = Pwr + Cnt - n
    f = 1
    For i = 0 To n - 1
        c = c * 10 + MemByte(Digs + i)
        f = f * 10
        If f = 1000000000 Or i = n - 1 Then
            BigStep a, f, c
            f = 1
            c = 0
        End If
    Next
    BigAdd b, M
    If Pwr >= 0 Then BigScale a, 5, Pwr Else BigScale b, 5, -Pwr
    i = Pwr - E
    If i >= 0 Then BigScale a, 2, i Else BigScale b, 2, -i
    r = BigCompare(a, b)
    MemFree a
    If r = 0 And Cnt > n Then r = 1
    DecimalCompare = r
End Function

' Val (11-numbers.md): the number at the start of the text, all blanks left out, by VB6's rules; 0 when
' there is none. The bits of a Double.
Public Function StrVal(ByVal S As LongLong) As LongLong
    Dim n As LongLong, t As LongLong, digs As LongLong, i As LongLong, k As LongLong, u As Long, v As LongLong
    Dim cnt As LongLong, pwr As LongLong, neg As Boolean, point As Boolean, seen As Boolean, bad As Long, used As Long, d As Double
    k = StrLenB(S) \ 2
    If k = 0 Then Exit Function
    ' the text without its blanks, then room for the digits
    t = MemAlloc(k * 3 + 2)
    digs = t + k * 2
    For i = 0 To k - 1
        u = MemInteger(S + i * 2) And &HFFFF&
        If u = 0 Then Exit For
        If u <> 9 And u <> 10 And u <> 13 And u <> 32 And u <> &H3000& Then
            MemInteger(t + n * 2) = MemInteger(S + i * 2)
            n = n + 1
        End If
    Next
    i = 0
    If n > 0 Then u = NumUnit(t, 0) Else u = 0
    If u = 38 Then
        i = 1
        v = HexOctRead(t, n, i, used)
        If i < n Then u = NumUnit(t, i) Else u = 0
        If used > 64 Or (u = 37 And used > 16) Or (u = 38 And used > 32) Then
            bad = 6
        ElseIf used <= 16 And v >= 32768 And u <> 38 And u <> 64 And u <> 33 And u <> 35 Then
            v = v - 65536
        ElseIf used = 32 Then
            v = v - 4294967296^
        End If
        d = v
        v = MemLongLong(VarPtr(d))
    Else
        If u = 45 Or u = 43 Then neg = (u = 45): i = 1
        Do While i < n
            u = NumUnit(t, i)
            If u >= 48 And u <= 57 Then
                seen = True
                If cnt > 0 Or u <> 48 Then MemByte(digs + cnt) = u - 48: cnt = cnt + 1
                If point Then pwr = pwr - 1
            ElseIf u = 46 And Not point Then
                point = True
            Else
                Exit Do
            End If
            i = i + 1
        Loop
        If seen Then
            i = NumExponent(t, i, n, pwr)
            NumTrim digs, cnt, pwr
            If i < n Then u = NumUnit(t, i) Else u = 0
            If cnt = 0 Then
            ElseIf u = 37 Then
                bad = SuffixCheck(digs, cnt, pwr, neg, 0, 32767)
            ElseIf u = 38 Then
                bad = SuffixCheck(digs, cnt, pwr, neg, 0, 2147483647)
            ElseIf u = 64 Then
                bad = SuffixCheck(digs, cnt, pwr, neg, 4, 9223372036854775807^)
            End If
            If bad = 0 Then v = DigitsToDouble(digs, cnt, pwr, False)
            If v < 0 Then bad = 6
            If neg And bad = 0 Then v = v Or (-9223372036854775807^ - 1)
        End If
    End If
    MemFree t
    If bad <> 0 Then RaiseNumber bad
    StrVal = v
End Function

' Whether a number may have its type character: 13 for more than Decimals decimals, 6 when it (times
' 10^Decimals) is above Highest or below -Highest - 1, else 0.
Public Function SuffixCheck(ByVal Digs As LongLong, ByVal Cnt As LongLong, ByVal Pwr As LongLong, ByVal Neg As Boolean, _
    ByVal Decimals As Long, ByVal Highest As LongLong) As Long
    Dim v As LongLong, i As LongLong, d As Long
    Pwr = Pwr + Decimals
    If Pwr < 0 Then SuffixCheck = 13: Exit Function
    If Cnt + Pwr > 19 Then SuffixCheck = 6: Exit Function
    If Neg Then Highest = -Highest - 1 Else Highest = -Highest
    ' summed as a negative number
    For i = 0 To Cnt + Pwr - 1
        If i < Cnt Then d = MemByte(Digs + i) Else d = 0
        If v < (Highest + d) \ 10 Then SuffixCheck = 6: Exit Function
        v = v * 10 - d
    Next
End Function

' The &H / &O / & + digit forms (From is the unit after "&"): the bits of the number, taken as the
' pattern of a Bits-bit integer ("&HFFFF" is -1 as an Integer); more bits than that: error 6. An Integer also takes the pattern of a Long
' whose value fits, as VB6: "&HFFFFFFFE" is -2 (m170).
Public Function HexOctToInteger(ByVal S As LongLong, ByVal N As LongLong, ByVal From As LongLong, ByVal Bits As Long) As LongLong
    Dim i As LongLong, used As Long, v As LongLong
    i = From
    v = HexOctRead(S, N, i, used)
    If used < 0 Then RaiseNumber 13
    Do While i < N
        If Not IsNumBlank(NumUnit(S, i)) Then RaiseNumber 13
        i = i + 1
    Loop
    If Bits = 16 And used > 16 And used <= 32 Then
        If v >= 2147483648^ Then v = v - 4294967296^
        If v < -32768 Or v > 32767 Then RaiseNumber 6
        used = 16
    End If
    If used > Bits Then RaiseNumber 6
    If Bits = 16 And v >= 32768 Then v = v - 65536
    If Bits = 32 And v >= 2147483648^ Then v = v - 4294967296^
    HexOctToInteger = v
End Function

' Reads H, O or nothing and the hex or octal digits from unit I on, and leaves I after them. Used: how many
' bits the number has (65 for more than 64), -1 when there is no digit. The result is its 64 bits.
Public Function HexOctRead(ByVal S As LongLong, ByVal N As LongLong, ByRef I As LongLong, ByRef Used As Long) As LongLong
    Dim u As Long, sh As Long, base As Long, d As Long, seen As Boolean
    Dim hi As LongLong, lo As LongLong, f As LongLong, carry As LongLong
    Used = -1
    If I >= N Then Exit Function
    u = NumUnit(S, I)
    sh = 3
    If u = 72 Or u = 104 Then
        sh = 4: I = I + 1
    ElseIf u = 79 Or u = 111 Then
        I = I + 1
    End If
    If sh = 4 Then base = 16: f = 268435456 Else base = 8: f = 536870912
    Do While I < N
        u = NumUnit(S, I)
        If u >= 48 And u <= 57 Then
            d = u - 48
        ElseIf u >= 65 And u <= 70 Then
            d = u - 55
        ElseIf u >= 97 And u <= 102 Then
            d = u - 87
        Else
            Exit Do
        End If
        If d >= base Then Exit Do
        If Used < 0 Then Used = 0
        If Used > 0 Then
            Used = Used + sh
        ElseIf d > 0 Then
            Used = 1
            If d >= 2 Then Used = 2
            If d >= 4 Then Used = 3
            If d >= 8 Then Used = 4
        End If
        If Used > 64 Then
            ' still read to the end first: bad text is error 13 before the overflow
            Used = 65
        Else
            carry = lo \ f
            lo = (lo Mod f) * base + d
            hi = hi * base + carry
        End If
        I = I + 1
    Loop
    If hi >= 2147483648^ Then hi = hi - 4294967296^
    HexOctRead = hi * 4294967296^ + lo
End Function
