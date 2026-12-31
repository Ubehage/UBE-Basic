Attribute VB_Name = "PatchMaker"
' Code that is changed while the program runs (compiler/DESIGN.md "Changing code in break mode"): compares the LLVM texts of the program that runs
' with those of the changed one, and writes the texts of a small library with only the procedures that differ. What exists in the program is written
' there as a number, its address. Every other difference is a reason to refuse: then the program must be started again.
Option Explicit

#If UBE Then
Private Type LlFile
    Name As String
    Moves As String                 ' how its lines moved, "from-to>new ..." (the option -moved); "": not known
    Same As Boolean                 ' both texts are the same
    IsRead As Boolean               ' its definitions are noted
    IsOld As Boolean                ' (and as those of the old text too)
    At As Long                      ' a module of the project's own: where the text says that its lines are in the debugger's map, and how many bytes; 0: it is none
    Lines As Long
    Place As Long                   ' and where they are to be
    Out As TextBuilder              ' what the patch has of it
    Head As String                  ' its first lines: attributes, types
    Queue() As Long                 ' the definitions to write
    Queued As Long
    Written As Long
    Declared As String              ' the LLVM functions that it needs, "|name|name|"
    Outside As String               ' what other texts of the patch have, or a system library
End Type

' A text, as bytes: there are two of each file
Private Type LlText
    B() As Byte
    Size As Long
End Type

Private Type LlDef
    Name As String
    File As Long
    Side As Long                    ' 0 the program's, 1 the changed one's
    At As Long                      ' its first byte, and how many
    Size As Long
    IsFunc As Boolean
    IsHere As Boolean               ' the module's own: internal, private or one of several copies
    NextOne As Long                 ' in its bucket
    Mate As Long                    ' the definition it was compared with + 1,
    IsSame As Boolean               ' and the result
    Taken As Boolean
    HasOver As Boolean              ' a procedure that differs: the patch has a form of it that goes on where the old one is (WriteOver),
    WhyNot As String                ' or why not
    Moved As Boolean                ' the table of a procedure whose code is as before: it is written over the one there is
End Type

' The debugger's map has so many bytes more with -edit (CodeGen.EDIT_ROOM).
Public Const MAP_ROOM As Long = 4194304
Private Const BUCKETS As Long = 65536
Private Const TABLE_ENTRY As String = "{ ptr, ptr, i64, i64, ptr, i64, i64, ptr, ptr, i64, i64, i64 } "   ' CodeGen's DEBUG_ENTRY
Private Const PROC_ENTRY As String = "{ ptr, i64, i64, ptr } "
Private Const TYPE_ENTRY As String = "{ ptr, ptr, i64, ptr } "
Private Const FOUR As String = "{ i64, ptr, i64, ptr, ptr, ptr }"

Private mFiles() As LlFile
Private mFileCount As Long
Private mTexts() As LlText          ' 2 * file + side
Private mDefs() As LlDef
Private mDefCount As Long
Private mFirst() As Long            ' per bucket the first definition + 1
Private mBook() As LongLong         ' what runs: the addresses,
Private mBookName() As String
Private mBookNext() As Long
Private mBookCount As Long
Private mBookFirst() As Long
Private mWhy As String              ' why the program must be started again
Private mLlvm As String             ' the declarations of LLVM's own functions, "|name|declare ...|"
Private mPrefix(0 To 31) As String  ' SameDef: the running numbers of a procedure, how far they moved
Private mShift(0 To 31) As Long
Private mShifts As Long
Private mFree As Long               ' the debugger's map: its free part
Private mFreeEnd As Long
Private mImports As String          ' what the changed program calls of the system: lines "library|name"
Private mNeeds As String            ' and what of that the patch calls
Private mIsData As Boolean          ' a table is written, not a procedure
Private mSpots() As String          ' addresses in tables of the program that get another value: the table's name,
Private mSpotAt() As Long           ' how far in it,
Private mSpotTo() As String         ' the name of what stands there then ("": nothing),
Private mSpotFile() As Long         ' and the text that names it
Private mSpotCount As Long

' What the text of a procedure tells about how it can go on in another version of it: side 0 the old one, 1 the new one
Private Type LlProc
    Def As Long
    Count As Long                   ' its statements: line, 1 one can stop there + 2 first of the line + 4 leaves a block at an Else or Case + 8 End If, End Select, and the block;
    Line() As Long
    Info() As Long
    Block() As Long
    EndLine() As Long               ' where that block ends (4)
    Blocks As Long                  ' its With (1) and SyncLock (2) blocks: the one around each, and the statement that begins it
    Up() As Long
    Kind() As Long
    Header() As Long
    Slots As Long                   ' the variables in the frame,
    Slot() As String
    Kept As Long                    ' and the hidden ones: which variable of the frame, the statement and the kind
    KeptAt() As Long
    KeptStmt() As Long
    KeptKind() As String
    Hands As Long                   ' the labels of its handlers
    Hand() As String
    Sites As Long                   ' the statement of each GoSub
    Site() As Long
    Labels As Long                  ' the lines with a label
    Label() As Long
End Type
Private Type MovedLines
    Count As Long
    First() As Long
    Last() As Long
    Now() As Long
End Type
Private Const IS_HEADER As Long = &H40000000     ' in the map of the statements: it begins a block that is another now

' Names: the texts "m3-Calls.ll|entry.ll|...", also those of the library that are not made anew (Compilation.IsHad). Folder: where the texts of the program
' are that runs, 0 to Newest under it, NewFolder: those of the changed one, both with a separator at the end. Moved: Compilation.Moved. Maps: the linker's lists "file|file|", first the program's, then those of its patches; Anchors: for each the address of dbg.program or
' UbePatch, with a comma between. Places: Compilation.Places. Imports: what the program calls of the system's libraries; only what the patch calls is
' left of it. Gives the texts of the patch in Files (Count = 0: nothing has changed); else the reason why not.
Public Function MakePatch(ByVal Names As String, ByVal Places As String, ByVal Moved As String, ByVal Folder As String, ByVal Newest As Long, ByVal NewFolder As String, ByVal Maps As String, ByVal Anchors As String, _
    ByVal Linux As Boolean, ByRef Imports As String, ByRef Files() As String, ByRef Count As Long) As String
    Dim w() As String, a() As String, k As Long, n As Long, table As String, extern As String, entries As Long, before As LongLong, was As LongLong, s As String
    Dim tables As String, tableCount As Long, mods As String, modCount As Long, more As Boolean, spots As String, seen As String, was1 As Long
    Forget
    Count = 0
    mImports = vbLf & Imports: Imports = ""
    s = ReadTextFile(Folder & Newest & PathSeparator() & "places.txt")
    k = InStr(s, "|")
    If k = 0 Then MakePatch = "the folder " & Folder & Newest & " is not of this program": Exit Function
    mFree = CLng(Left$(s, k - 1)): mFreeEnd = CLng(Mid$(s, k + 1))
    w = Split(Names, "|")
    ReDim mFiles(0 To UBound(w) + 1)
    ReDim mTexts(0 To 2 * UBound(w) + 3)
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            mFiles(mFileCount).Name = w(k)
            If FileExists(NewFolder & w(k)) Then
                ' (a patch has only the texts that were made for it: of the others an older one holds)
                For was1 = Newest To 0 Step -1
                    s = Folder & was1 & PathSeparator() & w(k)
                    If FileExists(s) Then mTexts(2 * mFileCount).Size = ReadBytesFile(s, mTexts(2 * mFileCount).B): Exit For
                Next
                mTexts(2 * mFileCount + 1).Size = ReadBytesFile(NewFolder & w(k), mTexts(2 * mFileCount + 1).B)
                mFiles(mFileCount).Same = SameBytes(mFileCount)
            Else
                mFiles(mFileCount).Same = True
            End If
            If w(k) Like "m#*-*" Then
                s = Mid$(w(k), 2, InStr(w(k), "-") - 2)
                If InStr(Places, "|" & s & ":") > 0 Then
                    a = Split(Mid$(Places, InStr(Places, "|" & s & ":") + 1), "|")
                    a = Split(a(0), ":")
                    mFiles(mFileCount).At = CLng(a(1)): mFiles(mFileCount).Lines = CLng(a(2))
                End If
                If InStr(Moved, "|" & s & "=") > 0 Then
                    a = Split(Mid$(Moved, InStr(Moved, "|" & s & "=") + Len(s) + 2), "|")
                    mFiles(mFileCount).Moves = a(0)
                End If
            End If
            If Not mFiles(mFileCount).Same Then n = n + 1
            mFileCount = mFileCount + 1
        End If
    Next
    If n = 0 Then Forget: Exit Function
    For k = 0 To mFileCount - 1
        If Not mFiles(k).Same Then ReadDefs k, 0: ReadDefs k, 1: mFiles(k).IsRead = True
    Next
    ' what differs: first the declarations, for the better reasons
    n = mDefCount
    For k = 0 To n - 1
        If mDefs(k).Side = 1 And mWhy = "" Then If Left$(mDefs(k).Name, 6) = "dbg.m." And Not mDefs(k).IsHere Then LookModule k
    Next
    For k = 0 To n - 1
        If mDefs(k).Side = 1 And mWhy = "" Then Look k
    Next
    If mWhy = "" Then
        w = Split(Maps, "|"): a = Split(Anchors, ",")
        For k = 0 To UBound(a)
            ReadMap w(k), IIf(k = 0, "dbg.program", "UbePatch"), CLngLng(a(k)), Linux
        Next
    End If
    ' what the tables of events and the like name now
    For k = 0 To mSpotCount - 1
        If mWhy = "" Then
            was = AddressOfName(mSpots(k), False)
            If was = 0 Then mWhy = Reason(mSpots(k), -1): Exit For
            s = "null"
            If mSpotTo(k) <> "" Then
                mIsData = True
                s = RefText(mSpotFile(k), mSpotTo(k), True)
                If Left$(s, 1) = "@" And InStr(seen, vbLf & s & " ") = 0 Then seen = seen & vbLf & s & " = external global i8"
            End If
            If spots <> "" Then spots = spots & ", "
            spots = spots & "{ i64, ptr } { i64 " & (was + mSpotAt(k)) & ", ptr " & s & " }"
        End If
    Next
    If seen <> "" Then seen = Mid$(seen, 2) & vbLf
    ' the procedures, and all that they need and the program has not
    Do
        more = False
        For k = 0 To mFileCount - 1
            Do While mFiles(k).Written < mFiles(k).Queued And mWhy = ""
                n = mFiles(k).Queue(mFiles(k).Written)
                WriteDef n
                If IsProc(n) Then If FindDef(mDefs(n).Name, k, 0) >= 0 Then WriteOver FindDef(mDefs(n).Name, k, 0), n
                mFiles(k).Written = mFiles(k).Written + 1
                more = True
            Loop
        Next
    Loop While more
    If mWhy <> "" Then MakePatch = mWhy: Forget: Exit Function
    ReDim Files(0 To mFileCount + 1)
    For k = 0 To mDefCount - 1
        s = mDefs(k).Name
        If Not mDefs(k).Taken Then
        ElseIf IsProc(k) Then
            ' (a new one needs no jump: only new code knows it)
            before = AddressOfName(s, False)
            If before <> 0 Then
                was = AddressOfName("dbg.p." & s, True)
                If was = 0 Then MakePatch = PlainName(s) & " is not in the program": Forget: Count = 0: Exit Function
                If entries > 0 Then table = table & ", "
                table = table & FOUR & " { i64 " & before & ", ptr @""" & s & """, i64 " & was & ", ptr @""dbg.p." & s & """, ptr " & IIf(mDefs(k).HasOver, "@""dbg.v." & s & """", "null") & _
                    ", ptr getelementptr inbounds (i8, ptr @why." & entries & ", i64 8) }"
                extern = extern & "@""" & s & """ = external global i8" & vbLf & "@""dbg.p." & s & """ = external global i8" & vbLf & _
                    IIf(mDefs(k).HasOver, "@""dbg.v." & s & """ = external global i8" & vbLf, "") & TextConst("@why." & entries, mDefs(k).WhyNot)
                entries = entries + 1
            End If
        ElseIf mDefs(k).Moved Then
            If tableCount > 0 Then tables = tables & ", "
            tables = tables & "{ i64, ptr } { i64 " & AddressOfName(s, True) & ", ptr @""dbg.o." & Mid$(s, 7) & """ }"
            extern = extern & "@""dbg.o." & Mid$(s, 7) & """ = external global i8" & vbLf
            tableCount = tableCount + 1
        ElseIf Left$(s, 6) = "dbg.m." And Not mDefs(k).IsHere Then
            If modCount > 0 Then mods = mods & ", "
            mods = mods & "{ i64, ptr } { i64 " & AddressOfName(s, False) & ", ptr @""" & s & """ }"
            extern = extern & "@""" & s & """ = external global i8" & vbLf
            modCount = modCount + 1
        End If
    Next
    If entries + tableCount + modCount + mSpotCount > 0 Then
        For k = 0 To mFileCount - 1
            If mFiles(k).Queued > 0 Then
                Files(Count) = NewFolder & "patch-" & mFiles(k).Name
                PutText Files(Count), mFiles(k).Head & Declares(mFiles(k).Declared) & Externals(k) & mFiles(k).Out.ToText()
                Count = Count + 1
            End If
        Next
        Imports = mNeeds
        WriteTextFile NewFolder & "places.txt", mFree & "|" & mFreeEnd
        Files(Count) = NewFolder & "patch.ll"
        PutText Files(Count), "target triple = ""x86_64-pc-" & IIf(Linux, "linux-gnu", "windows-msvc") & """" & vbLf & extern & _
            "@UbeProcs = internal constant [" & entries & " x " & FOUR & "] " & IIf(entries = 0, "zeroinitializer", "[" & table & "]") & ", align 8" & vbLf & _
            "@UbeTables = internal constant [" & tableCount & " x { i64, ptr }] " & IIf(tableCount = 0, "zeroinitializer", "[" & tables & "]") & ", align 8" & vbLf & _
            "@UbeModules = internal constant [" & modCount & " x { i64, ptr }] " & IIf(modCount = 0, "zeroinitializer", "[" & mods & "]") & ", align 8" & vbLf & _
            seen & "@UbeSpots = internal constant [" & mSpotCount & " x { i64, ptr }] " & IIf(mSpotCount = 0, "zeroinitializer", "[" & spots & "]") & ", align 8" & vbLf & _
            "@UbePatch = " & IIf(Linux, "", "dllexport ") & "constant { i64, ptr, i64, ptr, i64, ptr, i64, ptr } { i64 " & entries & ", ptr @UbeProcs, i64 " & tableCount & ", ptr @UbeTables, i64 " & _
            modCount & ", ptr @UbeModules, i64 " & mSpotCount & ", ptr @UbeSpots }, align 8" & vbLf & _
            IIf(Linux, "", Mover("memset", "i32") & Mover("memcpy", "ptr") & Mover("memmove", "ptr") & Prober() & "@_fltused = constant i32 39029, align 4" & vbLf)
        Count = Count + 1
    End If
    Forget
End Function

Private Sub Forget()
    Erase mFiles: Erase mTexts: Erase mDefs: Erase mBook: Erase mBookName: Erase mBookNext
    ReDim mSpots(0 To 15): ReDim mSpotAt(0 To 15): ReDim mSpotTo(0 To 15): ReDim mSpotFile(0 To 15)
    mSpotCount = 0
    mFileCount = 0: mDefCount = 0: mBookCount = 0: mWhy = "": mLlvm = "|": mNeeds = "": mImports = ""
    ReDim mFirst(0 To BUCKETS - 1): ReDim mBookFirst(0 To BUCKETS - 1)
    ReDim mDefs(0 To 1023): ReDim mBook(0 To 4095): ReDim mBookName(0 To 4095): ReDim mBookNext(0 To 4095)
End Sub

' What LLVM calls by itself to fill and copy memory: the program has it.
Private Function Mover(ByVal Name As String, ByVal Second As String) As String
    Dim a As LongLong
    a = AddressOfName(Name, False)
    If a <> 0 Then Mover = "define ptr @" & Name & "(ptr %d, " & Second & " %s, i64 %n) ""no-builtins"" {" & vbLf & "  %r = tail call ptr inttoptr (i64 " & a & " to ptr)(ptr %d, " & Second & " %s, i64 %n)" & vbLf & _
        "  ret ptr %r" & vbLf & "}" & vbLf
End Function

' What a procedure with a large frame calls first, on Windows. It must leave rax as it is.
Private Function Prober() As String
    Dim a As LongLong
    a = AddressOfName("__chkstk", False)
    If a <> 0 Then Prober = "module asm "".text""" & vbLf & "module asm "".globl __chkstk""" & vbLf & "module asm ""__chkstk:""" & vbLf & _
        "module asm ""movabsq $" & a & ", %r11""" & vbLf & "module asm ""jmpq *%r11""" & vbLf
End Function

' ---------------------------------------------------------------- the texts

Private Function SameBytes(ByVal F As Long) As Boolean
    Dim k As Long, n As Long
    n = mTexts(2 * F).Size
    If n <> mTexts(2 * F + 1).Size Then Exit Function
    For k = 0 To n - 1
        If mTexts(2 * F).B(k) <> mTexts(2 * F + 1).B(k) Then Exit Function
    Next
    SameBytes = True
End Function

' (one letter for each byte: names outside ASCII stay what they are when they are written back)
Private Function Piece(ByRef B() As Byte, ByVal At As Long, ByVal Size As Long) As String
    Dim k As Long
    Piece = Space$(Size)
    For k = 0 To Size - 1
        Mid$(Piece, k + 1, 1) = ChrW$(B(At + k))
    Next
End Function

Private Sub PutText(ByVal Path As String, ByVal Text As String)
    Dim b() As Byte, k As Long
    ReDim b(0 To Len(Text))
    For k = 1 To Len(Text)
        b(k - 1) = AscW(Mid$(Text, k, 1))
    Next
    WriteBytesFile Path, b, Len(Text)
End Sub

Private Function IsWord(ByVal C As Byte) As Boolean
    Select Case C
    Case 48 To 57, 65 To 90, 97 To 122, 95, 46, 36: IsWord = True
    End Select
End Function

' The name after the @ or % at At (with its quotation marks not in it): Past is behind it.
Private Function NameAt(ByRef B() As Byte, ByVal At As Long, ByRef Past As Long, ByRef Quoted As Boolean) As String
    Dim k As Long
    k = At + 1
    Quoted = (B(k) = 34)
    If Quoted Then
        k = k + 1
        Do While B(k) <> 34
            k = k + 1
        Loop
        NameAt = Piece(B, At + 2, k - At - 2)
        Past = k + 1
    Else
        Do While IsWord(B(k))
            k = k + 1
        Loop
        NameAt = Piece(B, At + 1, k - At - 1)
        Past = k
    End If
End Function

Private Function Starts(ByRef B() As Byte, ByVal At As Long, ByVal Text As String) As Boolean
    Dim k As Long
    For k = 1 To Len(Text)
        If At + k - 1 > UBound(B) Then Exit Function
        If B(At + k - 1) <> AscW(Mid$(Text, k, 1)) Then Exit Function
    Next
    Starts = True
End Function

' A name with a running number, which another text may give to something else.
Private Function IsNumbered(ByVal Name As String) As Boolean
    Dim k As Long
    If Left$(Name, 5) = "llvm." Then Exit Function
    k = InStrRev(Name, ".")
    If k = 0 Or k = Len(Name) Then Exit Function
    IsNumbered = Not (Mid$(Name, k + 1) Like "*[!0-9]*")
End Function

Private Function HashOf(ByVal Key As String) As Long
    Dim h As Long, k As Long
    For k = 1 To Len(Key)
        h = ((h And &HFFFFFF) * 33 + AscW(Mid$(Key, k, 1))) And &H7FFFFFFF
    Next
    HashOf = h And (BUCKETS - 1)
End Function

' Notes every definition of file F, side Side.
Private Sub ReadDefs(ByVal F As Long, ByVal Side As Long)
    Dim i As Long, n As Long, e As Long, k As Long, s As String, isQuoted As Boolean, past As Long, t As Long
    t = 2 * F + Side
    n = mTexts(t).Size
    Do While i < n
        e = i
        Do While e < n
            If mTexts(t).B(e) = 10 Then Exit Do
            e = e + 1
        Loop
        Select Case mTexts(t).B(i)
        Case 64
            s = NameAt(mTexts(t).B, i, past, isQuoted)
            If Not Starts(mTexts(t).B, past, " = external ") Then AddDef F, Side, s, i, e - i + 1, False, Not (Starts(mTexts(t).B, past, " = global") Or Starts(mTexts(t).B, past, " = constant"))
        Case 100
            k = i
            Do While mTexts(t).B(k) <> 64 And k < e
                k = k + 1
            Loop
            s = NameAt(mTexts(t).B, k, past, isQuoted)
            If Starts(mTexts(t).B, i, "define") Then
                k = i
                Do
                    i = e + 1: e = i
                    Do While mTexts(t).B(e) <> 10
                        e = e + 1
                    Loop
                Loop Until mTexts(t).B(i) = 125
                AddDef F, Side, s, k, e - k + 1, True, Starts(mTexts(t).B, k, "define internal") Or Starts(mTexts(t).B, k, "define linkonce")
            ElseIf Side = 1 And Left$(s, 5) = "llvm." Then
                If InStr(mLlvm, "|" & s & "|") = 0 Then mLlvm = mLlvm & s & "|" & Piece(mTexts(t).B, i, e - i) & "|"
            End If
        Case 97, 116, 37
            If Side = 1 Then mFiles(F).Head = mFiles(F).Head & Piece(mTexts(t).B, i, e - i + 1)
        End Select
        i = e + 1
    Loop
End Sub

Private Sub AddDef(ByVal F As Long, ByVal Side As Long, ByVal Name As String, ByVal At As Long, ByVal Size As Long, ByVal IsFunc As Boolean, ByVal IsHere As Boolean)
    Dim h As Long
    If mDefCount > UBound(mDefs) Then ReDim Preserve mDefs(0 To 2 * mDefCount)
    mDefs(mDefCount).Name = Name: mDefs(mDefCount).File = F: mDefs(mDefCount).Side = Side
    mDefs(mDefCount).At = At: mDefs(mDefCount).Size = Size: mDefs(mDefCount).IsFunc = IsFunc: mDefs(mDefCount).IsHere = IsHere
    h = HashOf(Name)
    mDefs(mDefCount).NextOne = mFirst(h)
    mDefCount = mDefCount + 1
    mFirst(h) = mDefCount
End Sub

' The definition of Name in file F; -1: there is none.
Private Function FindDef(ByVal Name As String, ByVal F As Long, ByVal Side As Long) As Long
    Dim k As Long
    k = mFirst(HashOf(Name))
    Do While k > 0
        If mDefs(k - 1).File = F And mDefs(k - 1).Side = Side Then If mDefs(k - 1).Name = Name Then Exit Do
        k = mDefs(k - 1).NextOne
    Loop
    FindDef = k - 1
End Function

' ---------------------------------------------------------------- what differs

' A procedure that can be led to another one: CodeGen gave it the room for the jump.
Private Function IsProc(ByVal D As Long) As Boolean
    Dim t As Long, k As Long
    If Not mDefs(D).IsFunc Or mDefs(D).IsHere Then Exit Function
    t = 2 * mDefs(D).File + mDefs(D).Side
    k = mDefs(D).At
    Do While mTexts(t).B(k) <> 10
        If mTexts(t).B(k) = 112 Then If Starts(mTexts(t).B, k, "patchable-function") Then IsProc = True: Exit Function
        k = k + 1
    Loop
End Function

' Definition D of the changed program: is it as before? A procedure of the project's own may differ, and what is new is taken when something
' needs it; nothing else.
Private Sub Look(ByVal D As Long)
    Dim o As Long, s As String
    s = mDefs(D).Name
    If IsNumbered(s) Or Left$(s, 4) = "dbg." Then Exit Sub
    ' (what the PerThread variables hold is freed as the threads have them: Compilation.FitThreadVars)
    If Right$(s, 12) = ".$threadvars" Then Exit Sub
    o = FindDef(s, mDefs(D).File, 0)
    If Right$(s, 6) = ".$late" Then
        ' (when nothing was called by name yet, another text has the empty one)
        If o >= 0 Then If SameDef(o, D) Then Exit Sub
        AddSpot Left$(s, Len(s) - 6) & ".$ci", 56, s, mDefs(D).File
        Exit Sub
    End If
    If o < 0 Then
        If IsProc(D) Then Take D: Take FindDef("dbg.p." & s, mDefs(D).File, 1)
        Exit Sub
    End If
    If Not SameDef(o, D) Then
        If InStr(s, ".$ev.") > 0 Or Right$(s, 7) = ".$hooks" Then If LookPointers(o, D) Then Exit Sub
        If Not (IsProc(D) And IsProc(o)) Then mWhy = Reason(s, mDefs(D).File): Exit Sub
        Take D
        Take FindDef("dbg.p." & s, mDefs(D).File, 1)
    ElseIf IsProc(D) Then
        ' the same code: but its lines may have moved, or a variable has another name
        If Not (SameTable(D, "") And SameTable(D, ".s") And SameTable(D, ".b") And SameTable(D, ".l")) Then
            o = FindDef("dbg.p." & s, mDefs(D).File, 1)
            If o >= 0 Then mDefs(o).Moved = True
            Take o
        End If
    End If
End Sub

Private Sub AddSpot(ByVal Table As String, ByVal At As Long, ByVal Now As String, ByVal F As Long)
    If mSpotCount > UBound(mSpots) Then
        ReDim Preserve mSpots(0 To 2 * mSpotCount): ReDim Preserve mSpotAt(0 To 2 * mSpotCount)
        ReDim Preserve mSpotTo(0 To 2 * mSpotCount): ReDim Preserve mSpotFile(0 To 2 * mSpotCount)
    End If
    mSpots(mSpotCount) = Table: mSpotAt(mSpotCount) = At: mSpotTo(mSpotCount) = Now: mSpotFile(mSpotCount) = F
    mSpotCount = mSpotCount + 1
End Sub

' O and D are a table of handlers, or the $hooks of a class: are they the same but for which procedures they name? Then these are written into the table.
Private Function LookPointers(ByVal O As Long, ByVal D As Long) As Boolean
    Dim a() As String, b() As String, k As Long, at As Long, now As String
    a = Split(DefText(O), "ptr "): b = Split(DefText(D), "ptr ")
    If UBound(a) <> UBound(b) Or a(0) <> b(0) Then Exit Function
    For k = 1 To UBound(a)
        If Tail(a(k)) <> Tail(b(k)) Then Exit Function
    Next
    ' ($ev: their number is before them)
    If InStr(mDefs(D).Name, ".$ev.") > 0 Then at = 8
    For k = 1 To UBound(a)
        If a(k) <> b(k) Then
            now = ""
            If Left$(b(k), 2) = "@""" Then
                now = Mid$(b(k), 3, InStr(3, b(k), """") - 3)
            ElseIf Left$(b(k), 4) <> "null" Then
                Exit Function
            End If
            AddSpot mDefs(D).Name, at + 8 * (k - 1), now, mDefs(D).File
        End If
    Next
    LookPointers = True
End Function

Private Function DefText(ByVal D As Long) As String
    Dim s As String, p As Long
    s = Piece(mTexts(2 * mDefs(D).File + mDefs(D).Side).B, mDefs(D).At, mDefs(D).Size)
    p = InStr(s, "} {")                  ' (after the type)
    If p > 0 Then s = Mid$(s, p)
    DefText = s
End Function

' What follows the name in a list.
Private Function Tail(ByVal S As String) As String
    Dim p As Long
    p = 1
    If Left$(S, 2) = "@""" Then p = InStr(3, S, """") + 1
    If Left$(S, 4) = "null" Then p = 5
    Tail = Mid$(S, p)
End Function

' Why a difference in the definition Name of the text needs a new start.
Private Function Reason(ByVal Name As String, ByVal F As Long) As String
    Dim p As Long
    p = InStr(Name, ".$")
    If Name = "UbeTypeLibrary" Then
        Reason = "what other programs see of it, or its resources, have changed"
    ElseIf Name = "ube.threadvars" Then
        Reason = "its PerThread variables have changed"
    ElseIf Left$(Name, 4) = "std~" Then
        Reason = "it needs " & PlainName(Mid$(Name, 5)) & " of the library, which it was not made for"
    ElseIf InStr(Name, ".@props") > 1 Then
        Reason = "the design of " & PlainName(Left$(Name, InStr(Name, ".@props") - 1)) & " has changed"
    ElseIf p > 1 Then
        Reason = "the members or variables of " & PlainName(Left$(Name, p - 1)) & " have changed"
    ElseIf Left$(Name, 4) = "udt." Or Left$(Name, 5) = "udtn." Then
        Reason = "the Type " & PlainName(Mid$(Name, InStr(Name, ".") + 1)) & " has changed"
    Else
        Reason = Written(Name, F) & " has changed"
    End If
End Function

' The name behind the last point of a symbol, as text F's module writes it (Compilation.EditSymbol has it in small letters).
Private Function Written(ByVal Name As String, ByVal F As Long) As String
    Dim at() As Long, past() As Long, key() As String, shown() As String, d As Long, k As Long, turn As Long
    Written = PlainName(Mid$(Name, InStrRev(Name, ".") + 1))
    If F < 0 Or InStr(Name, ".") < 2 Then Exit Function
    For turn = 0 To 1
        d = FindDef("dbg.m." & Left$(Name, InStr(Name, ".") - 1) & IIf(turn = 0, ".p", ".v"), F, 1)
        If d >= 0 Then
            For k = 0 To Records(d, IIf(turn = 0, PROC_ENTRY, TABLE_ENTRY), at, past, key, shown) - 1
                If LCase$(shown(k)) = Written Then Written = shown(k): Exit Function
            Next
        End If
    Next
End Function

Private Function SameTable(ByVal D As Long, ByVal Part As String) As Boolean
    SameTable = SameDef(FindDef("dbg.p." & mDefs(D).Name & Part, mDefs(D).File, 0), FindDef("dbg.p." & mDefs(D).Name & Part, mDefs(D).File, 1))
End Function

' D is the debugger's table of a module: are its declarations such that what exists can stay? The table itself is written over the old one.
Private Sub LookModule(ByVal D As Long)
    Dim f As Long, s As String, isClass As Boolean
    f = mDefs(D).File
    s = Mid$(mDefs(D).Name, 7)
    If FindDef(mDefs(D).Name, f, 0) < 0 Then mWhy = "the module " & PlainName(s) & " is new": Exit Sub
    isClass = FindDef(s & ".$ci", f, 1) >= 0
    LookList mDefs(D).Name & ".v", f, TABLE_ENTRY
    LookList mDefs(D).Name & ".p", f, PROC_ENTRY
    LookList mDefs(D).Name & ".t", f, TYPE_ENTRY
    If isClass Then LookList mDefs(D).Name & ".w", f, TABLE_ENTRY
    If mWhy = "" Then Take D
End Sub

' The records of a table: what is in both must be the same. (What is new or gone in a class is Compilation's to judge: FitFields.)
Private Sub LookList(ByVal Name As String, ByVal F As Long, ByVal Kind As String)
    Dim o As Long, d As Long, oldAt() As Long, newAt() As Long, oldEnd() As Long, newEnd() As Long, oldKey() As String, newKey() As String, shown() As String, n As Long, m As Long, j As Long, k As Long, isConst As Boolean, same As Boolean, s As String
    If mWhy <> "" Then Exit Sub
    o = FindDef(Name, F, 0): d = FindDef(Name, F, 1)
    If o < 0 Or d < 0 Then mWhy = "a table of " & PlainName(Name) & " is missing": Exit Sub
    n = Records(o, Kind, oldAt, oldEnd, oldKey, shown)
    m = Records(d, Kind, newAt, newEnd, newKey, shown)
    For k = 0 To m - 1
        isConst = HasText(2 * F + 1, newAt(k), newEnd(k), "@dbg.c.")
        For j = 0 To n - 1
            If oldKey(j) = newKey(k) Then Exit For
        Next
        If j < n Then
            If Not (isConst And HasText(2 * F, oldAt(j), oldEnd(j), "@dbg.c.")) Then
                If Kind = TYPE_ENTRY Then
                    same = SameDef(FindDef(LastName(2 * F, oldAt(j), oldEnd(j)), F, 0), FindDef(LastName(2 * F + 1, newAt(k), newEnd(k)), F, 1))
                Else
                    same = SameText(2 * F, oldAt(j), oldEnd(j), 2 * F + 1, newAt(k), newEnd(k), F, False)
                End If
                If Not same Then
                    s = shown(k)
                    If Right$(Name, 2) = ".w" Then s = Mid$(s, InStrRev(s, ".") + 1)          ' (Compilation.FieldKey)
                    mWhy = "the declaration of " & s & " has changed"
                    Exit Sub
                End If
            End If
        End If
    Next
End Sub

' Where each record of table D goes on after its name and ends, that name as it is written (Shown), and what is to be the same in both: the name in small letters,
' and of a procedure its kind.
Private Function Records(ByVal D As Long, ByVal Kind As String, ByRef At() As Long, ByRef Past() As Long, ByRef Key() As String, ByRef Shown() As String) As Long
    Dim t As Long, depth As Long, i As Long, e As Long, n As Long, p As Long, q As Boolean, s As String, k As Long
    t = 2 * mDefs(D).File + mDefs(D).Side
    e = mDefs(D).At + mDefs(D).Size
    ReDim At(0 To 15): ReDim Past(0 To 15): ReDim Key(0 To 15): ReDim Shown(0 To 15)
    i = mDefs(D).At
    Do While mTexts(t).B(i) <> 93 And i < e          ' (the type: [n x { ... }])
        i = i + 1
    Loop
    Do While i < e
        If mTexts(t).B(i) = 123 Then
            If mTexts(t).B(i - 1) = 91 Or mTexts(t).B(i - 2) = 44 Then
                If Starts(mTexts(t).B, i, Kind & "{ ") Then
                    If n > UBound(At) Then ReDim Preserve At(0 To 2 * n): ReDim Preserve Past(0 To 2 * n): ReDim Preserve Key(0 To 2 * n): ReDim Preserve Shown(0 To 2 * n)
                    p = i + Len(Kind)
                    depth = 0
                    Do
                        If mTexts(t).B(p) = 123 Then depth = depth + 1 Else If mTexts(t).B(p) = 125 Then depth = depth - 1
                        p = p + 1
                    Loop Until depth = 0
                    Past(n) = p
                    p = i
                    Do Until Starts(mTexts(t).B, p, "@str.")
                        p = p + 1
                    Loop
                    k = FindDef(NameAt(mTexts(t).B, p, p, q), mDefs(D).File, mDefs(D).Side)
                    s = Piece(mTexts(t).B, mDefs(k).At, mDefs(k).Size)
                    At(n) = p
                    Shown(n) = KeyName(s)
                    Key(n) = LCase$(Shown(n))
                    If Kind = PROC_ENTRY Then
                        Do Until Starts(mTexts(t).B, p, "), i64 ")
                            p = p + 1
                        Loop
                        Key(n) = Key(n) & Piece(mTexts(t).B, p + 7, 1)
                    End If
                    n = n + 1
                End If
            End If
        End If
        i = i + 1
    Loop
    Records = n
End Function

Private Function HasText(ByVal T As Long, ByVal At As Long, ByVal Past As Long, ByVal What As String) As Boolean
    Do While At < Past
        If mTexts(T).B(At) = AscW(What) Then If Starts(mTexts(T).B, At, What) Then HasText = True: Exit Function
        At = At + 1
    Loop
End Function

' The last name in quotation marks between two places.
Private Function LastName(ByVal T As Long, ByVal At As Long, ByVal Past As Long) As String
    Dim q As Boolean, s As String
    Do While At < Past
        If mTexts(T).B(At) = 64 Then
            s = NameAt(mTexts(T).B, At, At, q)
            If q Then LastName = s
        Else
            At = At + 1
        End If
    Loop
End Function

' The letters of a constant, "... [i16 65, i16 66] ...".
Private Function KeyName(ByVal Key As String) As String
    Dim w() As String, k As Long, p As Long
    p = InStr(Key, "[i16 ")
    If p = 0 Then KeyName = "?": Exit Function
    w = Split(Mid$(Key, p + 1, InStr(p, Key, "]") - p - 1), ", ")
    For k = 0 To UBound(w)
        KeyName = KeyName & ChrW$(CLng(Mid$(w(k), 5)))
    Next
End Function

' A name of the text for a message: its bytes are UTF-8, and what is not the user's is said so.
Private Function PlainName(ByVal Name As String) As String
    Dim k As Long, c As Long, n As Long, v As Long
    k = 1
    Do While k <= Len(Name)
        c = AscW(Mid$(Name, k, 1))
        If c < &HC0 Then
            v = c: n = 0
        ElseIf c < &HE0 Then
            v = c And 31: n = 1
        ElseIf c < &HF0 Then
            v = c And 15: n = 2
        Else
            v = c And 7: n = 3
        End If
        For n = n To 1 Step -1
            k = k + 1
            If k <= Len(Name) Then v = v * 64 + (AscW(Mid$(Name, k, 1)) And 63)
        Next
        If v > &HFFFF& Then PlainName = PlainName & "?" Else PlainName = PlainName & ChrW$(v)
        k = k + 1
    Loop
End Function

' Two definitions are the same when only running numbers in them differ, and the place of a line in the map. What a number stands for must be the same.
Private Function SameDef(ByVal O As Long, ByVal D As Long) As Boolean
    If O < 0 Or D < 0 Then Exit Function
    If mDefs(D).Mate = O + 1 Then SameDef = mDefs(D).IsSame: Exit Function
    ' (which members a component calls by name: only the compiler reads it, for programs that are made with the component)
    If mDefs(D).Name = "ube.asks" Then SameDef = True: Exit Function
    mDefs(D).Mate = O + 1
    mDefs(D).IsSame = True                      ' (while it is looked at: it may name itself)
    SameDef = SameText(2 * mDefs(O).File, mDefs(O).At, mDefs(O).At + mDefs(O).Size, 2 * mDefs(D).File + 1, mDefs(D).At, mDefs(D).At + mDefs(D).Size, mDefs(D).File, True)
    mDefs(D).IsSame = SameDef
End Function

Private Function SameText(ByVal T As Long, ByVal I As Long, ByVal IEnd As Long, ByVal U As Long, ByVal J As Long, ByVal JEnd As Long, ByVal F As Long, ByVal IsWhole As Boolean) As Boolean
    Dim c As Byte, a As String, b As String, q1 As Boolean, q2 As Boolean, p1 As Long, p2 As Long, isStart As Boolean, first As Boolean
    mShifts = 0
    isStart = IsWhole: first = IsWhole         ' (the first name of a definition is its own)
    Do While I < IEnd And J < JEnd
        c = mTexts(T).B(I)
        If c <> mTexts(U).B(J) Then
            ' (the place of the line in the map: CodeGen.DebugLook marks it)
            Do While mTexts(T).B(I) <> 10: I = I + 1: Loop
            Do While mTexts(U).B(J) <> 10: J = J + 1: Loop
            If mTexts(T).B(I - 1) <> 64 Or mTexts(T).B(I - 2) <> 59 Or mTexts(U).B(J - 1) <> 64 Or mTexts(U).B(J - 2) <> 59 Then Exit Function
        ElseIf c = 37 Or c = 64 Or (isStart And IsWord(c)) Then
            If c = 37 Or c = 64 Then
                a = NameAt(mTexts(T).B, I, p1, q1): b = NameAt(mTexts(U).B, J, p2, q2)
            Else
                a = NameAt(mTexts(T).B, I - 1, p1, q1): b = NameAt(mTexts(U).B, J - 1, p2, q2)
            End If
            If a <> b Or (c = 64 And Not first) Then
                If c = 64 Then
                    If q1 Or q2 Then
                        If a <> b Then Exit Function
                    ElseIf IsNumbered(a) And IsNumbered(b) Then
                        If Not SameConst(a, b, T \ 2, F) Then Exit Function
                    ElseIf a <> b Then
                        Exit Function
                    End If
                ElseIf q1 Or q2 Then
                    Exit Function
                ElseIf Not SameNumber(a, b) Then
                    Exit Function
                End If
            End If
            If c = 64 Then first = False
            I = p1: J = p2
            isStart = False
        Else
            isStart = (c = 10)
            I = I + 1: J = J + 1
        End If
    Loop
    SameText = (I = IEnd And J = JEnd)
End Function

Private Function SameConst(ByVal A As String, ByVal B As String, ByVal Was As Long, ByVal F As Long) As Boolean
    Dim names() As String, shifts() As Long, n As Long, k As Long
    ' (what SameText knows of the procedure around it is kept)
    n = mShifts
    ReDim names(0 To n): ReDim shifts(0 To n)
    For k = 0 To n - 1
        names(k) = mPrefix(k): shifts(k) = mShift(k)
    Next
    SameConst = SameDef(FindDef(A, Was, 0), FindDef(B, F, 1))
    For k = 0 To n - 1
        mPrefix(k) = names(k): mShift(k) = shifts(k)
    Next
    mShifts = n
End Function

' Running numbers: the same letters, and the number moved as far as the others with these letters.
Private Function SameNumber(ByVal A As String, ByVal B As String) As Boolean
    Dim p As Long, q As Long, k As Long, d As Long
    p = Len(A)
    Do While p > 0
        If Not Mid$(A, p, 1) Like "[0-9]" Then Exit Do
        p = p - 1
    Loop
    q = Len(B)
    Do While q > 0
        If Not Mid$(B, q, 1) Like "[0-9]" Then Exit Do
        q = q - 1
    Loop
    If p <> q Or p = Len(A) Or q = Len(B) Or Len(A) - p > 9 Or Len(B) - q > 9 Then Exit Function
    If Left$(A, p) <> Left$(B, q) Then Exit Function
    d = CLng(Mid$(B, q + 1)) - CLng(Mid$(A, p + 1))
    For k = 0 To mShifts - 1
        If mPrefix(k) = Left$(A, p) Then SameNumber = (mShift(k) = d): Exit Function
    Next
    If mShifts > UBound(mPrefix) Then Exit Function
    mPrefix(mShifts) = Left$(A, p): mShift(mShifts) = d
    mShifts = mShifts + 1
    SameNumber = True
End Function

' ---------------------------------------------------------------- where things are

' The linker's list File of a program or patch, in which Anchor lies at Address.
Private Sub ReadMap(ByVal File As String, ByVal Anchor As String, ByVal Address As LongLong, ByVal Linux As Boolean)
    Dim b() As Byte, n As Long, i As Long, e As Long, k As Long, s As String, v As LongLong, first As Long, base As LongLong, words As Long, isFound As Boolean
    n = ReadBytesFile(File, b)
    first = mBookCount
    Do While i < n
        e = i
        Do While e < n
            If b(e) = 10 Or b(e) = 13 Then Exit Do
            e = e + 1
        Loop
        ' Linux: address, address, size, alignment, then at least nine blanks and the name. Windows: section:place, name, address
        k = i: words = 0: s = "": v = -1
        Do While k < e
            Do While k < e
                If b(k) <> 32 Then Exit Do
                k = k + 1
            Loop
            If k >= e Then Exit Do
            words = words + 1
            If Linux Then
                If words = 1 Then
                    v = HexAt(b, k, e)
                ElseIf words = 5 Then
                    If k - i > 40 Then If b(k - 9) = 32 Then s = Piece(b, k, e - k)
                    Exit Do
                End If
            Else
                If words = 1 Then
                    If k + 13 >= e Then Exit Do
                    If b(k + 4) <> 58 Then Exit Do
                ElseIf words = 2 Then
                    s = Piece(b, k, WordEnd(b, k, e) - k)
                ElseIf words = 3 Then
                    v = HexAt(b, k, e)
                    Exit Do
                End If
            End If
            k = WordEnd(b, k, e)
        Loop
        If s <> "" And v >= 0 Then
            If mBookCount > UBound(mBook) Then
                ReDim Preserve mBook(0 To 2 * mBookCount): ReDim Preserve mBookName(0 To 2 * mBookCount): ReDim Preserve mBookNext(0 To 2 * mBookCount)
            End If
            mBook(mBookCount) = v
            mBookName(mBookCount) = s
            If s = Anchor Then base = Address - v: isFound = True
            mBookCount = mBookCount + 1
        End If
        i = e + 1
    Loop
    If Not isFound Then mWhy = "the linker's list has no " & Anchor
    For i = first To mBookCount - 1
        mBook(i) = mBook(i) + base
        k = HashOf(mBookName(i))
        mBookNext(i) = mBookFirst(k)
        mBookFirst(k) = i + 1
    Next
End Sub

Private Function WordEnd(ByRef B() As Byte, ByVal At As Long, ByVal Past As Long) As Long
    Do While At < Past
        If B(At) = 32 Then Exit Do
        At = At + 1
    Loop
    WordEnd = At
End Function

Private Function HexAt(ByRef B() As Byte, ByVal At As Long, ByVal Past As Long) As LongLong
    Dim d As Long
    HexAt = -1
    Do While At < Past
        Select Case B(At)
        Case 48 To 57: d = B(At) - 48
        Case 97 To 102: d = B(At) - 87
        Case 65 To 70: d = B(At) - 55
        Case 32: Exit Function
        Case Else: HexAt = -1: Exit Function
        End Select
        If HexAt < 0 Then HexAt = d Else HexAt = HexAt * 16 + d
        At = At + 1
    Loop
End Function

' The address of Name; 0: it is not in the program. What a patch brought again keeps its first address, from which a jump leads on; Newest: the last one.
Private Function AddressOfName(ByVal Name As String, ByVal Newest As Boolean) As LongLong
    Dim k As Long
    k = mBookFirst(HashOf(Name))
    Do While k > 0
        If mBookName(k - 1) = Name Then
            AddressOfName = mBook(k - 1)
            If Newest Then Exit Function
        End If
        k = mBookNext(k - 1)
    Loop
End Function

' ---------------------------------------------------------------- the patch

Private Sub Take(ByVal D As Long)
    Dim f As Long
    If D < 0 Then mWhy = "a table is missing": Exit Sub
    If mDefs(D).Taken Then Exit Sub
    mDefs(D).Taken = True
    f = mDefs(D).File
    If mFiles(f).Queued = 0 Then
        ReDim mFiles(f).Queue(0 To 63)
        Set mFiles(f).Out = New TextBuilder
        mFiles(f).Declared = "|": mFiles(f).Outside = "|"
    ElseIf mFiles(f).Queued > UBound(mFiles(f).Queue) Then
        ReDim Preserve mFiles(f).Queue(0 To 2 * mFiles(f).Queued)
    End If
    mFiles(f).Queue(mFiles(f).Queued) = D
    mFiles(f).Queued = mFiles(f).Queued + 1
End Sub

' Writes definition D, with what it refers to by address or taken along.
Private Sub WriteDef(ByVal D As Long)
    Dim t As Long, i As Long, k As Long, e As Long, f As Long, head As String, isSelf As Boolean
    f = mDefs(D).File
    mIsData = Not mDefs(D).IsFunc
    t = 2 * f + 1
    i = mDefs(D).At
    e = i + mDefs(D).Size
    ' the first line without what only one of several copies needs
    k = i
    Do While mTexts(t).B(k) <> 10
        k = k + 1
    Loop
    head = Piece(mTexts(t).B, i, k - i)
    isSelf = True
    If mDefs(D).IsFunc Then
        If mDefs(D).IsHere Then head = Replace(Replace(head, "define linkonce_odr hidden ", "define internal ", , 1), " comdat {", " {")
    ElseIf IsTable(D) Then
        head = Replace(head, " = internal constant ", " = constant ", , 1)
        ' (its place is written over: it must not be found as the newest one)
        If mDefs(D).Moved Then head = Replace(head, "@""dbg.p.", "@""dbg.o.", , 1)
    Else
        head = Replace(Replace(Replace(head, " = linkonce_odr hidden ", " = internal ", , 1), " = linkonce_odr ", " = internal ", , 1), ", comdat, align ", ", align ")
    End If
    WritePiece f, ToBytes(head), 0, Len(head), isSelf
    WritePiece f, mTexts(t).B, k, e, isSelf
End Sub

' A String as CodeGen writes one.
Private Function TextConst(ByVal Name As String, ByVal Text As String) As String
    Dim k As Long, w As String
    For k = 1 To Len(Text)
        If k > 1 Then w = w & ", "
        w = w & "i16 " & AscW(Mid$(Text, k, 1))
    Next
    TextConst = Name & " = private constant <{ i64, [" & Len(Text) & " x i16], i16 }> <{ i64 " & 2 * Len(Text) & ", [" & Len(Text) & " x i16] " & IIf(Text = "", "zeroinitializer", "[" & w & "]") & ", i16 0 }>, align 8" & vbLf
End Function

' ---------------------------------------------------------------- a procedure that is running

' The changed procedure D once more, in a form that goes on in the frame of its old version O (compiler/DESIGN.md "Changing code in break mode"): it
' takes the old one's variables, begins at the statement that is in the frame, and is called by the old one, which lets go what this one does not know.
' With it a record for std-lib's DebugTalk: which statement, variable, handler and GoSub of the old one is which of the new one.
Private Sub WriteOver(ByVal O As Long, ByVal D As Long)
    Dim p(0 To 1) As LlProc, moves As MovedLines, f As Long, s As String, k As Long, j As Long, mate() As Long, from() As Long, holds() As String, size() As String, goes() As Long
    Dim n As Long, w As String, hands As String, sites As String, names As Variant, cells(0 To 1) As String, side As Long, rec As String, blocks() As Long, why As String, plain As String
    f = mDefs(D).File
    s = mDefs(D).Name
    plain = Written(s, f)
    If mFiles(f).Moves = "" Then mDefs(D).WhyNot = plain & " is running": Exit Sub
    ReadMoves mFiles(f).Moves, moves
    If ParamsOf(O) <> ParamsOf(D) Then mDefs(D).WhyNot = "the parameters of " & plain & " have changed, and it is running": Exit Sub
    ReadProc O, p(0)
    ReadProc D, p(1)
    ' which statement that begins a loop or a block is which
    ReDim mate(0 To p(1).Count)
    For k = 1 To p(1).Count
        mate(k) = MateOf(p(0), p(1), moves, k)
    Next
    BlockMates p(0), p(1), mate, blocks
    ReDim from(0 To p(1).Slots): ReDim holds(0 To p(1).Slots): ReDim size(0 To p(1).Slots)
    why = VariableMates(p(0), p(1), mate, from, holds, size)
    If why <> "" Then mDefs(D).WhyNot = why & ", and " & plain & " is running": Exit Sub
    StatementMap p(0), p(1), moves, blocks, goes
    ' ---- the record
    For k = 0 To p(0).Count
        If k > 0 Then w = w & ", "
        j = Follow(p(0), k)
        w = w & "{ i32, i32, i32, i32 } { i32 " & goes(k) & ", i32 " & j & ", i32 "
        n = 0
        If k > 0 And j > 0 And goes(k) > 0 Then n = Follow(p(1), goes(k) And Not IS_HEADER): If Not FitsBlock(p(0), p(1), blocks, j, n) Then n = 0
        w = w & n & ", i32 " & Arrival(p(0), p(1), moves, blocks, goes, k) & " }"
    Next
    rec = "@""dbg.v." & s & ".m"" = internal constant [" & p(0).Count + 1 & " x { i32, i32, i32, i32 }] [" & w & "], align 8" & vbLf
    w = ""
    For k = 0 To p(1).Slots - 1
        If k > 0 Then w = w & ", "
        w = w & "{ i64, ptr, i64 } { i64 " & from(k) & ", ptr " & IIf(holds(k) = "", "null", holds(k)) & ", i64 " & IIf(size(k) = "", "0", size(k)) & " }"
    Next
    rec = rec & "@""dbg.v." & s & ".v"" = internal constant [" & p(1).Slots & " x { i64, ptr, i64 }] " & IIf(p(1).Slots = 0, "zeroinitializer", "[" & w & "]") & ", align 8" & vbLf
    hands = "i32 0"
    For k = 1 To p(0).Hands
        For j = p(1).Hands To 1 Step -1
            If p(0).Hand(k) = p(1).Hand(j) Then Exit For
        Next
        hands = hands & ", i32 " & j
    Next
    rec = rec & "@""dbg.v." & s & ".h"" = internal constant [" & p(0).Hands + 1 & " x i32] [" & hands & "], align 8" & vbLf
    sites = "i32 0"
    For k = 1 To p(0).Sites
        n = 0
        ' (the place after the GoSub: it must be the same one)
        For j = 1 To p(1).Sites
            If goes(p(0).Site(k)) = p(1).Site(j) Then n = j
        Next
        sites = sites & ", i32 " & n
    Next
    rec = rec & "@""dbg.v." & s & ".g"" = internal constant [" & p(0).Sites + 1 & " x i32] [" & sites & "], align 8" & vbLf
    names = Array("errmode", "handler", "inhandler", "errstmt", "gosub")
    For side = 0 To 1
        For k = 0 To 4
            n = -1
            For j = 0 To p(side).Kept - 1
                If p(side).KeptStmt(j) = 0 And p(side).KeptKind(j) = names(k) Then n = p(side).KeptAt(j)
            Next
            cells(side) = cells(side) & ", i64 " & n
        Next
    Next
    rec = rec & "@""dbg.v." & s & """ = constant { ptr, ptr, ptr, ptr, ptr, i64, i64, i64, i64, i64, i64, i64, i64, i64, i64, i64, i64, i64, i64 } { ptr @""dbg.w." & s & """, ptr @""dbg.v." & s & ".m"", ptr @""dbg.v." & s & _
        ".v"", ptr @""dbg.v." & s & ".h"", ptr @""dbg.v." & s & ".g"", i64 " & p(0).Count + 1 & ", i64 " & p(1).Slots & ", i64 " & p(0).Hands + 1 & ", i64 " & p(0).Sites + 1 & cells(1) & cells(0) & " }, align 8" & vbLf
    mFiles(f).Out.Append rec
    WriteForm D, p(1)
    mDefs(D).HasOver = True
End Sub

' "(ptr %tb, i32 %p1, ptr %result)" of a procedure.
Private Function ParamsOf(ByVal D As Long) As String
    Dim t As Long, i As Long, k As Long
    t = 2 * mDefs(D).File + mDefs(D).Side
    i = mDefs(D).At
    Do Until Starts(mTexts(t).B, i, """(ptr %tb")
        i = i + 1
    Loop
    k = i
    Do While mTexts(t).B(k) <> 41
        k = k + 1
    Loop
    ParamsOf = Piece(mTexts(t).B, i + 1, k - i)
End Function

Private Sub ReadMoves(ByVal Text As String, ByRef M As MovedLines)
    Dim w() As String, k As Long, p As Long, q As Long
    w = Split(Text, " ")
    ReDim M.First(0 To UBound(w) + 1): ReDim M.Last(0 To UBound(w) + 1): ReDim M.Now(0 To UBound(w) + 1)
    For k = 0 To UBound(w)
        p = InStr(w(k), "-"): q = InStr(w(k), ">")
        If p > 0 And q > p Then
            M.First(M.Count) = CLng(Left$(w(k), p - 1))
            M.Last(M.Count) = CLng(Mid$(w(k), p + 1, q - p - 1))
            If M.Last(M.Count) = 0 Then M.Last(M.Count) = &H7FFFFFFF
            M.Now(M.Count) = CLng(Mid$(w(k), q + 1))
            M.Count = M.Count + 1
        End If
    Next
End Sub

' Where line Line of the old text is now; Gone: it is no more, and this is the next one that is. 0: there is none.
Private Function LineNow(ByRef M As MovedLines, ByVal Line As Long, ByRef Gone As Boolean) As Long
    Dim k As Long
    Gone = False
    For k = 0 To M.Count - 1
        If Line <= M.Last(k) Then
            If Line >= M.First(k) Then LineNow = M.Now(k) + Line - M.First(k) Else LineNow = M.Now(k): Gone = True
            Exit Function
        End If
    Next
    Gone = True
End Function

' The text between the first [ of the list and its end, of the debugger's table Name in file F.
Private Function ListOf(ByVal Name As String, ByVal F As Long, ByVal Side As Long, ByVal Between As String) As String()
    Dim d As Long, s As String, k As Long
    d = FindDef(Name, F, Side)
    If d < 0 Then ListOf = Split("", "|"): Exit Function
    s = Piece(mTexts(2 * F + Side).B, mDefs(d).At, mDefs(d).Size)
    k = InStr(s, "] [")
    ListOf = Split(Mid$(s, k + 3), Between)
End Function

Private Function NumberIn(ByVal Text As String, ByVal N As Long) As Long
    Dim w() As String
    w = Split(Text, "i32 ")
    If N <= UBound(w) Then NumberIn = Val(w(N))
End Function

Private Sub ReadProc(ByVal D As Long, ByRef P As LlProc)
    Dim f As Long, side As Long, t As Long, w() As String, k As Long, i As Long, e As Long, s As String, a As Long, x() As String
    f = mDefs(D).File: side = mDefs(D).Side: t = 2 * f + side
    P.Def = D
    w = ListOf("dbg.p." & mDefs(D).Name & ".s", f, side, "{ i32, i32, i32 } ")
    P.Count = UBound(w) - 1                 ' (before the first one there is nothing, and that is no statement)
    ReDim P.Line(0 To P.Count): ReDim P.Info(0 To P.Count): ReDim P.Block(0 To P.Count): ReDim P.EndLine(0 To P.Count)
    For k = 1 To P.Count
        P.Line(k) = NumberIn(w(k + 1), 1)
        P.Info(k) = NumberIn(w(k + 1), 2) And 255
        P.Block(k) = NumberIn(w(k + 1), 2) \ 256
        If (P.Info(k) And 4) <> 0 Then P.EndLine(k) = NumberIn(w(k + 1), 3)
    Next
    w = ListOf("dbg.p." & mDefs(D).Name & ".b", f, side, "{ i32, i32 } ")
    P.Blocks = UBound(w) - 1
    ReDim P.Up(0 To P.Blocks): ReDim P.Kind(0 To P.Blocks): ReDim P.Header(0 To P.Blocks)
    For k = 1 To P.Blocks
        P.Up(k) = NumberIn(w(k + 1), 1): P.Kind(k) = NumberIn(w(k + 1), 2)
    Next
    For k = P.Count To 1 Step -1
        P.Header(P.Block(k)) = k - 1
    Next
    ReDim P.Slot(0 To 31): ReDim P.KeptAt(0 To 15): ReDim P.KeptStmt(0 To 15): ReDim P.KeptKind(0 To 15): ReDim P.Hand(0 To 7): ReDim P.Site(0 To 7): ReDim P.Label(0 To 7)
    i = mDefs(D).At
    Do
        e = i
        Do While mTexts(t).B(e) <> 10
            e = e + 1
        Loop
        If Starts(mTexts(t).B, i, "body:") Then Exit Do
        If Starts(mTexts(t).B, i, "  store ptr ") Then
            s = Piece(mTexts(t).B, i, e - i)
            a = InStrRev(s, ", ptr %dbg.a")
            If a > 0 Then
                k = Val(Mid$(s, a + 12))
                If k > UBound(P.Slot) Then ReDim Preserve P.Slot(0 To 2 * k)
                P.Slot(k) = Mid$(s, 13, a - 13)
                If k >= P.Slots Then P.Slots = k + 1
            End If
        ElseIf Starts(mTexts(t).B, i, "  ;") Then
            s = Piece(mTexts(t).B, i + 3, e - i - 3)
            x = Split(Mid$(s, InStr(s, " ") + 1), "|")
            If Left$(s, 5) = "keep " Then
                If P.Kept > UBound(P.KeptAt) Then ReDim Preserve P.KeptAt(0 To 2 * P.Kept): ReDim Preserve P.KeptStmt(0 To 2 * P.Kept): ReDim Preserve P.KeptKind(0 To 2 * P.Kept)
                P.KeptAt(P.Kept) = CLng(x(0)): P.KeptStmt(P.Kept) = CLng(x(1)): P.KeptKind(P.Kept) = x(2)
                P.Kept = P.Kept + 1
            ElseIf Left$(s, 8) = "handler " Then
                P.Hands = CLng(x(0))
                If P.Hands > UBound(P.Hand) Then ReDim Preserve P.Hand(0 To 2 * P.Hands)
                P.Hand(P.Hands) = x(1)
            ElseIf Left$(s, 5) = "site " Then
                P.Sites = CLng(x(0))
                If P.Sites > UBound(P.Site) Then ReDim Preserve P.Site(0 To 2 * P.Sites)
                P.Site(P.Sites) = CLng(x(1))
            ElseIf Left$(s, 6) = "label " Then
                If P.Labels > UBound(P.Label) Then ReDim Preserve P.Label(0 To 2 * P.Labels)
                P.Label(P.Labels) = CLng(x(0))
                P.Labels = P.Labels + 1
            End If
        End If
        i = e + 1
    Loop
End Sub

' The kinds of what statement S keeps, in their order.
Private Function KeptBy(ByRef P As LlProc, ByVal S As Long) As String
    Dim k As Long
    For k = 0 To P.Kept - 1
        If P.KeptStmt(k) = S Then KeptBy = KeptBy & P.KeptKind(k) & "|"
    Next
End Function

' The statement of the old procedure that began the loop or block that statement S of the new one begins: it was on the same line, and keeps the same.
Private Function MateOf(ByRef O As LlProc, ByRef N As LlProc, ByRef Moves As MovedLines, ByVal S As Long) As Long
    Dim kinds As String, k As Long, nth As Long, isGone As Boolean
    kinds = KeptBy(N, S)
    If kinds = "" Then Exit Function
    For k = 1 To S - 1
        If N.Line(k) = N.Line(S) Then If KeptBy(N, k) <> "" Then nth = nth + 1
    Next
    For k = 1 To O.Count
        If KeptBy(O, k) <> "" Then
            If LineNow(Moves, O.Line(k), isGone) = N.Line(S) And Not isGone Then
                If nth = 0 Then
                    If KeptBy(O, k) = kinds Then MateOf = k
                    Exit Function
                End If
                nth = nth - 1
            End If
        End If
    Next
End Function

' For each With and SyncLock block of the old procedure the one that it is now, -1: it is another. Its first line must be as it was.
Private Sub BlockMates(ByRef O As LlProc, ByRef N As LlProc, ByRef Mate() As Long, ByRef Blocks() As Long)
    Dim k As Long, j As Long
    ReDim Blocks(0 To O.Blocks)
    For k = 1 To O.Blocks
        Blocks(k) = -1
        For j = 1 To N.Blocks
            ' (a block has a higher number than the one around it)
            If Mate(N.Header(j)) = O.Header(k) And O.Kind(k) = N.Kind(j) And Blocks(O.Up(k)) = N.Up(j) Then If SameStatement(O, O.Header(k), N, N.Header(j)) Then Blocks(k) = j
        Next
    Next
End Sub

' Two statements do the same: what comes after the debugger's look is the same text.
Private Function SameStatement(ByRef O As LlProc, ByVal A As Long, ByRef N As LlProc, ByVal B As Long) As Boolean
    Dim i As Long, iEnd As Long, j As Long, jEnd As Long
    StatementText O.Def, A, i, iEnd
    StatementText N.Def, B, j, jEnd
    If i = 0 Or j = 0 Then Exit Function
    SameStatement = SameText(2 * mDefs(O.Def).File, i, iEnd, 2 * mDefs(N.Def).File + 1, j, jEnd, mDefs(N.Def).File, True)
End Function

Private Sub StatementText(ByVal D As Long, ByVal S As Long, ByRef At As Long, ByRef Past As Long)
    Dim t As Long, k As Long
    t = 2 * mDefs(D).File + mDefs(D).Side
    At = 0
    k = LineStart(t, mDefs(D).At, mDefs(D).At + mDefs(D).Size, "s." & S & ":")
    Past = LineStart(t, k, mDefs(D).At + mDefs(D).Size, "s." & S + 1 & ":")
    If k = 0 Or Past = 0 Then Exit Sub
    Do While k < Past
        If mTexts(t).B(k) = 37 Then If Starts(mTexts(t).B, k, "%dbg.jump") Then Exit Do
        k = k + 1
    Loop
    If k < Past Then At = k
End Sub

Private Function LineStart(ByVal T As Long, ByVal From As Long, ByVal Past As Long, ByVal What As String) As Long
    Dim k As Long
    If From = 0 Then Exit Function
    For k = From To Past - 1
        If mTexts(T).B(k) = 10 Then If Starts(mTexts(T).B, k + 1, What) Then LineStart = k + 1: Exit Function
    Next
End Function

' For each variable in the new frame where it is: From, the number in the old one; else a new one: Holds, a variable outside the frame, or Size, how
' large it is. From below -1: the same as number -2 - From of the new one. Gives why it cannot be: one that was there is declared in another way.
Private Function VariableMates(ByRef O As LlProc, ByRef N As LlProc, ByRef Mate() As Long, ByRef From() As Long, ByRef Holds() As String, ByRef Size() As String) As String
    Dim f As Long, oldAt() As Long, newAt() As Long, oldEnd() As Long, newEnd() As Long, oldKey() As String, newKey() As String, shown() As String, a As Long, b As Long, k As Long, j As Long, r As Long, q As Long, same As Boolean, s As String
    f = mDefs(N.Def).File
    a = Records(FindDef("dbg.p." & mDefs(O.Def).Name & ".l", f, 0), TABLE_ENTRY, oldAt, oldEnd, oldKey, shown)
    b = Records(FindDef("dbg.p." & mDefs(N.Def).Name & ".l", f, 1), TABLE_ENTRY, newAt, newEnd, newKey, shown)
    For k = 0 To N.Slots - 1
        From(k) = -1
    Next
    For k = 0 To N.Kept - 1
        For j = 0 To O.Kept - 1
            If N.KeptStmt(k) = 0 Then
                same = O.KeptStmt(j) = 0 And O.KeptKind(j) = N.KeptKind(k)
            Else
                same = False
                If Mate(N.KeptStmt(k)) > 0 And O.KeptStmt(j) = Mate(N.KeptStmt(k)) Then
                    ' (the one with the same place in the list of the statement)
                    r = 0: q = 0
                    Do While N.KeptStmt(k - r) = N.KeptStmt(k)
                        r = r + 1
                        If r > k Then Exit Do
                    Loop
                    Do While O.KeptStmt(j - q) = O.KeptStmt(j)
                        q = q + 1
                        If q > j Then Exit Do
                    Loop
                    same = (r = q)
                End If
            End If
            If same Then From(N.KeptAt(k)) = O.KeptAt(j)
        Next
    Next
    For k = 0 To N.Slots - 1
        s = N.Slot(k)
        If k < b And s <> "" Then
            If Left$(newKey(k), 1) = "." Then
                ' a With block: its hidden variable is in the frame twice
                For j = b To N.Slots - 1
                    If N.Slot(j) = s Then From(k) = -2 - j
                Next
            Else
                For j = 0 To a - 1
                    If oldKey(j) = newKey(k) And O.Slot(j) <> "" Then Exit For
                Next
                If j < a Then
                    If Not SameText(2 * f, oldAt(j), oldEnd(j), 2 * f + 1, newAt(k), newEnd(k), f, False) Or (Left$(s, 1) = "@") <> (Left$(O.Slot(j), 1) = "@") Then
                        VariableMates = "the declaration of " & shown(k) & " has changed": Exit Function
                    End If
                    From(k) = j
                ElseIf Left$(s, 2) = "%p" Or Left$(s, 5) = "%""st." Then
                    VariableMates = "the declaration of " & shown(k) & " has changed": Exit Function
                End If
            End If
        End If
        If From(k) = -1 And s <> "" Then
            If Left$(s, 1) = "@" Then Holds(k) = RefText(f, Mid$(s, 3, Len(s) - 3), True) Else Size(k) = SizeOf(N.Def, s)
            If Size(k) = "" And Holds(k) = "" Then VariableMates = "the variable " & PlainName(Mid$(s, 2)) & " has no size": Exit Function
        End If
    Next
End Function

' How many bytes the variable Slot of procedure D has, as LLVM's constant.
Private Function SizeOf(ByVal D As Long, ByVal Slot As String) As String
    Dim t As Long, k As Long, e As Long, s As String, p As Long, h As String
    t = 2 * mDefs(D).File + mDefs(D).Side
    k = LineStart(t, mDefs(D).At, mDefs(D).At + mDefs(D).Size, "  " & Slot & " = ")
    If k = 0 Then Exit Function
    e = k
    Do While mTexts(t).B(e) <> 10
        e = e + 1
    Loop
    s = Mid$(Piece(mTexts(t).B, k, e - k), Len(Slot) + 6)
    If Left$(s, 7) = "alloca " Then
        SizeOf = "ptrtoint (ptr getelementptr (" & Mid$(s, 8, InStrRev(s, ", align ") - 8) & ", ptr null, i32 1) to i64)"
    ElseIf Left$(s, 20) = "inttoptr i64 %heapi." Then
        ' (a large one, which the procedure made at its start: "call i32 MemAlloc(ptr %tb, i64 size, ptr %heap.n)")
        h = CStr(Val(Mid$(s, 21)))
        k = LineStart(t, mDefs(D).At, k, "  %heaps." & h & " = ")
        If k = 0 Then Exit Function
        e = k
        Do While mTexts(t).B(e) <> 10
            e = e + 1
        Loop
        s = Piece(mTexts(t).B, k, e - k)
        p = InStr(s, "(ptr %tb, i64 ")
        SizeOf = CStr(Val(Mid$(s, p + 14)))
    End If
End Function

' For each statement of the old procedure the one of the new one that takes its place: 0 it has none (the With or SyncLock block around it is another);
' negative: it is not the same one, but what comes after the old one's place. With IS_HEADER it begins a block that is another.
Private Sub StatementMap(ByRef O As LlProc, ByRef N As LlProc, ByRef Moves As MovedLines, ByRef Blocks() As Long, ByRef Goes() As Long)
    Dim s As Long, k As Long, line As Long, isGone As Boolean, nth As Long, last As Long, before As Long, after As Long, t As Long, b As Long
    ReDim Goes(0 To O.Count)
    For s = 1 To O.Count
        If (O.Info(s) And 1) <> 0 Then
            line = LineNow(Moves, O.Line(s), isGone)
            before = 0: after = 0: t = 0: last = 0
            If Not isGone Then
                For k = 1 To O.Count
                    If (O.Info(k) And 1) <> 0 And O.Line(k) = O.Line(s) Then before = before + 1: If k = s Then nth = before
                Next
                For k = 1 To N.Count
                    If (N.Info(k) And 1) <> 0 And N.Line(k) = line Then
                        after = after + 1
                        last = k
                        If after = nth Then t = k
                    End If
                Next
            End If
            If after = 0 Then
                t = -NextFrom(N, line)
            ElseIf before <> after Then
                If t = 0 Then t = -last Else t = -t
            End If
            Goes(s) = t
        End If
    Next
    ' one that the debugger does not stop at goes with the one before it, else to where the next one goes
    For s = O.Count To 1 Step -1
        If (O.Info(s) And 1) = 0 Then
            k = s
            Do While k > 0
                If (O.Info(k) And 1) <> 0 Then Exit Do
                k = k - 1
            Loop
            t = 0
            If k > 0 Then If Goes(k) > 0 Then t = Goes(k) + s - k
            If t > N.Count Then t = 0
            If t > 0 Then
                For last = Goes(k) + 1 To t
                    If (N.Info(last) And 1) <> 0 Then t = 0: Exit For
                Next
            End If
            If t = 0 And s < O.Count Then t = -Abs(Goes(s + 1))
            Goes(s) = t
        End If
    Next
    For s = 1 To O.Count
        If Not FitsBlock(O, N, Blocks, s, Abs(Goes(s))) Then Goes(s) = 0
        For b = 1 To O.Blocks
            If O.Header(b) = s And Blocks(b) < 0 And Goes(s) <> 0 Then
                If Goes(s) > 0 Then Goes(s) = Goes(s) + IS_HEADER Else Goes(s) = Goes(s) - IS_HEADER
            End If
        Next
    Next
End Sub

' From statement A of the old procedure to statement B of the new one: into the same block, or out of a With.
Private Function FitsBlock(ByRef O As LlProc, ByRef N As LlProc, ByRef Blocks() As Long, ByVal A As Long, ByVal B As Long) As Boolean
    Dim k As Long
    If B = 0 Then Exit Function
    k = O.Block(A)
    Do Until Blocks(k) = N.Block(B)
        If k = 0 Or O.Kind(k) = 2 Then Exit Function
        k = O.Up(k)
    Loop
    FitsBlock = True
End Function

' The statement that comes after statement S when it does not lead elsewhere; 0: none.
Private Function Follow(ByRef P As LlProc, ByVal S As Long) As Long
    Dim k As Long
    For k = S + 1 To P.Count
        If (P.Info(k) And 4) <> 0 Then Follow = NextFrom(P, P.EndLine(k)): Exit Function
        If (P.Info(k) And 1) <> 0 Then Follow = k: Exit Function
    Next
End Function

' Where the new procedure goes on when the old one, having ended another statement elsewhere, comes to statement S. New lines between S and what stands before it
' (a label, the first line of a block, the Next of a loop) are to run too. Not at an ElseIf, Case, End If or End Select: before these is
' the end of another part.
Private Function Arrival(ByRef O As LlProc, ByRef N As LlProc, ByRef Moves As MovedLines, ByRef Blocks() As Long, ByRef Goes() As Long, ByVal S As Long) As Long
    Dim k As Long, before As Long, isGone As Boolean, line As Long
    Arrival = Abs(Goes(S)) And Not IS_HEADER
    If (O.Info(S) And 2) = 0 Or (O.Info(S) And 8) <> 0 Then Exit Function
    For k = 1 To O.Count
        If (O.Info(k) And 5) <> 0 And O.Line(k) > before And O.Line(k) < O.Line(S) Then before = O.Line(k)
        If (O.Info(k) And 4) <> 0 And O.Line(k) = O.Line(S) Then Exit Function
    Next
    For k = 0 To O.Labels - 1
        If O.Label(k) > before And O.Label(k) < O.Line(S) Then before = O.Label(k)
        If O.Label(k) = O.Line(S) Then Exit Function
    Next
    If before = 0 Then Exit Function
    line = LineNow(Moves, before, isGone)
    If isGone Then Exit Function
    k = NextFrom(N, line + 1)
    If FitsBlock(O, N, Blocks, S, k) Then Arrival = k
End Function

' The first statement at line Line or after it: what the program would come to from the place before that line. From the end of an If's or Case's part that is
' what is after the whole block. The last one: End Sub.
Private Function NextFrom(ByRef N As LlProc, ByVal Line As Long) As Long
    Dim k As Long
    For k = 1 To N.Count
        If (N.Info(k) And 1) <> 0 Then NextFrom = k
        If Line > 0 And N.Line(k) >= Line Then
            If (N.Info(k) And 4) <> 0 Then
                Line = N.EndLine(k)
            ElseIf (N.Info(k) And 1) <> 0 Then
                Exit Function
            End If
        End If
    Next
End Function

' The procedure D as it goes on in the frame of another version: its variables are where the frame says (+64: DebugTalk's X_VARS), and it begins with a jump.
Private Sub WriteForm(ByVal D As Long, ByRef P As LlProc)
    Dim t As Long, i As Long, e As Long, body As Long, f As Long, s As String, out As String, k As Long, taken As String, a As Long, x As String, isOut As Boolean, isSelf As Boolean, params As String
    f = mDefs(D).File: t = 2 * f + 1
    params = ParamsOf(D)
    out = "  %dbg.xp = getelementptr inbounds i8, ptr %dbg.frame, i64 64" & vbLf & "  %dbg.x = load ptr, ptr %dbg.xp, align 8" & vbLf & _
        "  %dbg.vp = getelementptr inbounds i8, ptr %dbg.x, i64 8" & vbLf & "  %dbg.v = load ptr, ptr %dbg.vp, align 8" & vbLf
    If InStr(params, "ptr %me") > 0 Then out = out & "  %dbg.mp = getelementptr inbounds i8, ptr %dbg.frame, i64 24" & vbLf & "  %me = load ptr, ptr %dbg.mp, align 8" & vbLf
    taken = "|"
    For k = 0 To P.Slots - 1
        s = P.Slot(k)
        If Left$(s, 1) = "%" And Left$(s, 5) <> "%""st." And InStr(taken, "|" & s & "|") = 0 Then
            taken = taken & s & "|"
            out = out & "  %dbg.v" & k & " = getelementptr inbounds i8, ptr %dbg.v, i64 " & 8 * k & vbLf & "  " & s & " = load ptr, ptr %dbg.v" & k & ", align 8" & vbLf
        End If
    Next
    body = LineStart(t, mDefs(D).At, mDefs(D).At + mDefs(D).Size, "body:")
    i = LineStart(t, mDefs(D).At, body, "entry:") + 7
    Do While i < body
        e = i
        Do While mTexts(t).B(e) <> 10
            e = e + 1
        Loop
        s = Piece(mTexts(t).B, i, e - i)
        isOut = False
        ' what is about a variable that the frame has, or about the frame itself, is not in it
        If Left$(s, 3) = "  %" Then
            x = Mid$(s, 3, InStr(s, " = ") - 3)
            isOut = InStr(taken, "|" & x & "|") > 0 Or x = "%dbg.frame" Or x Like "%dbg.[af]#*"
        ElseIf Left$(s, 8) = "  store " Then
            a = InStrRev(s, ", ptr ")
            x = Mid$(s, a + 6, InStrRev(s, ", align ") - a - 6)
            isOut = InStr(taken, "|" & x & "|") > 0 Or x = "%dbg.frame" Or x Like "%dbg.[af]#*"
        ElseIf InStr(s, "@llvm.memset.p0.i64(ptr align ") > 0 Then
            a = InStr(InStr(s, "(ptr align ") + 11, s, " ")
            x = Mid$(s, a + 1, InStr(a, s, ", i8 0") - a - 1)
            isOut = InStr(taken, "|" & x & "|") > 0
        ElseIf Left$(s, 3) = "  ;" Then
            isOut = True
        End If
        If Not isOut Then out = out & Replace(s, "label %body", "label %dbg.start") & vbLf
        i = e + 1
    Loop
    out = "define internal i32 @""dbg.w." & mDefs(D).Name & """(ptr %tb, ptr %dbg.frame, ptr %result) #" & IIf(InStr(HeadOf(D), ") #1 ") > 0, "1", "0") & " noinline optnone {" & vbLf & "entry:" & vbLf & out & _
        "dbg.start:" & vbLf & "  %dbg.sp = getelementptr inbounds i8, ptr %dbg.frame, i64 16" & vbLf & "  %dbg.s = load i32, ptr %dbg.sp, align 8" & vbLf & "  store i32 %dbg.s, ptr %dbg.next, align 4" & vbLf & "  br label %dbg.jump" & vbLf
    mIsData = False
    isSelf = True
    WritePiece f, ToBytes(out), 0, Len(out), isSelf
    WritePiece f, mTexts(t).B, body, mDefs(D).At + mDefs(D).Size, isSelf
End Sub

Private Function HeadOf(ByVal D As Long) As String
    Dim t As Long, k As Long
    t = 2 * mDefs(D).File + mDefs(D).Side
    k = mDefs(D).At
    Do While mTexts(t).B(k) <> 10
        k = k + 1
    Loop
    HeadOf = Piece(mTexts(t).B, mDefs(D).At, k - mDefs(D).At)
End Function

' The debugger's table of a procedure (its parts, "dbg.p.name.s", are not).
Private Function IsTable(ByVal D As Long) As Boolean
    Dim p As Long
    If D < 0 Then Exit Function
    If Left$(mDefs(D).Name, 6) <> "dbg.p." Then Exit Function
    p = FindDef(Mid$(mDefs(D).Name, 7), mDefs(D).File, 1)
    If p >= 0 Then IsTable = IsProc(p)
End Function

Private Function ToBytes(ByVal Text As String) As Byte()
    Dim b() As Byte, k As Long
    ReDim b(0 To Len(Text))
    For k = 1 To Len(Text)
        b(k - 1) = AscW(Mid$(Text, k, 1))
    Next
    ToBytes = b
End Function

Private Sub WritePiece(ByVal F As Long, ByRef B() As Byte, ByVal At As Long, ByVal Past As Long, ByRef IsSelf As Boolean)
    Dim k As Long, from As Long, s As String, q As Boolean, p As Long
    from = At
    k = At
    Do While k < Past
        If B(k) = 64 Then
            p = 0
            If k + 1 < Past Then If B(k + 1) = 34 Or IsWord(B(k + 1)) Then p = 1
            If p = 0 And k - from > 3 Then
                If B(k - 1) = 59 And B(k - 2) = 32 Then
                    ' "i64 1234 ;@": a place in the debugger's map
                    p = k - 2
                    Do While B(p - 1) >= 48 And B(p - 1) <= 57
                        p = p - 1
                    Loop
                    mFiles(F).Out.Append Piece(B, from, p - from)
                    mFiles(F).Out.Append CStr(CLng(Piece(B, p, k - 2 - p)) + MapShift(F))
                    from = k - 2
                    p = 0
                End If
            End If
            If p <> 0 Then
                s = NameAt(B, k, p, q)
                mFiles(F).Out.Append Piece(B, from, k - from)
                If IsSelf Then mFiles(F).Out.Append IIf(q, "@""" & s & """", "@" & s) Else mFiles(F).Out.Append RefText(F, s, q)
                IsSelf = False
                If mWhy <> "" Then Exit Sub
                k = p - 1
                from = p
            End If
        End If
        k = k + 1
    Loop
    mFiles(F).Out.Append Piece(B, from, Past - from)
End Sub

' How far the places in the debugger's map of file F's module move: its changed procedures get new ones, as those that stay keep theirs.
Private Function MapShift(ByVal F As Long) As Long
    If mFiles(F).Place = 0 Then
        If mFree + mFiles(F).Lines > mFreeEnd Then mWhy = "it has been changed too often": Exit Function
        mFiles(F).Place = mFree
        mFree = mFree + mFiles(F).Lines
    End If
    MapShift = mFiles(F).Place - mFiles(F).At
End Function

' How the patch names what file F of the changed program calls Name.
Private Function RefText(ByVal F As Long, ByVal Name As String, ByVal Quoted As Boolean) As String
    Dim d As Long, a As LongLong, brings As Boolean, isNewest As Boolean, isNew As Boolean, p As Long, h As Long
    RefText = IIf(Quoted, "@""" & Name & """", "@" & Name)
    If Left$(Name, 5) = "llvm." Then
        If InStr(mFiles(F).Declared, "|" & Name & "|") = 0 Then mFiles(F).Declared = mFiles(F).Declared & Name & "|"
        Exit Function
    End If
    d = FindDef(Name, F, 1)
    If IsNumbered(Name) And Not Quoted Then
        brings = True
    ElseIf Left$(Name, 6) = "dbg.p." Then
        brings = True
        If IsTable(d) Then
            ' (that of a procedure that stays is found where it is)
            If Not mDefs(d).Taken Or mDefs(d).Moved Then brings = False: isNewest = True
        End If
    ElseIf Left$(Name, 6) = "dbg.m." And d >= 0 Then
        brings = mDefs(d).IsHere
    ElseIf Right$(Name, 6) = ".$late" And d >= 0 Then
        brings = True                   ' (it is asked for only when it is another: Look)
    ElseIf d >= 0 Then
        ' (LLVM may give a function that only its module sees other parameters: its address is not used, unless a table has it)
        If mDefs(d).IsFunc And Not mIsData Then brings = Starts(mTexts(2 * F + 1).B, mDefs(d).At, "define internal")
    End If
    If Not brings Then
        ' (a variable that was taken out and is there again is another one than the old one of its name)
        h = d
        If h < 0 Then h = FindOutside(Name, False)
        If h >= 0 Then
            If Not mFiles(mDefs(h).File).Same And Not IsProc(h) And Left$(Name, 4) <> "dbg." Then isNew = FindDef(Name, mDefs(h).File, 0) < 0
            If isNew And Left$(Name, 4) = "udt." Then isNew = Not IsTypeThere(h)
            If isNew Then d = h
        End If
        ' (a procedure's first address leads to the newest version; all else that a patch brought is there once, or once more after it was taken out)
        If Left$(Name, 6) <> "dbg.m." Then If AddressOfName("dbg.p." & Name, False) = 0 Then isNewest = True
        If Not isNew Then a = AddressOfName(Name, isNewest)
        If a <> 0 Then RefText = "inttoptr (i64 " & a & " to ptr)": Exit Function
        If d < 0 Then d = FindOutside(Name, True)
        If d >= 0 Then
            brings = True
            If mDefs(d).File <> F Then AddOutside F, Name
        ElseIf InStr(mImports, "|" & Name & vbLf) > 0 Then
            If InStr(vbLf & mNeeds, "|" & Name & vbLf) = 0 Then
                p = InStr(mImports, "|" & Name & vbLf)
                mNeeds = mNeeds & Mid$(mImports, InStrRev(mImports, vbLf, p) + 1, p - InStrRev(mImports, vbLf, p)) & Name & vbLf
            End If
            AddOutside F, Name
            Exit Function
        End If
    End If
    If brings And d >= 0 Then Take d: Exit Function
    mWhy = PlainName(Name) & " is not in the program"
End Function

' The definition of Name in any text of the changed program (InAll: also in those that are as before): for what the program that runs has not,
' a function of the library that is used for the first time.
Private Function FindOutside(ByVal Name As String, ByVal InAll As Boolean) As Long
    Dim k As Long
    If InAll Then
        For k = 0 To mFileCount - 1
            If Not mFiles(k).IsRead Then ReadDefs k, 1: mFiles(k).IsRead = True
        Next
    End If
    k = mFirst(HashOf(Name))
    Do While k > 0
        If mDefs(k - 1).Side = 1 And Not mDefs(k - 1).IsHere Then If mDefs(k - 1).Name = Name Then Exit Do
        k = mDefs(k - 1).NextOne
    Loop
    FindOutside = k - 1
End Function

' What std-lib knows a Type by: every text that uses the Type has it, but there is one in the program. D, in a text that did not use it before, is that one.
Private Function IsTypeThere(ByVal D As Long) As Boolean
    Dim k As Long
    For k = 0 To mFileCount - 1
        If mFiles(k).Same And Not mFiles(k).IsOld Then ReadDefs k, 0: mFiles(k).IsOld = True
    Next
    k = mFirst(HashOf(mDefs(D).Name))
    Do While k > 0
        If mDefs(k - 1).Side = 0 Then If mDefs(k - 1).Name = mDefs(D).Name Then IsTypeThere = SameDef(k - 1, D): Exit Function
        k = mDefs(k - 1).NextOne
    Loop
End Function

Private Sub AddOutside(ByVal F As Long, ByVal Name As String)
    If InStr(mFiles(F).Outside, "|" & Name & "|") = 0 Then mFiles(F).Outside = mFiles(F).Outside & Name & "|"
End Sub

Private Function Externals(ByVal F As Long) As String
    Dim w() As String, k As Long
    w = Split(mFiles(F).Outside, "|")
    For k = 0 To UBound(w)
        If w(k) <> "" Then Externals = Externals & "@""" & w(k) & """ = external global i8" & vbLf
    Next
End Function

Private Function Declares(ByVal Names As String) As String
    Dim w() As String, k As Long, p As Long
    w = Split(Names, "|")
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            p = InStr(mLlvm, "|" & w(k) & "|declare ")
            If p > 0 Then p = p + Len(w(k)) + 2: Declares = Declares & Mid$(mLlvm, p, InStr(p, mLlvm, "|") - p) & vbLf
        End If
    Next
End Function
#End If
