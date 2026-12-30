Attribute VB_Name = "PatchMaker"
' Code that is changed while the program runs (compiler/DESIGN.md "Changing code in break mode"): compares the LLVM texts of the program that runs
' with those of the changed one, and writes the texts of a small library with only the procedures that differ. What exists in the program is written
' there as a number, its address. Every other difference is a reason to refuse: then the program must be started again.
Option Explicit

#If UBE Then
Private Type LlFile
    Name As String
    Same As Boolean                 ' both texts are the same
    IsRead As Boolean               ' its definitions are noted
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
    Moved As Boolean                ' the table of a procedure whose code is as before: it is written over the one there is
End Type

' The debugger's map has so many bytes more with -edit (CodeGen.EDIT_ROOM).
Public Const MAP_ROOM As Long = 4194304
Private Const BUCKETS As Long = 65536
Private Const TABLE_ENTRY As String = "{ ptr, ptr, i64, i64, ptr, i64, i64, ptr, ptr, i64, i64, i64 } "   ' CodeGen's DEBUG_ENTRY
Private Const PROC_ENTRY As String = "{ ptr, i64, i64, ptr } "
Private Const TYPE_ENTRY As String = "{ ptr, ptr, i64, ptr } "
Private Const FOUR As String = "{ i64, ptr, i64, ptr }"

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

' Names: the texts "m3-Calls.ll|entry.ll|...". Folders: where the texts of the program are that runs, and those of the changed one, with a separator
' at the end. Maps: the linker's lists "file|file|", first the program's, then those of its patches; Anchors: for each the address of dbg.program or
' UbePatch, with a comma between. Places: Compilation.Places. Imports: what the program calls of the system's libraries; only what the patch calls is
' left of it. Gives the texts of the patch in Files (Count = 0: nothing has changed); else the reason why not.
Public Function MakePatch(ByVal Names As String, ByVal Places As String, ByVal OldFolder As String, ByVal NewFolder As String, ByVal Maps As String, ByVal Anchors As String, _
    ByVal Linux As Boolean, ByRef Imports As String, ByRef Files() As String, ByRef Count As Long) As String
    Dim w() As String, a() As String, k As Long, n As Long, table As String, extern As String, entries As Long, before As LongLong, was As LongLong, s As String
    Dim tables As String, tableCount As Long, mods As String, modCount As Long, more As Boolean
    Forget
    Count = 0
    mImports = vbLf & Imports: Imports = ""
    s = ReadTextFile(OldFolder & "places.txt")
    k = InStr(s, "|")
    If k = 0 Then MakePatch = "the folder " & OldFolder & " is not of this program": Exit Function
    mFree = CLng(Left$(s, k - 1)): mFreeEnd = CLng(Mid$(s, k + 1))
    w = Split(Names, "|")
    ReDim mFiles(0 To UBound(w) + 1)
    ReDim mTexts(0 To 2 * UBound(w) + 3)
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            mFiles(mFileCount).Name = w(k)

            If FileExists(OldFolder & w(k)) Then mTexts(2 * mFileCount).Size = ReadBytesFile(OldFolder & w(k), mTexts(2 * mFileCount).B)
            mTexts(2 * mFileCount + 1).Size = ReadBytesFile(NewFolder & w(k), mTexts(2 * mFileCount + 1).B)
            mFiles(mFileCount).Same = SameBytes(mFileCount)
            If w(k) Like "m#*-*" Then
                s = Mid$(w(k), 2, InStr(w(k), "-") - 2)
                If InStr(Places, "|" & s & ":") > 0 Then
                    a = Split(Mid$(Places, InStr(Places, "|" & s & ":") + 1), "|")
                    a = Split(a(0), ":")
                    mFiles(mFileCount).At = CLng(a(1)): mFiles(mFileCount).Lines = CLng(a(2))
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
    ' the procedures, and all that they need and the program has not
    Do
        more = False
        For k = 0 To mFileCount - 1
            Do While mFiles(k).Written < mFiles(k).Queued And mWhy = ""
                WriteDef mFiles(k).Queue(mFiles(k).Written)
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
                table = table & FOUR & " { i64 " & before & ", ptr @""" & s & """, i64 " & was & ", ptr @""dbg.p." & s & """ }"
                extern = extern & "@""" & s & """ = external global i8" & vbLf & "@""dbg.p." & s & """ = external global i8" & vbLf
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
    If entries + tableCount + modCount > 0 Then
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
            "@UbePatch = " & IIf(Linux, "", "dllexport ") & "constant { i64, ptr, i64, ptr, i64, ptr } { i64 " & entries & ", ptr @UbeProcs, i64 " & tableCount & ", ptr @UbeTables, i64 " & _
            modCount & ", ptr @UbeModules }, align 8" & vbLf & _
            IIf(Linux, "", Mover("memset", "i32") & Mover("memcpy", "ptr") & Mover("memmove", "ptr") & Prober() & "@_fltused = constant i32 39029, align 4" & vbLf)
        Count = Count + 1
    End If
    Forget
End Function

Private Sub Forget()
    Erase mFiles: Erase mTexts: Erase mDefs: Erase mBook: Erase mBookName: Erase mBookNext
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
    o = FindDef(s, mDefs(D).File, 0)
    If o < 0 Then
        If IsProc(D) Then Take D: Take FindDef("dbg.p." & s, mDefs(D).File, 1)
        Exit Sub
    End If
    If Not SameDef(o, D) Then
        If Not (IsProc(D) And IsProc(o)) Then mWhy = Reason(s): Exit Sub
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

' Why a difference in the definition Name of the text needs a new start.
Private Function Reason(ByVal Name As String) As String
    Dim p As Long
    p = InStr(Name, ".$")
    If Name = "ube.threadvars" Then
        Reason = "its PerThread variables are others"
    ElseIf Left$(Name, 4) = "std~" Then
        Reason = "it needs " & PlainName(Mid$(Name, 5)) & " of the library made in another way"
    ElseIf p > 1 Then
        Reason = "the members or variables of " & PlainName(Left$(Name, p - 1)) & " are others"
    ElseIf Left$(Name, 4) = "udt." Or Left$(Name, 5) = "udtn." Then
        Reason = "the Type " & PlainName(Mid$(Name, InStr(Name, ".") + 1)) & " is another"
    Else
        Reason = PlainName(Name) & " is another"
    End If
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
    LookList mDefs(D).Name & ".v", f, TABLE_ENTRY, isClass
    LookList mDefs(D).Name & ".p", f, PROC_ENTRY, False
    LookList mDefs(D).Name & ".t", f, TYPE_ENTRY, False
    If mWhy = "" Then Take D
End Sub

' The records of a table: what is in both must be the same; IsFixed: and nothing new or gone, but constants.
Private Sub LookList(ByVal Name As String, ByVal F As Long, ByVal Kind As String, ByVal IsFixed As Boolean)
    Dim o As Long, d As Long, oldAt() As Long, newAt() As Long, oldEnd() As Long, newEnd() As Long, oldKey() As String, newKey() As String, n As Long, m As Long, j As Long, k As Long, isConst As Boolean, seen() As Boolean, same As Boolean
    If mWhy <> "" Then Exit Sub
    o = FindDef(Name, F, 0): d = FindDef(Name, F, 1)
    If o < 0 Or d < 0 Then mWhy = "a table of " & PlainName(Name) & " is missing": Exit Sub
    n = Records(o, Kind, oldAt, oldEnd, oldKey)
    m = Records(d, Kind, newAt, newEnd, newKey)
    ReDim seen(0 To n)
    For k = 0 To m - 1
        isConst = HasText(2 * F + 1, newAt(k), newEnd(k), "@dbg.c.")
        For j = 0 To n - 1
            If oldKey(j) = newKey(k) Then Exit For
        Next
        If j = n Then
            If IsFixed And Not isConst Then mWhy = "the variable " & KeyName(newKey(k)) & " is new, and objects of the class may exist": Exit Sub
        Else
            seen(j) = True
            If Not (isConst And HasText(2 * F, oldAt(j), oldEnd(j), "@dbg.c.")) Then
                If Kind = TYPE_ENTRY Then
                    same = SameDef(FindDef(LastName(2 * F, oldAt(j), oldEnd(j)), F, 0), FindDef(LastName(2 * F + 1, newAt(k), newEnd(k)), F, 1))
                Else
                    same = SameText(2 * F, oldAt(j), oldEnd(j), 2 * F + 1, newAt(k), newEnd(k), F, False)
                End If
                If Not same Then mWhy = "the declaration of " & KeyName(newKey(k)) & " is another": Exit Sub
            End If
        End If
    Next
    If Not IsFixed Then Exit Sub
    For j = 0 To n - 1
        If Not seen(j) Then If Not HasText(2 * F, oldAt(j), oldEnd(j), "@dbg.c.") Then mWhy = "the variable " & KeyName(oldKey(j)) & " is gone, and objects of the class may exist": Exit Sub
    Next
End Sub

' Where each record of table D begins and ends, and what is to be the same in both: the text that is its name, and of a procedure its kind.
Private Function Records(ByVal D As Long, ByVal Kind As String, ByRef At() As Long, ByRef Past() As Long, ByRef Key() As String) As Long
    Dim t As Long, depth As Long, i As Long, e As Long, n As Long, p As Long, q As Boolean, s As String, k As Long
    t = 2 * mDefs(D).File + mDefs(D).Side
    e = mDefs(D).At + mDefs(D).Size
    ReDim At(0 To 15): ReDim Past(0 To 15): ReDim Key(0 To 15)
    i = mDefs(D).At
    Do While mTexts(t).B(i) <> 93 And i < e          ' (the type: [n x { ... }])
        i = i + 1
    Loop
    Do While i < e
        If mTexts(t).B(i) = 123 Then
            If mTexts(t).B(i - 1) = 91 Or mTexts(t).B(i - 2) = 44 Then
                If Starts(mTexts(t).B, i, Kind & "{ ") Then
                    If n > UBound(At) Then ReDim Preserve At(0 To 2 * n): ReDim Preserve Past(0 To 2 * n): ReDim Preserve Key(0 To 2 * n)
                    At(n) = i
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
                    Key(n) = Mid$(s, InStr(s, " = "))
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
                        If Not SameConst(a, b, F) Then Exit Function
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

Private Function SameConst(ByVal A As String, ByVal B As String, ByVal F As Long) As Boolean
    Dim names() As String, shifts() As Long, n As Long, k As Long
    ' (what SameText knows of the procedure around it is kept)
    n = mShifts
    ReDim names(0 To n): ReDim shifts(0 To n)
    For k = 0 To n - 1
        names(k) = mPrefix(k): shifts(k) = mShift(k)
    Next
    SameConst = SameDef(FindDef(A, F, 0), FindDef(B, F, 1))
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
