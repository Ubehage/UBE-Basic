'Reads the lists of system functions from the compiler's and the library's source and checks each name against
'export lists recorded from the oldest systems at hand (the case folder): the functions the start-up code declares and
'binds (modTargetWindows KERNEL32_FLOOR; on Linux modTargetLinux LIBC_FLOOR, bound: glibc 2.3 or older, and LIBC_NEWER
'and LIBC_UNDECLARED, glibc 2.34 or older, the oldest glibc made programs run on), and every Declare of the modules of
'the library (std-lib UBECore.vbp, win-lib UBEWin.vbp, lin-lib UBELin.vbp) and of the compiler, which UBE makes too
'(bootstrap UBE64.ube, UBE64NoConsole.ube, UBELinux.ube, with their hosts). A Declare is read the way the compiler
'reads it: continued lines joined, keywords in any case, tabs as spaces, the Alias name when there is one, the Lib name
'in any case with or without .dll. Its arguments are the repository's folder and the case's folder. It writes how many
'names each list has and each name that fails; the exit code is the number of names that fail.
Option Explicit

Private Repository As String
Private CaseFolder As String
Private Failures As Long

'Returns the next argument of Command$ from Place on (quoted or not), and moves Place past it.
Private Function NextArgument(ByVal Text As String, ByRef Place As Long) As String
  Dim Finish As Long
  Do While (Place <= Len(Text))
    If (Mid$(Text, Place, 1) <> " ") Then Exit Do
    Place = (Place + 1)
  Loop
  If (Place > Len(Text)) Then Exit Function
  If (Mid$(Text, Place, 1) = """") Then
    Finish = InStr(Place + 1, Text, """")
    If (Finish = 0) Then Finish = (Len(Text) + 1)
    NextArgument = Mid$(Text, Place + 1, Finish - Place - 1)
    Place = (Finish + 1)
  Else
    Finish = InStr(Place, Text, " ")
    If (Finish = 0) Then Finish = (Len(Text) + 1)
    NextArgument = Mid$(Text, Place, Finish - Place)
    Place = Finish
  End If
End Function

'Returns the lines of a file (a CR at the end of one left out), in an array as long as they are.
Private Function FileLines(ByVal Path As String) As String()
  Dim F As Integer
  Dim S As String
  Dim Lines() As String
  Dim Count As Long
  ReDim Lines(1023)
  F = FreeFile
  Open Path For Input As #F
  Do While Not EOF(F)
    Line Input #F, S
    If (Right$(S, 1) = vbCr) Then S = Left$(S, Len(S) - 1)
    If (Count > UBound(Lines)) Then ReDim Preserve Lines((2 * Count) - 1)
    Lines(Count) = S
    Count = (Count + 1)
  Loop
  Close #F
  If (Count = 0) Then Count = 1
  ReDim Preserve Lines(Count - 1)
  FileLines = Lines
End Function

'Returns the lines of a file, each with an LF after it (a CR before it left out).
Private Function ReadLines(ByVal Path As String) As String
  ReadLines = Join(FileLines(Path), vbLf) & vbLf
End Function

'Returns the logical lines of a source file as the compiler reads them: a line that ends in a space (or tab) and _ goes
'on in the next one, joined with a space; each tab is a space.
Private Function LogicalLines(ByVal Path As String) As String()
  Dim Lines() As String
  Dim Logical() As String
  Dim Index As Long
  Dim Count As Long
  Dim L As String
  Dim Joined As String
  Lines = FileLines(Path)
  ReDim Logical(UBound(Lines))
  For Index = 0 To UBound(Lines)
    L = RTrim$(Replace(Lines(Index), vbTab, " "))
    If ((L = "_") Or (Right$(L, 2) = " _")) Then
      Joined = Joined & Left$(L, Len(L) - 1) & " "
    Else
      Logical(Count) = Joined & L
      Count = (Count + 1)
      Joined = ""
    End If
  Next Index
  If (Len(Joined) > 0) Then
    Logical(Count) = Joined
    Count = (Count + 1)
  End If
  If (Count = 0) Then Count = 1
  ReDim Preserve Logical(Count - 1)
  LogicalLines = Logical
End Function

'Returns the next word of a line from Place on (letters, digits, _ and a type character after them), or a text in quotes
'with its quotes, or one other character; "" at the end. Moves Place past it.
Private Function NextWord(ByVal Text As String, ByRef Place As Long) As String
  Dim Start As Long
  Dim C As String
  Do While (Place <= Len(Text))
    If (Mid$(Text, Place, 1) <> " ") Then Exit Do
    Place = (Place + 1)
  Loop
  If (Place > Len(Text)) Then Exit Function
  Start = Place
  C = Mid$(Text, Place, 1)
  If (C = """") Then
    Place = InStr(Place + 1, Text, """")
    If (Place = 0) Then Place = Len(Text)
    Place = (Place + 1)
  ElseIf (InStr("abcdefghijklmnopqrstuvwxyz0123456789_", LCase$(C)) > 0) Then
    Do While (Place <= Len(Text))
      If (InStr("abcdefghijklmnopqrstuvwxyz0123456789_", LCase$(Mid$(Text, Place, 1))) = 0) Then Exit Do
      Place = (Place + 1)
    Loop
    If (Place <= Len(Text)) Then
      If (InStr("%&!#@$^", Mid$(Text, Place, 1)) > 0) Then Place = (Place + 1)
    End If
  Else
    Place = (Place + 1)
  End If
  NextWord = Mid$(Text, Start, Place - Start)
End Function

'Tells whether a word is a text in quotes, and gives the text without them in Inside.
Private Function Quoted(ByVal Word As String, ByRef Inside As String) As Boolean
  If (Len(Word) < 2) Then Exit Function
  If ((Left$(Word, 1) <> """") Or (Right$(Word, 1) <> """")) Then Exit Function
  Inside = Mid$(Word, 2, Len(Word) - 2)
  Quoted = True
End Function

'Returns the text of the String constant Name in a module's source (between the quotes of its line).
Private Function ConstantText(ByVal Source As String, ByVal Name As String) As String
  Dim Start As Long
  Dim Finish As Long
  Start = InStr(Source, vbLf & "Private Const " & Name & " As String = """)
  If (Start = 0) Then
    Console.WriteLine "  no constant " & Name
    Failures = (Failures + 1)
    Exit Function
  End If
  Start = (InStr(Start + 1, Source, """") + 1)
  Finish = InStr(Start, Source, """" & vbLf)
  ConstantText = Mid$(Source, Start, Finish - Start)
End Function

'Returns the function names of an import list ("|void @ExitProcess(i32) noreturn|..."), each with a space after it.
Private Function ImportListNames(ByVal List As String) As String
  Dim Start As Long
  Dim Finish As Long
  Start = InStr(List, "@")
  Do While (Start > 0)
    Finish = InStr(Start, List, "(")
    ImportListNames = ImportListNames & Mid$(List, Start + 1, Finish - Start - 1) & " "
    Start = InStr(Finish, List, "@")
  Loop
End Function

'Adds the modules a project file lists (Module= and Class= lines) to Paths, each as its path with a space after it,
'once: the paths of a project are relative to its folder.
Private Sub ProjectModules(ByVal Folder As String, ByVal Project As String, ByRef Paths As String)
  Dim Lines() As String
  Dim Index As Long
  Dim Path As String
  Lines = Split(ReadLines(Folder & "/" & Project), vbLf)
  For Index = 0 To UBound(Lines)
    If ((LCase$(Left$(Lines(Index), 7)) = "module=") Or (LCase$(Left$(Lines(Index), 6)) = "class=")) Then
      Path = Replace(Folder & "/" & Trim$(Mid$(Lines(Index), InStr(Lines(Index), ";") + 1)), "\", "/")
      If (InStr(" " & Paths, " " & Path & " ") = 0) Then Paths = Paths & Path & " "
    End If
  Next Index
End Sub

'Adds Item and a space to List when it is not in it yet.
Private Sub AddOnce(ByRef List As String, ByVal Item As String)
  If (InStr(" " & List, " " & Item & " ") = 0) Then List = List & Item & " "
End Sub

'Adds every Declare of a module to Windows ("library!name ", the library in lower case without .dll) or Linux ("name ",
'for Lib "libc.so.6"), by the name the DLL exports (its Alias, or its own name without a type character), each once. A
'Declare of another library, one by number or one the case cannot read is a failure: the case must learn it.
Private Sub ModuleDeclares(ByVal Path As String, ByRef Windows As String, ByRef Linux As String)
  Dim Lines() As String
  Dim Index As Long
  Dim Place As Long
  Dim Word As String
  Dim Name As String
  Dim Library As String
  Dim Entry As String
  Lines = LogicalLines(Path)
  For Index = 0 To UBound(Lines)
    Place = 1
    Word = LCase$(NextWord(Lines(Index), Place))
    If ((Word = "private") Or (Word = "public") Or (Word = "friend") Or (Word = "global")) Then Word = LCase$(NextWord(Lines(Index), Place))
    If (Word = "declare") Then
      Word = LCase$(NextWord(Lines(Index), Place))
      If (Word = "ptrsafe") Then Word = LCase$(NextWord(Lines(Index), Place))
      Name = NextWord(Lines(Index), Place)
      If (InStr("%&!#@$^", Right$(Name, 1)) > 0) Then Name = Left$(Name, Len(Name) - 1)
      Entry = Name
      Word = Word & " " & LCase$(NextWord(Lines(Index), Place))
      If (Right$(Word, 6) = " cdecl") Then Word = Left$(Word, Len(Word) - 5) & LCase$(NextWord(Lines(Index), Place))
      If (((Word <> "sub lib") And (Word <> "function lib")) Or Not Quoted(NextWord(Lines(Index), Place), Library)) Then
        Console.WriteLine "  a Declare the case cannot read (" & Path & "): " & Lines(Index)
        Failures = (Failures + 1)
      Else
        If (LCase$(NextWord(Lines(Index), Place)) = "alias") Then
          If Not Quoted(NextWord(Lines(Index), Place), Entry) Then Entry = ""
        End If
        If ((Len(Entry) = 0) Or (Left$(Entry, 1) = "#")) Then
          Console.WriteLine "  a Declare by number or without a name (" & Path & "): " & Lines(Index)
          Failures = (Failures + 1)
        ElseIf (Library = "libc.so.6") Then
          AddOnce Linux, Entry
        Else
          Library = LCase$(Mid$(Library, InStrRev(Replace(Library, "\", "/"), "/") + 1))
          If (Right$(Library, 4) = ".dll") Then Library = Left$(Library, Len(Library) - 4)
          If ((Library = "kernel32") Or (Library = "user32") Or (Library = "ntdll") Or (Library = "oleaut32")) Then
            AddOnce Windows, Library & "!" & Entry
          Else
            Console.WriteLine "  no recorded list for " & Library & ": " & Entry & " (" & Path & ")"
            Failures = (Failures + 1)
          End If
        End If
      End If
    End If
  Next Index
End Sub

'Returns a recorded export list (the case folder's File: a name, or a name and its version, on each line; # starts a
'comment) as LF, then each line, then LF. The last one read is kept.
Private Function Recorded(ByVal File As String) As String
  Static LastFile As String
  Static LastText As String
  If (File <> LastFile) Then
    LastText = vbLf & ReadLines(CaseFolder & "/" & File)
    LastFile = File
  End If
  Recorded = LastText
End Function

'Checks each name of Names (each with a space after it; "library!name" when Library is "") against Windows 7's export
'list of its library, and writes the count and every name that is missing (each a failure).
Private Sub CheckWindows(ByVal Title As String, ByVal Names As String, ByVal Library As String)
  Dim Items() As String
  Dim Index As Long
  Dim Count As Long
  Dim Dll As String
  Dim Name As String
  Items = Split(Trim$(Names), " ")
  For Index = 0 To UBound(Items)
    Dll = Library
    Name = Items(Index)
    If (Len(Dll) = 0) Then
      Dll = Left$(Name, InStr(Name, "!") - 1)
      Name = Mid$(Name, InStr(Name, "!") + 1)
    End If
    Count = (Count + 1)
    If ((Dll <> "kernel32") And (Dll <> "user32") And (Dll <> "ntdll") And (Dll <> "oleaut32")) Then
      Console.WriteLine "  no recorded list for " & Dll & ": " & Name
      Failures = (Failures + 1)
    ElseIf (InStr(Recorded("windows7-" & Dll & ".txt"), vbLf & Name & vbLf) = 0) Then
      Console.WriteLine "  not in Windows 7's " & Dll & ".dll: " & Name
      Failures = (Failures + 1)
    End If
  Next Index
  Console.WriteLine Title & ": " & CStr(Count) & " names checked"
End Sub

'Checks each name of Names (each with a space after it) against the default versions of glibc 2.39's libc.so.6: each must
'have one no newer than 2.Highest.
Private Sub CheckLinux(ByVal Title As String, ByVal Names As String, ByVal Highest As Long)
  Dim Items() As String
  Dim Index As Long
  Dim Count As Long
  Dim List As String
  Dim Start As Long
  Dim Version As String
  Dim Minor As Long
  List = Recorded("glibc-2.39-libc.txt")
  Items = Split(Trim$(Names), " ")
  For Index = 0 To UBound(Items)
    Count = (Count + 1)
    Start = InStr(List, vbLf & Items(Index) & " GLIBC_")
    If (Start = 0) Then
      Console.WriteLine "  not in glibc's libc.so.6: " & Items(Index)
      Failures = (Failures + 1)
    Else
      Start = (Start + Len(Items(Index)) + 8)
      Version = Mid$(List, Start, InStr(Start, List, vbLf) - Start)
      Minor = CLng(Split(Version & ".", ".")(1))
      If ((Left$(Version, 2) <> "2.") Or (Minor > Highest)) Then
        Console.WriteLine "  in libc.so.6 only since glibc " & Version & ": " & Items(Index)
        Failures = (Failures + 1)
      End If
    End If
  Next Index
  Console.WriteLine Title & ": " & CStr(Count) & " names checked"
End Sub

Function Main() As Long
  Dim Place As Long
  Dim Windows As String
  Dim Linux As String
  Dim Paths As String
  Dim Modules() As String
  Dim Index As Long
  Dim Source As String
  Console.Show
  Place = 1
  Repository = NextArgument(Command$, Place)
  CaseFolder = NextArgument(Command$, Place)
  Source = ReadLines(Repository & "/compiler/modTargetWindows.bas")
  CheckWindows "Windows start-up code, bound (KERNEL32_FLOOR)", ImportListNames(ConstantText(Source, "KERNEL32_FLOOR")), "kernel32"
  ProjectModules Repository & "/std-lib", "UBECore.vbp", Paths
  ProjectModules Repository & "/std-lib/win-lib", "UBEWin.vbp", Paths
  ProjectModules Repository & "/std-lib/lin-lib", "UBELin.vbp", Paths
  ProjectModules Repository & "/bootstrap", "UBE64.ube", Paths
  ProjectModules Repository & "/bootstrap", "UBE64NoConsole.ube", Paths
  ProjectModules Repository & "/bootstrap", "UBELinux.ube", Paths
  Modules = Split(Trim$(Paths), " ")
  Console.WriteLine "modules read: " & CStr(UBound(Modules) + 1)
  For Index = 0 To UBound(Modules)
    ModuleDeclares Modules(Index), Windows, Linux
  Next Index
  CheckWindows "Windows Declares of the library and the compiler", Windows, ""
  Source = ReadLines(Repository & "/compiler/modTargetLinux.bas")
  CheckLinux "Linux start-up code, bound, glibc 2.3 (LIBC_FLOOR)", ImportListNames(ConstantText(Source, "LIBC_FLOOR")), 3
  CheckLinux "Linux start-up code, glibc 2.34 (LIBC_NEWER)", ImportListNames(ConstantText(Source, "LIBC_NEWER")), 34
  CheckLinux "Linux start-up code, undeclared, glibc 2.34 (LIBC_UNDECLARED)", ConstantText(Source, "LIBC_UNDECLARED") & " ", 34
  CheckLinux "Linux Declares of the library and the compiler, glibc 2.34", Linux, 34
  Console.WriteLine "failures " & CStr(Failures)
  Main = Failures
End Function
