Attribute VB_Name = "modText"
'Text encoding done by UBE's own code, the same on every system (CLAUDE.md, "Keep it portable").
Option Explicit

'Encodes text as UTF-8 into Bytes and returns the number of bytes. A lone surrogate becomes U+FFFD. Returns minus the
'number of a run-time error (without memory for Bytes: -7, or -14 in VB6) when it fails, from its handler (until
'0.0.300 an error went up one level only in the self-built compiler, and until 0.0.298 a ReDim that failed was skipped,
'the count was still returned and the host wrote nothing: "program.ll cannot be written: File too large" on Linux).
Public Function EncodeUtf8(ByVal Text As String, Bytes() As Byte) As Long
  Dim Length As Long
  Dim Position As Long
  Dim Count As Long
  Dim Code As Long
  Dim NextCode As Long

  On Error GoTo Failed
  Length = Len(Text)
  If (Length = 0) Then
    EncodeUtf8 = 0
    Exit Function
  End If
  ReDim Bytes(0 To ((Length * 3&) - 1&)) As Byte
  Position = 1
  Do While (Position <= Length)
    Code = (AscW(Mid$(Text, Position, 1)) And &HFFFF&)
    If ((Code >= &HD800&) And (Code <= &HDBFF&)) Then
      NextCode = 0
      If (Position < Length) Then NextCode = (AscW(Mid$(Text, (Position + 1), 1)) And &HFFFF&)
      If ((NextCode >= &HDC00&) And (NextCode <= &HDFFF&)) Then
        Code = (&H10000 + ((Code - &HD800&) * &H400&) + (NextCode - &HDC00&))
        Position = (Position + 1)
      Else
        Code = &HFFFD&
      End If
    ElseIf ((Code >= &HDC00&) And (Code <= &HDFFF&)) Then
      Code = &HFFFD&
    End If
    If (Code < &H80&) Then
      Bytes(Count) = Code
      Count = (Count + 1)
    ElseIf (Code < &H800&) Then
      Bytes(Count) = (&HC0& Or (Code \ &H40&))
      Bytes(Count + 1) = (&H80& Or (Code And &H3F&))
      Count = (Count + 2)
    ElseIf (Code < &H10000) Then
      Bytes(Count) = (&HE0& Or (Code \ &H1000&))
      Bytes(Count + 1) = (&H80& Or ((Code \ &H40&) And &H3F&))
      Bytes(Count + 2) = (&H80& Or (Code And &H3F&))
      Count = (Count + 3)
    Else
      Bytes(Count) = (&HF0& Or (Code \ &H40000))
      Bytes(Count + 1) = (&H80& Or ((Code \ &H1000&) And &H3F&))
      Bytes(Count + 2) = (&H80& Or ((Code \ &H40&) And &H3F&))
      Bytes(Count + 3) = (&H80& Or (Code And &H3F&))
      Count = (Count + 4)
    End If
    Position = (Position + 1)
  Loop
  EncodeUtf8 = Count
  Exit Function

Failed:
  EncodeUtf8 = -Err.Number
End Function

'Returns Length code points from Start (from 0) as text; code points above U+FFFF become surrogate pairs.
Public Function CodePointsToText(CodePoints() As Long, ByVal Start As Long, ByVal Length As Long) As String
  Dim Index As Long
  Dim Code As Long
  Dim Text As String
  Dim Size As Long
  Dim Position As Long

  'The text is made at its full size first and filled in, so long texts take linear time.
  For Index = Start To (Start + Length - 1)
    If (CodePoints(Index) >= &H10000) Then Size = (Size + 2) Else Size = (Size + 1)
  Next Index
  Text = String$(Size, " ")
  Position = 1
  For Index = Start To (Start + Length - 1)
    Code = CodePoints(Index)
    If (Code >= &H10000) Then
      Code = (Code - &H10000)
      Mid$(Text, Position, 1) = ChrW$(&HD800& + (Code \ &H400&))
      Mid$(Text, (Position + 1), 1) = ChrW$(&HDC00& + (Code And &H3FF&))
      Position = (Position + 2)
    Else
      Mid$(Text, Position, 1) = ChrW$(Code)
      Position = (Position + 1)
    End If
  Next Index
  CodePointsToText = Text
End Function

'Converts text into code points (from 0) and returns how many; surrogate pairs become one code point.
Public Function TextToCodePoints(ByVal Text As String, CodePoints() As Long) As Long
  Dim Bytes() As Byte
  Dim Units As Long
  Dim Index As Long
  Dim Code As Long
  Dim NextCode As Long
  Dim Count As Long

  Units = Len(Text)
  If (Units = 0) Then Exit Function
  Bytes = Text
  ReDim CodePoints(0 To (Units - 1)) As Long
  Index = 0
  Do While (Index < Units)
    Code = (Bytes(Index * 2&) Or (Bytes((Index * 2&) + 1&) * 256&))
    If ((Code >= &HD800&) And (Code <= &HDBFF&) And ((Index + 1) < Units)) Then
      NextCode = (Bytes((Index + 1) * 2&) Or (Bytes(((Index + 1) * 2&) + 1&) * 256&))
      If ((NextCode >= &HDC00&) And (NextCode <= &HDFFF&)) Then
        Code = (&H10000 + ((Code - &HD800&) * &H400&) + (NextCode - &HDC00&))
        Index = (Index + 1)
      End If
    End If
    CodePoints(Count) = Code
    Count = (Count + 1)
    Index = (Index + 1)
  Loop
  TextToCodePoints = Count
End Function

'Returns a name with its letters folded to one case, for comparing names: A-Z to a-z, and beyond ASCII by
'Unicode's simple case folding (modUnicode; with U+00C6 and U+00E6 first, Able and able are one name, as in
'VB6), the same on every PC (no
'regional settings). A folded character keeps its length (a pair of surrogates folds to a pair).
Public Function FoldName(ByVal Text As String) As String
  Dim Index As Long
  Dim Code As Long
  Dim NextCode As Long
  Dim Folded As Long

  Index = 1
  Do While (Index <= Len(Text))
    Code = (AscW(Mid$(Text, Index, 1)) And &HFFFF&)
    If ((Code >= 65) And (Code <= 90)) Then
      Mid$(Text, Index, 1) = ChrW$(Code + 32)
    ElseIf (Code >= 128) Then
      If ((Code >= &HD800&) And (Code <= &HDBFF&) And (Index < Len(Text))) Then
        NextCode = (AscW(Mid$(Text, (Index + 1), 1)) And &HFFFF&)
        If ((NextCode >= &HDC00&) And (NextCode <= &HDFFF&)) Then
          Folded = FoldCode(&H10000 + ((Code - &HD800&) * &H400&) + (NextCode - &HDC00&))
          If (Folded >= &H10000) Then
            Folded = (Folded - &H10000)
            Mid$(Text, Index, 2) = ChrW$(&HD800& + (Folded \ &H400&)) & ChrW$(&HDC00& + (Folded And &H3FF&))
          End If
          Index = (Index + 1)
        End If
      Else
        Folded = FoldCode(Code)
        If (Folded <> Code) Then Mid$(Text, Index, 1) = ChrW$(Folded)
      End If
    End If
    Index = (Index + 1)
  Loop
  FoldName = Text
End Function

'Returns a hash of a text, below 2^24, so nothing overflows, for the compiler's tables of names and labels.
'Every character counts in every bit: the remainder by a prime keeps them all (cutting off the high bits
'instead kept only the last few characters, and names with the same ending, as thousands in the Windows API
'declarations have, all met in one slot).
Public Function HashOf(ByVal Text As String) As Long
  Dim Index As Long
  Dim Hash As Long

  Hash = 5381
  For Index = 1 To Len(Text)
    Hash = (((Hash * 31&) + (AscW(Mid$(Text, Index, 1)) And &HFFFF&)) Mod 16777213)
  Next Index
  HashOf = Hash
End Function

'Tells whether a lower-case word is a keyword of VB6 or UBE, which cannot be used as a name.
Public Function IsKeyword(ByVal Folded As String) As Boolean
  Select Case Folded
    Case "and", "as", "asm", "boolean", "byref", "byte", "byval", "call", "callnew", "case", "const", "currency", _
         "date", "declare", "dim", "do", "double", "each", "else", "elseif", "end", "enum", "eqv", "erase", "error", _
         "event", "exit", "false", "for", "friend", "function", "get", "global", "gosub", "goto", "if", "imp", _
         "implements", "in", "integer", "is", "len", "lenb", "let", "like", "long", "longlong", "longptr", _
         "loop", "lset", "me", "mod", "new", "next", "not", "nothing", "on", "option", "optional", "or", _
         "paramarray", "preserve", "private", "public", "raiseevent", "redim", "rem", "resume", _
         "return", "rset", "select", "set", "single", "static", "stop", "string", "sub", "synclock", _
         "then", "to", "true", "type", "typeof", "until", "variant", "wend", "while", "with", "withevents", "xor"
      IsKeyword = True
  End Select
End Function

'Tells whether a lower-case word is one of VB6's reserved words that is not a keyword of IsKeyword: a statement
'or keyword of the language (Open, Print, Close, DefInt, Empty). VB6 refuses them as names (measured
'2026-12-16), so a program cannot name anything of its own so (the library may: its Console has a Close). The
'language's functions VB6 refuses as names (Abs, CLng, UBound) are not among them: a program's own Function or
'Sub may have their names (the checks keep other names off every function's name); the methods of objects
'(Circle, PSet, Scale) neither (owner, 2026-12-16).
Public Function IsReservedWord(ByVal Folded As String) As Boolean
  Select Case Folded
    Case "addressof", "any", "attribute", "cdecl", "close", "decimal", "defbool", "defbyte", "defcur", "defdate", _
         "defdbl", "defdec", "defint", "deflng", "defobj", "defsng", "defstr", "defvar", "empty", "input", "lock", _
         "null", "open", "print", "put", "seek", "shared", "spc", "tab", "unlock", "write"
      IsReservedWord = True
  End Select
End Function

'Tells whether a lower-case word is the name of a procedure of VB6's library (VBA's modules Conversion,
'DateTime, FileSystem, Financial, Information, Interaction, Math and Strings, read from VB6's type library in
'msvbvm60.dll, 2026-12-12), a constant of its module Constants, or one of its statements Close, Load and
'Unload. A name UBE does not find is
'reported with this as not supported yet, instead of as unknown; one UBE has is found before it is asked.
Public Function IsVB6LibraryName(ByVal Folded As String) As Boolean
  Select Case Folded
    Case "hex", "oct", "str", "val", "cstr", "cbyte", "cbool", "ccur", "cdate", "cvdate", "cint", "clng", "csng", _
         "cdbl", "cvar", "cverr", "error", "fix", "int", "cdec", "date", "dateserial", "datevalue", "day", "hour", _
         "minute", "month", "now", "second", "time", "timer", "timeserial", "timevalue", "weekday", "year", _
         "dateadd", "datediff", "datepart", "calendar", "chdir", "chdrive", "eof", "fileattr", "filecopy", _
         "filedatetime", "filelen", "getattr", "kill", "loc", "lof", "mkdir", "reset", "rmdir", "seek", "setattr", _
         "curdir", "freefile", "dir", "sln", "syd", "ddb", "ipmt", "ppmt", "pmt", "pv", "fv", "nper", "rate", "irr", _
         "mirr", "npv", "erl", "err", "imestatus", "isarray", "isdate", "isempty", "iserror", "ismissing", "isnull", _
         "isnumeric", "isobject", "typename", "vartype", "qbcolor", "rgb", "appactivate", "beep", "createobject", _
         "doevents", "getobject", "inputbox", "msgbox", "sendkeys", "shell", "partition", "choose", "environ", _
         "switch", "command", "iif", "getsetting", "savesetting", "deletesetting", "getallsettings", "callbyname", _
         "abs", "atn", "cos", "exp", "log", "randomize", "rnd", "sin", "sqr", "tan", "sgn", "round", "asc", "chr", _
         "lcase", "mid", "midb", "instr", "instrb", "left", "leftb", "ltrim", "rightb", "right", "rtrim", "space", _
         "strconv", "string", "trim", "ucase", "strcomp", "format", "len", "lenb", "ascb", "chrb", "ascw", "chrw", _
         "formatdatetime", "formatnumber", "formatpercent", "formatcurrency", "weekdayname", "monthname", "replace", _
         "strreverse", "join", "filter", "instrrev", "split", "array", "inputb", "input", "width", "varptr", "strptr", _
         "objptr", "close", "load", "unload", "vbobjecterror", "vbnullstring", "vbnullchar", "vbcrlf", "vbnewline", _
         "vbcr", "vblf", "vbback", "vbformfeed", "vbtab", "vbverticaltab"
      IsVB6LibraryName = True
  End Select
End Function

'Tells whether a lower-case word is the name of one of the language's own procedures: VB6's (IsVB6LibraryName,
'without its constants vbCrLf and the like) or UBE's built-ins (LBound, UBound, the Peeks and Pokes, AscA, ChrA,
'CLng128, CLngLng, WasError, LastDllError). Only a Function or Sub may have such a name (owner, 2026-12-16:
'"I don't want variables or constants or others to use the same name as a function.").
Public Function IsLanguageFunction(ByVal Folded As String) As Boolean
  Select Case Folded
    Case "lbound", "ubound", "asca", "chra", "clng128", "clnglng", "waserror", "lastdllerror", "peekbyte", _
         "peekinteger", "peeklong", "peeklonglong", "peeklongptr", "pokebyte", "pokeinteger", "pokelong", _
         "pokelonglong", "pokelongptr"
      IsLanguageFunction = True
    Case Else
      If (Left$(Folded, 2) <> "vb") Then IsLanguageFunction = IsVB6LibraryName(Folded)
  End Select
End Function

'Returns a code point written as U+XXXX (at least four hex digits).
Public Function CodePointName(ByVal Code As Long) As String
  Dim Digits As String

  Digits = Hex$(Code)
  If (Len(Digits) < 4) Then Digits = (String$((4 - Len(Digits)), "0") & Digits)
  CodePointName = "U+" & Digits
End Function

'Tells whether a code point is invisible or a special space. Such characters are never accepted anywhere in
'UBE source (LANGUAGE.md, "Names and source text"); tab, LF and CR are the only control characters allowed.
Public Function IsInvisible(ByVal Code As Long) As Boolean
  Select Case Code
    Case 9&, 10&, 13&
      IsInvisible = False
    Case 0& To 31&, &H7F& To &HA0&, &HAD&, &H34F&, &H61C&, &H115F&, &H1160&, &H17B4&, &H17B5&, &H180B& To &H180F&, _
         &H2000& To &H200F&, &H2028& To &H202F&, &H205F& To &H206F&, &H3000&, &H3164&, &HFE00& To &HFE0F&, &HFEFF&, _
         &HFFA0&, &HFFF0& To &HFFFB&, &H1D173& To &H1D17A&, &HE0000& To &HE0FFF&
      IsInvisible = True
  End Select
End Function
