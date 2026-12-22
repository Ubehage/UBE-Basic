Attribute VB_Name = "Strings"
'VB6's strings (VBA.Strings), as UBE library code. A String is the address of its characters (UTF-16, with a
'0 after the last), or 0 for the null String (vbNullString, never set); the LongLong just before the characters is
'their number. An empty text ("", and every empty String an operation makes, as VB6's) is the program's one empty
'text, StrPtr("") (the compiler's @ube.emptytext: its length 0, then a 0), which is never copied or freed (T45
'item 8, 0.0.287): a copy of a String of length 0 is that one. The
'compiler calls the Private procedures here for every String: a value stored is a new copy (StringCopy), a
'value replaced or a procedure's local String at its end is freed (StringFree). Memory is asked for, given
'back, copied and compared through the module Platform (std-lib\win-lib on Windows), so nothing here is tied
'to one system.
Option Explicit

'A whole number of any size for StringReadFloat: Limbs(0) holds its lowest 16 bits; Count limbs are used (0
'for zero). Failed: a ReDim of its limbs failed without memory (StringBigSet, StringBigCopy, StringBigReserve),
'so its value is wrong; it stays set, and what is worked out from it is thrown away (error 7, T38).
Private Type StringBig
  Limbs() As Long
  Count As Long
  Failed As Boolean
End Type

'A text form for a text comparison (StringTextMake): Units its characters (a String, StringMake); Places a block
'(PlatformAllocate) of Count LongLongs, the form's index (0 is the first) of the first letter of each ligature spelled
'out, in their order (0 and 0 when there is none, or when the places were not asked for).
Private Type StringTextForm
  Units As LongPtr
  Places As LongPtr
  Count As LongLong
End Type

'Blocks of short Strings given back, kept to be used again (a block from the system costs more than the work
'of most String routines): for each length below REUSE_LENGTHS up to REUSE_DEPTH blocks, FreeBlocks(Length *
'REUSE_DEPTH + n) for n below FreeCounts(Length). A block is never smaller than its length says (a String is
'only ever shortened in place), so it serves that length again. At most about 150 KB is kept. Each thread keeps its
'own (PerThread, T43), so no lock is needed; ThreadEnded gives them back as a thread ends.
Private Const REUSE_LENGTHS As Long = 64
Private Const REUSE_DEPTH As Long = 32
Private PerThread FreeBlocks(0 To 2047) As LongPtr
Private PerThread FreeCounts(0 To 63) As Long

'Blocks of longer Strings given back (REUSE_LENGTHS to below STEP_LIMIT characters), kept by steps of
'STEP_CHARACTERS: a String of Length characters is in step Length \ STEP_CHARACTERS, and its block is made with
'room for the longest String of its step (StepBlock), so a kept block serves every length of its step, and one
'shortened in place a lower step. Up to STEP_DEPTH blocks a step, StepBlocks(Step * STEP_DEPTH + n) for n below
'StepCounts(Step); at most about 270 KB is kept. Without them a String grown a character at a time asked the
'system for each new length (measured 2026-12-14).
Private Const STEP_CHARACTERS As Long = 64
Private Const STEP_LIMIT As Long = 2048
Private Const STEP_DEPTH As Long = 4
Private PerThread StepBlocks(0 To 127) As LongPtr
Private PerThread StepCounts(0 To 31) As Long

'Powers of ten for StringFloatDigitsFast: 10^Scale is (FloatPowerHigh + FloatPowerLow) * 2^FloatPowerShift at
'index Scale + 330, for Scale from -330 to 345, made once at the first use (StringFloatPowersMake) and never
'changed after; each thread makes its own (PerThread, T43: no lock; about 14 KB).
Private PerThread FloatPowersReady As Boolean
Private PerThread FloatPowerHigh(0 To 675) As Double
Private PerThread FloatPowerLow(0 To 675) As Double
Private PerThread FloatPowerShift(0 To 675) As Long

'Returns a new copy of a String (the null String stays 0, the empty text stays itself). Without memory for it:
'error 7 (Out of memory).
Private Function StringCopy(ByVal Text As LongPtr) As LongPtr
  Dim Length As LongLong
  Dim Block As LongPtr

  If (Text = 0) Then Exit Function
  Length = PeekLongLong(Text - 8)
  If (Length = 0) Then
    StringCopy = StrPtr("")
    Exit Function
  End If
  Block = StringBlock(Length)
  If (Block = 0) Then Err.Raise 7
  PokeLongLong Block, Length
  Call PlatformCopy((Block + 8), Text, ((Length * 2) + 2))
  StringCopy = (Block + 8)
End Function

'Gives back the memory of a String made by StringCopy or StringMake (0, the null String, and any text of length 0
'are nothing to free: no String of length 0 is on the heap, the shared empty text stands for them all; T45
'item 8): one below STEP_LIMIT characters is kept for StringBlock.
Private Sub StringFree(ByVal Text As LongPtr)
  Dim Length As LongLong
  Dim Count As Long
  Dim Place As Long

  If (Text = 0) Then Exit Sub
  Length = PeekLongLong(Text - 8)
  If (Length = 0) Then Exit Sub
  If (Length < REUSE_LENGTHS) Then
    Count = FreeCounts(Length)
    If (Count < REUSE_DEPTH) Then
      FreeBlocks(((Length * REUSE_DEPTH) + Count)) = (Text - 8)
      FreeCounts(Length) = (Count + 1)
      Exit Sub
    End If
  ElseIf (Length < STEP_LIMIT) Then
    Place = (Length \ STEP_CHARACTERS)
    Count = StepCounts(Place)
    If (Count < STEP_DEPTH) Then
      StepBlocks(((Place * STEP_DEPTH) + Count)) = (Text - 8)
      StepCounts(Place) = (Count + 1)
      Exit Sub
    End If
  End If
  Call PlatformFree(Text - 8)
End Sub

'Gives the blocks this thread keeps (FreeBlocks, StepBlocks) back to the system as the thread ends (T43: the
'compiler calls a library module's ThreadEnded then, Strings' last, after every String the thread held is freed).
Private Sub ThreadEnded()
  Dim Length As Long
  Dim Place As Long
  Dim Index As Long

  For Length = 0 To (REUSE_LENGTHS - 1)
    For Index = 0 To (FreeCounts(Length) - 1)
      Call PlatformFree(FreeBlocks(((Length * REUSE_DEPTH) + Index)))
    Next Index
    FreeCounts(Length) = 0
  Next Length
  For Place = 0 To ((STEP_LIMIT \ STEP_CHARACTERS) - 1)
    For Index = 0 To (StepCounts(Place) - 1)
      Call PlatformFree(StepBlocks(((Place * STEP_DEPTH) + Index)))
    Next Index
    StepCounts(Place) = 0
  Next Place
End Sub

'Returns a block for a String of Length characters (with its length in front and the 0 after them): one kept
'by StringFree, else a new one from the system; 0 when there is no memory for it.
Private Function StringBlock(ByVal Length As LongLong) As LongPtr
  Dim Count As Long

  If (Length < REUSE_LENGTHS) Then
    Count = FreeCounts(Length)
    If (Count > 0) Then
      Count = (Count - 1)
      FreeCounts(Length) = Count
      StringBlock = FreeBlocks(((Length * REUSE_DEPTH) + Count))
      Exit Function
    End If
  ElseIf (Length < STEP_LIMIT) Then
    StringBlock = StepBlock(Length \ STEP_CHARACTERS)
    Exit Function
  End If
  StringBlock = PlatformAllocate(((Length * 2) + 10))
End Function

'Returns a block for a String of a step (StringBlock): one kept by StringFree, else a new one from the system
'with room for the step's longest String; 0 when there is no memory for it.
Private Function StepBlock(ByVal Place As Long) As LongPtr
  Dim Count As Long

  Count = StepCounts(Place)
  If (Count > 0) Then
    Count = (Count - 1)
    StepCounts(Place) = Count
    StepBlock = StepBlocks(((Place * STEP_DEPTH) + Count))
    Exit Function
  End If
  StepBlock = PlatformAllocate((((((Place + 1) * STEP_CHARACTERS) - 1) * 2) + 10))
End Function

'Returns the number of characters of a String (VB6: Len).
Private Function StringLength(ByVal Text As LongPtr) As LongLong
  If (Text = 0) Then Exit Function
  StringLength = PeekLongLong(Text - 8)
End Function

'Returns a new String of Length characters, still to be filled in (its 0 at the end is written); for 0 the shared
'empty text (no String of length 0 is on the heap, StringFree; T45 item 8). 0 without memory for it: the routine
'the compiler called raises error 7 then (an error raised here would only end the caller's statement, not the
'caller). A length whose bytes would not fit a LongLong is no memory there is.
Private Function StringMake(ByVal Length As LongLong) As LongPtr
  Dim Block As LongPtr

  If (Length = 0) Then
    StringMake = StrPtr("")
    Exit Function
  End If
  If (Length > 4611686018427387000) Then Exit Function
  Block = StringBlock(Length)
  If (Block = 0) Then Exit Function
  PokeLongLong Block, Length
  PokeInteger (Block + 8 + (Length * 2)), 0
  StringMake = (Block + 8)
End Function

'Returns a new String with a copy of the UTF-16 text at Address, up to its first 0: the value of a Declare that
'gives a String (the owner's choice, 2026-12-18; VB6 takes an ANSI BSTR). 0, or a 0 first, gives "". The memory
'at Address stays the DLL's. Without memory: error 7.
Private Function StringFromUnits(ByVal Address As LongPtr) As LongPtr
  Dim Failed As Boolean

  StringFromUnits = StringUnitsCopy(Address, Failed)
  If Failed Then Err.Raise 7
End Function

'After a call of a DLL that got a String (0.0.288; modEmit @ube.merge.text, for a ByRef String, a ByVal String
'variable, element or member, and the Strings in records and arrays): returns a new String for the place the DLL's
'change goes into. Length < 0: the DLL pointed its slot at other text (Address; 0 for none): a copy of the UTF-16 text
'there, up to its first 0 (0 gives the null String). Length >= 0: the DLL changed the characters of the call's copy in
'place (Address, Length characters): a copy of them all (as VB6 copies a ByRef String back). @ube.merge.text puts it
'in the place; the String the place held waits until every argument is merged. Without memory: error 7 (the place
'keeps its String).
Private Function StringTakeUnits(ByVal Address As LongPtr, ByVal Length As LongLong) As LongPtr
  Dim Text As LongPtr
  Dim Failed As Boolean

  If (Length < 0) Then
    StringTakeUnits = StringUnitsCopy(Address, Failed)
    If Failed Then Err.Raise 7
    Exit Function
  End If
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, Address, (Length * 2))
  StringTakeUnits = Text
End Function

'Does the work of StringFromUnits: returns a new String with the UTF-16 text at Address up to its first 0 (0 gives
'0, the null String; a 0 first the empty text). Without memory: 0, with Failed set.
Private Function StringUnitsCopy(ByVal Address As LongPtr, ByRef Failed As Boolean) As LongPtr
  Dim Length As LongLong
  Dim Text As LongPtr

  If (Address = 0) Then Exit Function
  Do Until (PeekInteger(Address + (Length * 2)) = 0)
    Length = (Length + 1)
  Loop
  If (Length = 0) Then
    StringUnitsCopy = StrPtr("")
    Exit Function
  End If
  Text = StringMake(Length)
  If (Text = 0) Then
    Failed = True
    Exit Function
  End If
  Call PlatformCopy(Text, Address, (Length * 2))
  StringUnitsCopy = Text
End Function

'Returns a new String of two joined (VB6: First & Other; two empty ones give the empty text, also two null ones,
'as VB6's).
Private Function StringJoin(ByVal First As LongPtr, ByVal Other As LongPtr) As LongPtr
  Dim FirstLength As LongLong
  Dim SecondLength As LongLong
  Dim Text As LongPtr

  FirstLength = StringLength(First)
  SecondLength = StringLength(Other)
  If ((FirstLength + SecondLength) = 0) Then
    StringJoin = StrPtr("")
    Exit Function
  End If
  Text = StringMake(FirstLength + SecondLength)
  If (Text = 0) Then Err.Raise 7
  If (FirstLength > 0) Then Call PlatformCopy(Text, First, (FirstLength * 2))
  If (SecondLength > 0) Then Call PlatformCopy((Text + (FirstLength * 2)), Other, (SecondLength * 2))
  StringJoin = Text
End Function

'Returns a whole number as a new String in decimal, with a minus sign when it is negative (VB6: & and CStr).
Private Function StringFromWhole(ByVal Number As LongLong) As LongPtr
  Dim Digits(0 To 19) As Integer
  Dim Units(0 To 20) As Integer
  Dim Count As Long
  Dim Rest As LongLong
  Dim Length As LongLong
  Dim Text As LongPtr
  Dim Index As Long

  'The remainder keeps the sign of Number, so the smallest LongLong needs no negation.
  Rest = Number
  Do
    Digits(Count) = (48 + Abs(Rest Mod 10))
    Rest = (Rest \ 10)
    Count = (Count + 1)
  Loop While (Rest <> 0)
  Length = Count
  If (Number < 0) Then Length = (Length + 1)
  'The characters in their order (the digits came last first), then copied at once.
  If (Number < 0) Then Units(0) = 45
  For Index = 0 To (Count - 1)
    Units(Length - 1 - Index) = Digits(Index)
  Next Index
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Units(0)), (Length * 2))
  StringFromWhole = Text
End Function

'Returns a Long128 as a new String in decimal, with a minus sign when it is negative (& and CStr of one). One
'that fits a LongLong is StringFromWhole's; a larger one is cut into parts of 18 digits by two divisions at
'most, and each part is written as a LongLong (with its zeros inside the number).
Private Function StringFromLong128(ByVal Number As Long128) As LongPtr
  Dim Digits(0 To 39) As Integer
  Dim Units(0 To 40) As Integer
  Dim Count As Long
  Dim Rest As Long128
  Dim Part As LongLong
  Dim Place As Long
  Dim Length As LongLong
  Dim Text As LongPtr
  Dim Index As Long

  If ((Number >= (-9223372036854775807 - 1)) And (Number <= 9223372036854775807)) Then
    'StringFromWhole's error 7 skips only this statement: its 0 says it (it gives one digit at least).
    StringFromLong128 = StringFromWhole(Number)
    If (StringFromLong128 = 0) Then Err.Raise 7
    Exit Function
  End If
  'The remainders keep the sign of Number, so the smallest Long128 needs no negation.
  Rest = Number
  Do
    Part = (Rest Mod 1000000000000000000)
    Rest = (Rest \ 1000000000000000000)
    For Place = 1 To 18
      Digits(Count) = (48 + Abs(Part Mod 10))
      Part = (Part \ 10)
      Count = (Count + 1)
      If ((Rest = 0) And (Part = 0)) Then Exit For
    Next Place
  Loop While (Rest <> 0)
  Length = Count
  If (Number < 0) Then Length = (Length + 1)
  If (Number < 0) Then Units(0) = 45
  For Index = 0 To (Count - 1)
    Units(Length - 1 - Index) = Digits(Index)
  Next Index
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Units(0)), (Length * 2))
  StringFromLong128 = Text
End Function

'Returns a new String of Count characters (not 0) of Text from its character Start (0 is the first), which
'are there; 0 without memory for it (the caller raises error 7, as for StringMake).
Private Function StringPart(ByVal Text As LongPtr, ByVal Start As LongLong, ByVal Count As LongLong) As LongPtr
  Dim Part As LongPtr

  Part = StringMake(Count)
  If (Part = 0) Then Exit Function
  Call PlatformCopy(Part, (Text + (Start * 2)), (Count * 2))
  StringPart = Part
End Function

'Returns the characters of Text from Start (1 is the first) on, at most Length of them (VB6: Mid$; the
'compiler passes the largest LongLong when the length is left out). A start below 1 or a length below 0 is
'error 5 (VB6); a start past the end gives "". Without memory: error 7.
Private Function StringMid(ByVal Text As LongPtr, ByVal Start As LongLong, ByVal Length As LongLong) As LongPtr
  Dim Total As LongLong
  Dim Rest As LongLong

  If ((Start < 1) Or (Length < 0)) Then Err.Raise 5
  Total = StringLength(Text)
  If (Start > Total) Then Length = 0
  Rest = ((Total - Start) + 1)
  If (Length > Rest) Then Length = Rest
  If (Length <= 0) Then
    StringMid = StrPtr("")
    Exit Function
  End If
  StringMid = StringPart(Text, (Start - 1), Length)
  If (StringMid = 0) Then Err.Raise 7
End Function

'Returns the first Count characters of Text, or all of it when it has fewer (VB6: Left$). A count below 0 is
'error 5 (VB6). Without memory: error 7.
Private Function StringLeft(ByVal Text As LongPtr, ByVal Count As LongLong) As LongPtr
  Dim Total As LongLong

  If (Count < 0) Then Err.Raise 5
  Total = StringLength(Text)
  If (Count > Total) Then Count = Total
  If (Count = 0) Then
    StringLeft = StrPtr("")
    Exit Function
  End If
  StringLeft = StringPart(Text, 0, Count)
  If (StringLeft = 0) Then Err.Raise 7
End Function

'Returns the last Count characters of Text, or all of it when it has fewer (VB6: Right$). A count below 0 is
'error 5 (VB6). Without memory: error 7.
Private Function StringRight(ByVal Text As LongPtr, ByVal Count As LongLong) As LongPtr
  Dim Total As LongLong

  If (Count < 0) Then Err.Raise 5
  Total = StringLength(Text)
  If (Count > Total) Then Count = Total
  If (Count = 0) Then
    StringRight = StrPtr("")
    Exit Function
  End If
  StringRight = StringPart(Text, (Total - Count), Count)
  If (StringRight = 0) Then Err.Raise 7
End Function

'Returns the code of the first character of Text, 0 to 65535 (VB6: AscW, which gives -32768 to 32767; owner,
'2026-12-09). An empty String is error 5 (VB6).
Private Function StringAscW(ByVal Text As LongPtr) As Long
  If (StringLength(Text) = 0) Then Err.Raise 5
  StringAscW = (PeekInteger(Text) And 65535)
End Function

'Returns the code of the character at Start (1 is the first) of Text, 0 to 65535, without making a String of
'it: the compiler calls it for AscW(Mid$(Text, Start)) and AscW(Mid$(Text, Start, N)) with N a number of 1 or
'more. A start below 1 or past the end is error 5, as Mid$ and AscW give then (VB6).
Private Function StringAscWAt(ByVal Text As LongPtr, ByVal Start As LongLong) As Long
  If ((Start < 1) Or (Start > StringLength(Text))) Then Err.Raise 5
  StringAscWAt = (PeekInteger(Text + ((Start - 1) * 2)) And 65535)
End Function

'Returns a String of the one character whose code is Code (VB6: ChrW$): -32768 to 65535, where -1 is the
'same as 65535; anything else is error 5 (VB6). Without memory: error 7.
Private Function StringChrW(ByVal Code As LongLong) As LongPtr
  Dim Unit As Integer
  Dim Text As LongPtr

  If ((Code < -32768) Or (Code > 65535)) Then Err.Raise 5
  If (Code > 32767) Then Code = (Code - 65536)
  Unit = Code
  Text = StringMake(1)
  If (Text = 0) Then Err.Raise 7
  PokeInteger Text, Unit
  StringChrW = Text
End Function

'Returns a String of the one Unicode character whose code is Code, 0 to 65535, the same on every PC (Chr$;
'owner, 2026-12-13: "I choose Unicode."; VB6 reads 128 to 255 through the PC's code page). Anything else is
'error 5 (VB6 for -1 and 256). Without memory: error 7.
Private Function StringChr(ByVal Code As LongLong) As LongPtr
  If ((Code < 0) Or (Code > 65535)) Then Err.Raise 5
  'StringChrW's error 7 skips only this statement: its 0 says it (its 5 cannot happen here).
  StringChr = StringChrW(Code)
  If (StringChr = 0) Then Err.Raise 7
End Function

'Returns a String of the character that the byte Code, 0 to 255, is in Windows-1252 (ChrA$, UBE's own: VB6's
'Chr on a Western PC; owner, 2026-12-13: "Then let's make ChrA for classic 0-255 ASCII." and "Always
'Windows-1252"): 128 is the euro sign on every PC. Anything outside 0 to 255 is error 5. Without memory:
'error 7.
Private Function StringChrA(ByVal Code As LongLong) As LongPtr
  If ((Code < 0) Or (Code > 255)) Then Err.Raise 5
  'StringChrW's error 7 skips only this statement: its 0 says it (its 5 cannot happen here).
  StringChrA = StringChrW(StringAnsiUnit(Code))
  If (StringChrA = 0) Then Err.Raise 7
End Function

'Returns the byte, 0 to 255, that the first character of Text is in Windows-1252 (AscA, UBE's own: VB6's Asc
'on a Western PC; owner, 2026-12-13): the closest character where 1252 has no such one, as VB6 ("a" for
'U+0101), else 63, "?" (StringAnsiByte). An empty String is error 5 (VB6).
Private Function StringAscA(ByVal Text As LongPtr) As Long
  If (StringLength(Text) = 0) Then Err.Raise 5
  StringAscA = StringAnsiByte(StringUnitAt(Text, 0))
End Function

'Returns the byte, 0 to 255, that the UTF-16 unit Code is in Windows-1252, the table of ascii-code.com and of
'Western PCs (AscA; owner, 2026-12-13: "Always Windows-1252"), or 63 ("?") when it has none. Characters
'1252 does not have take the closest one, as VB6's Asc does (U+0101 is "a"). Generated from VB6's Asc of
'all 65536 units on a PC with code page 1252 (measured 2026-12-13).
Private Function StringAnsiByte(ByVal Code As Long) As Long
  Select Case Code
    Case 0 To 127, 129, 141, 143, 144, 157, 160 To 255
      StringAnsiByte = Code
    Case 8192 To 8198, 8200 To 8202, 12288
      StringAnsiByte = 32
    Case 451, 65281
      StringAnsiByte = 33
    Case 698, 782, 8223, 8243, 8246, 65282
      StringAnsiByte = 34
    Case 65283
      StringAnsiByte = 35
    Case 65284
      StringAnsiByte = 36
    Case 1642, 65285
      StringAnsiByte = 37
    Case 65286
      StringAnsiByte = 38
    Case 697, 700, 712, 8219, 8242, 65287
      StringAnsiByte = 39
    Case 8992, 65288
      StringAnsiByte = 40
    Case 8993, 65289
      StringAnsiByte = 41
    Case 8727, 65290
      StringAnsiByte = 42
    Case 9484, 9488, 9492, 9496, 9500, 9532, 9554 To 9565, 9578 To 9580, 65291
      StringAnsiByte = 43
    Case 65292
      StringAnsiByte = 44
    Case 8208 To 8210, 8213, 8722, 9472, 9516, 9524, 9552, 9572 To 9577, 65293
      StringAnsiByte = 45
    Case 65294
      StringAnsiByte = 46
    Case 8260, 8725, 65295
      StringAnsiByte = 47
    Case 8320, 65296
      StringAnsiByte = 48
    Case 8321, 65297
      StringAnsiByte = 49
    Case 8322, 65298
      StringAnsiByte = 50
    Case 8323, 65299
      StringAnsiByte = 51
    Case 8308, 8324, 65300
      StringAnsiByte = 52
    Case 8309, 8325, 65301
      StringAnsiByte = 53
    Case 8310, 8326, 65302
      StringAnsiByte = 54
    Case 8311, 8327, 65303
      StringAnsiByte = 55
    Case 8312, 8328, 8734, 65304
      StringAnsiByte = 56
    Case 8329, 65305
      StringAnsiByte = 57
    Case 1417, 8758, 65306
      StringAnsiByte = 58
    Case 894, 65307
      StringAnsiByte = 59
    Case 9001, 12296, 65308
      StringAnsiByte = 60
    Case 8215, 8801, 8804, 8805, 65309
      StringAnsiByte = 61
    Case 9002, 12297, 65310
      StringAnsiByte = 62
    Case 65312
      StringAnsiByte = 64
    Case 256, 258, 260, 461, 478, 65313
      StringAnsiByte = 65
    Case 8492, 65314
      StringAnsiByte = 66
    Case 262, 264, 266, 268, 8450, 8493, 65315
      StringAnsiByte = 67
    Case 270, 65316
      StringAnsiByte = 68
    Case 274, 276, 278, 280, 282, 8455, 8496, 65317
      StringAnsiByte = 69
    Case 934, 8497, 65318
      StringAnsiByte = 70
    Case 284, 286, 288, 290, 484, 486, 915, 65319
      StringAnsiByte = 71
    Case 292, 294, 8459 To 8461, 65320
      StringAnsiByte = 72
    Case 296, 298, 300, 302, 304, 407, 463, 8464, 8465, 65321
      StringAnsiByte = 73
    Case 308, 65322
      StringAnsiByte = 74
    Case 310, 488, 8490, 65323
      StringAnsiByte = 75
    Case 313, 315, 317, 321, 8466, 65324
      StringAnsiByte = 76
    Case 8499, 65325
      StringAnsiByte = 77
    Case 323, 325, 327, 8469, 65326
      StringAnsiByte = 78
    Case 332, 334, 336, 415, 416, 465, 490, 492, 937, 65327
      StringAnsiByte = 79
    Case 8359, 8472, 8473, 65328
      StringAnsiByte = 80
    Case 8474, 65329
      StringAnsiByte = 81
    Case 340, 342, 344, 8475 To 8477, 65330
      StringAnsiByte = 82
    Case 346, 348, 350, 931, 65331
      StringAnsiByte = 83
    Case 354, 356, 358, 430, 920, 65332
      StringAnsiByte = 84
    Case 360, 362, 364, 366, 368, 370, 431, 467, 469, 471, 473, 475, 65333
      StringAnsiByte = 85
    Case 65334
      StringAnsiByte = 86
    Case 372, 65335
      StringAnsiByte = 87
    Case 65336
      StringAnsiByte = 88
    Case 374, 65337
      StringAnsiByte = 89
    Case 377, 379, 8484, 8488, 65338
      StringAnsiByte = 90
    Case 12314, 65339
      StringAnsiByte = 91
    Case 8726, 65340
      StringAnsiByte = 92
    Case 12315, 65341
      StringAnsiByte = 93
    Case 708, 770, 8963, 65342
      StringAnsiByte = 94
    Case 717, 817, 818, 9604, 65343
      StringAnsiByte = 95
    Case 715, 768, 8245, 65344
      StringAnsiByte = 96
    Case 257, 259, 261, 462, 479, 945, 65345
      StringAnsiByte = 97
    Case 384, 65346
      StringAnsiByte = 98
    Case 263, 265, 267, 269, 65347
      StringAnsiByte = 99
    Case 271, 273, 948, 65348
      StringAnsiByte = 100
    Case 275, 277, 279, 281, 283, 949, 8494, 8495, 65349
      StringAnsiByte = 101
    Case 966, 65350
      StringAnsiByte = 102
    Case 285, 287, 289, 291, 485, 487, 609, 8458, 65351
      StringAnsiByte = 103
    Case 293, 295, 1211, 8462, 65352
      StringAnsiByte = 104
    Case 297, 299, 301, 303, 305, 464, 65353
      StringAnsiByte = 105
    Case 309, 496, 65354
      StringAnsiByte = 106
    Case 311, 489, 65355
      StringAnsiByte = 107
    Case 314, 316, 318, 322, 410, 8467, 65356
      StringAnsiByte = 108
    Case 65357
      StringAnsiByte = 109
    Case 324, 326, 328, 8319, 8745, 65358
      StringAnsiByte = 110
    Case 333, 335, 337, 417, 466, 491, 493, 8500, 65359
      StringAnsiByte = 111
    Case 960, 65360
      StringAnsiByte = 112
    Case 65361
      StringAnsiByte = 113
    Case 341, 343, 345, 65362
      StringAnsiByte = 114
    Case 347, 349, 351, 963, 65363
      StringAnsiByte = 115
    Case 355, 357, 359, 427, 964, 65364
      StringAnsiByte = 116
    Case 361, 363, 365, 367, 369, 371, 432, 468, 470, 472, 474, 476, 65365
      StringAnsiByte = 117
    Case 8730, 65366
      StringAnsiByte = 118
    Case 373, 65367
      StringAnsiByte = 119
    Case 65368
      StringAnsiByte = 120
    Case 375, 65369
      StringAnsiByte = 121
    Case 378, 380, 438, 65370
      StringAnsiByte = 122
    Case 65371
      StringAnsiByte = 123
    Case 448, 8739, 10072, 65372
      StringAnsiByte = 124
    Case 65373
      StringAnsiByte = 125
    Case 771, 8764, 65374
      StringAnsiByte = 126
    Case 8364
      StringAnsiByte = 128
    Case 8218
      StringAnsiByte = 130
    Case 401, 402
      StringAnsiByte = 131
    Case 8222
      StringAnsiByte = 132
    Case 8230
      StringAnsiByte = 133
    Case 8224
      StringAnsiByte = 134
    Case 8225
      StringAnsiByte = 135
    Case 710
      StringAnsiByte = 136
    Case 8240
      StringAnsiByte = 137
    Case 352
      StringAnsiByte = 138
    Case 8249
      StringAnsiByte = 139
    Case 338
      StringAnsiByte = 140
    Case 381
      StringAnsiByte = 142
    Case 8216
      StringAnsiByte = 145
    Case 8217
      StringAnsiByte = 146
    Case 8220
      StringAnsiByte = 147
    Case 8221
      StringAnsiByte = 148
    Case 8226
      StringAnsiByte = 149
    Case 8211
      StringAnsiByte = 150
    Case 8212
      StringAnsiByte = 151
    Case 732, 8776
      StringAnsiByte = 152
    Case 8482
      StringAnsiByte = 153
    Case 353
      StringAnsiByte = 154
    Case 8250
      StringAnsiByte = 155
    Case 339
      StringAnsiByte = 156
    Case 382
      StringAnsiByte = 158
    Case 376
      StringAnsiByte = 159
    Case 8199, 8239
      StringAnsiByte = 160
    Case 8353
      StringAnsiByte = 162
    Case 8356
      StringAnsiByte = 163
    Case 9788
      StringAnsiByte = 164
    Case 8962, 9474, 9508, 9553, 9566 To 9571, 9608, 9612, 9616 To 9619, 9632
      StringAnsiByte = 166
    Case 776
      StringAnsiByte = 168
    Case 8810, 12298
      StringAnsiByte = 171
    Case 8976
      StringAnsiByte = 172
    Case 713, 772, 773, 9600
      StringAnsiByte = 175
    Case 730, 778, 8304, 8728
      StringAnsiByte = 176
    Case 8723
      StringAnsiByte = 177
    Case 714, 769
      StringAnsiByte = 180
    Case 956
      StringAnsiByte = 181
    Case 8228, 8729, 8901, 12539
      StringAnsiByte = 183
    Case 807
      StringAnsiByte = 184
    Case 8811, 12299
      StringAnsiByte = 187
    Case 8491
      StringAnsiByte = 197
    Case 272, 393
      StringAnsiByte = 208
    Case 8709
      StringAnsiByte = 216
    Case 946
      StringAnsiByte = 223
    Case Else
      StringAnsiByte = 63
  End Select
End Function

'Returns the UTF-16 unit of the byte Code, 0 to 255, in Windows-1252 (ChrA): 128 to 159 hold the euro sign,
'quotes, dashes and a few letters; the other bytes are the Unicode characters of the same code (VB6's Chr on
'a PC with code page 1252, measured 2026-12-13).
Private Function StringAnsiUnit(ByVal Code As Long) As Long
  Select Case Code
    Case 128
      StringAnsiUnit = 8364
    Case 130
      StringAnsiUnit = 8218
    Case 131
      StringAnsiUnit = 402
    Case 132
      StringAnsiUnit = 8222
    Case 133
      StringAnsiUnit = 8230
    Case 134
      StringAnsiUnit = 8224
    Case 135
      StringAnsiUnit = 8225
    Case 136
      StringAnsiUnit = 710
    Case 137
      StringAnsiUnit = 8240
    Case 138
      StringAnsiUnit = 352
    Case 139
      StringAnsiUnit = 8249
    Case 140
      StringAnsiUnit = 338
    Case 142
      StringAnsiUnit = 381
    Case 145
      StringAnsiUnit = 8216
    Case 146
      StringAnsiUnit = 8217
    Case 147
      StringAnsiUnit = 8220
    Case 148
      StringAnsiUnit = 8221
    Case 149
      StringAnsiUnit = 8226
    Case 150
      StringAnsiUnit = 8211
    Case 151
      StringAnsiUnit = 8212
    Case 152
      StringAnsiUnit = 732
    Case 153
      StringAnsiUnit = 8482
    Case 154
      StringAnsiUnit = 353
    Case 155
      StringAnsiUnit = 8250
    Case 156
      StringAnsiUnit = 339
    Case 158
      StringAnsiUnit = 382
    Case 159
      StringAnsiUnit = 376
    Case Else
      StringAnsiUnit = Code
  End Select
End Function

'Returns a String of Count times the first character of Text (VB6: String$ with a String). A count below 0
'or an empty Text is error 5 (VB6). Without memory: error 7.
Private Function StringRepeat(ByVal Count As LongLong, ByVal Text As LongPtr) As LongPtr
  If ((Count < 0) Or (StringLength(Text) = 0)) Then Err.Raise 5
  If (Count = 0) Then
    StringRepeat = StrPtr("")
    Exit Function
  End If
  StringRepeat = StringFill(Count, PeekInteger(Text))
  If (StringRepeat = 0) Then Err.Raise 7
End Function

'Returns a String of Count times the character whose code is Code, 0 to 65535 (String$ with a number: a
'Unicode character, owner 2026-12-09; VB6 reads it through the code page). A count below 0 or a code outside
'0 to 65535 is error 5. Without memory: error 7.
Private Function StringRepeatCode(ByVal Count As LongLong, ByVal Code As LongLong) As LongPtr
  Dim Unit As Integer

  If ((Count < 0) Or (Code < 0) Or (Code > 65535)) Then Err.Raise 5
  If (Count = 0) Then
    StringRepeatCode = StrPtr("")
    Exit Function
  End If
  If (Code > 32767) Then Code = (Code - 65536)
  Unit = Code
  StringRepeatCode = StringFill(Count, Unit)
  If (StringRepeatCode = 0) Then Err.Raise 7
End Function

'Returns a new String of Count (not 0) times one UTF-16 unit, or 0 without memory for it (the caller raises
'error 7, as for StringMake).
Private Function StringFill(ByVal Count As LongLong, ByVal Unit As Integer) As LongPtr
  Dim Result As LongPtr
  Dim Done As LongLong
  Dim Chunk As LongLong

  Result = StringMake(Count)
  If (Result = 0) Then Exit Function
  PokeInteger Result, Unit
  'The characters made so far are copied after themselves, so it takes few copies.
  Done = 1
  Do While (Done < Count)
    Chunk = Done
    If (Chunk > (Count - Done)) Then Chunk = (Count - Done)
    Call PlatformCopy((Result + (Done * 2)), Result, (Chunk * 2))
    Done = (Done + Chunk)
  Loop
  StringFill = Result
End Function

'Returns Text in upper case (VB6: UCase$), unit by unit as StringUpperUnit maps it. Without memory: error 7.
Private Function StringUpperCase(ByVal Text As LongPtr) As LongPtr
  StringUpperCase = StringCaseMap(Text, True)
  If (StringUpperCase = 0) Then Err.Raise 7
End Function

'Returns Text in lower case (VB6: LCase$), unit by unit as StringLowerUnit maps it. Without memory: error 7.
Private Function StringLowerCase(ByVal Text As LongPtr) As LongPtr
  StringLowerCase = StringCaseMap(Text, False)
  If (StringLowerCase = 0) Then Err.Raise 7
End Function

'Returns a copy of Text with each UTF-16 unit in upper case (Upper) or lower case; an empty or null Text gives the
'empty text (VB6). Without memory: 0 (the caller raises error 7, as for StringMake).
Private Function StringCaseMap(ByVal Text As LongPtr, ByVal Upper As Boolean) As LongPtr
  Dim Result As LongPtr
  Dim Length As LongLong
  Dim Index As LongLong
  Dim Code As Long
  Dim Mapped As Long

  If (StringLength(Text) = 0) Then
    StringCaseMap = StrPtr("")
    Exit Function
  End If
  Result = StringMake(StringLength(Text))
  If (Result = 0) Then Exit Function
  Call PlatformCopy(Result, Text, (StringLength(Text) * 2))
  Length = StringLength(Result)
  For Index = 0 To (Length - 1)
    Code = StringUnitAt(Result, Index)
    If Upper Then Mapped = StringUpperUnit(Code) Else Mapped = StringLowerUnit(Code)
    If (Mapped <> Code) Then
      If (Mapped > 32767) Then Mapped = (Mapped - 65536)
      PokeInteger (Result + (Index * 2)), Mapped
    End If
  Next Index
  StringCaseMap = Result
End Function

'Returns the upper case of one UTF-16 unit (Code, 0 to 65535), or Code itself: the table VB6 uses on Windows
'(UCase$ of every unit, measured 2026-12-12), the same on every PC whatever its language. One unit always
'becomes one: a unit with no single upper case unit (as U+00DF, sharp s) stays.
Private Function StringUpperUnit(ByVal Code As Long) As Long
  StringUpperUnit = Code
  If (Code < 97&) Then Exit Function
  'Below 128 only a to z change (the long list below is for the rest).
  If (Code < 128&) Then
    If (Code <= 122&) Then StringUpperUnit = (Code - 32&)
    Exit Function
  End If
  Select Case Code
    Case &H61& To &H7A&
      StringUpperUnit = (Code - 32&)
    Case &HE0& To &HF6&
      StringUpperUnit = (Code - 32&)
    Case &HF8& To &HFE&
      StringUpperUnit = (Code - 32&)
    Case &HFF&
      StringUpperUnit = (Code + 121&)
    Case &H101& To &H12F&
      If (((Code - &H101&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H133& To &H137&
      If (((Code - &H133&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H13A& To &H148&
      If (((Code - &H13A&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H14B& To &H177&
      If (((Code - &H14B&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H17A& To &H17E&
      If (((Code - &H17A&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H180&
      StringUpperUnit = (Code + 195&)
    Case &H183& To &H185&
      If (((Code - &H183&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H188&
      StringUpperUnit = (Code - 1&)
    Case &H18C&
      StringUpperUnit = (Code - 1&)
    Case &H192&
      StringUpperUnit = (Code - 1&)
    Case &H195&
      StringUpperUnit = (Code + 97&)
    Case &H199&
      StringUpperUnit = (Code - 1&)
    Case &H19A&
      StringUpperUnit = (Code + 163&)
    Case &H19E&
      StringUpperUnit = (Code + 130&)
    Case &H1A1& To &H1A5&
      If (((Code - &H1A1&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1A8&
      StringUpperUnit = (Code - 1&)
    Case &H1AD&
      StringUpperUnit = (Code - 1&)
    Case &H1B0&
      StringUpperUnit = (Code - 1&)
    Case &H1B4& To &H1B6&
      If (((Code - &H1B4&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1B9&
      StringUpperUnit = (Code - 1&)
    Case &H1BD&
      StringUpperUnit = (Code - 1&)
    Case &H1BF&
      StringUpperUnit = (Code + 56&)
    Case &H1C6&
      StringUpperUnit = (Code - 2&)
    Case &H1C9&
      StringUpperUnit = (Code - 2&)
    Case &H1CC&
      StringUpperUnit = (Code - 2&)
    Case &H1CE& To &H1DC&
      If (((Code - &H1CE&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1DD&
      StringUpperUnit = (Code - 79&)
    Case &H1DF& To &H1EF&
      If (((Code - &H1DF&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1F3&
      StringUpperUnit = (Code - 2&)
    Case &H1F5&
      StringUpperUnit = (Code - 1&)
    Case &H1F9& To &H21F&
      If (((Code - &H1F9&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H223& To &H233&
      If (((Code - &H223&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H23C&
      StringUpperUnit = (Code - 1&)
    Case &H242&
      StringUpperUnit = (Code - 1&)
    Case &H247& To &H24F&
      If (((Code - &H247&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H250&
      StringUpperUnit = (Code + 10783&)
    Case &H251&
      StringUpperUnit = (Code + 10780&)
    Case &H253&
      StringUpperUnit = (Code - 210&)
    Case &H254&
      StringUpperUnit = (Code - 206&)
    Case &H256& To &H257&
      StringUpperUnit = (Code - 205&)
    Case &H259&
      StringUpperUnit = (Code - 202&)
    Case &H25B&
      StringUpperUnit = (Code - 203&)
    Case &H260&
      StringUpperUnit = (Code - 205&)
    Case &H263&
      StringUpperUnit = (Code - 207&)
    Case &H268&
      StringUpperUnit = (Code - 209&)
    Case &H269&
      StringUpperUnit = (Code - 211&)
    Case &H26B&
      StringUpperUnit = (Code + 10743&)
    Case &H26F&
      StringUpperUnit = (Code - 211&)
    Case &H271&
      StringUpperUnit = (Code + 10749&)
    Case &H272&
      StringUpperUnit = (Code - 213&)
    Case &H275&
      StringUpperUnit = (Code - 214&)
    Case &H27D&
      StringUpperUnit = (Code + 10727&)
    Case &H280&
      StringUpperUnit = (Code - 218&)
    Case &H283&
      StringUpperUnit = (Code - 218&)
    Case &H288&
      StringUpperUnit = (Code - 218&)
    Case &H289&
      StringUpperUnit = (Code - 69&)
    Case &H28A& To &H28B&
      StringUpperUnit = (Code - 217&)
    Case &H28C&
      StringUpperUnit = (Code - 71&)
    Case &H292&
      StringUpperUnit = (Code - 219&)
    Case &H371& To &H373&
      If (((Code - &H371&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H377&
      StringUpperUnit = (Code - 1&)
    Case &H37B& To &H37D&
      StringUpperUnit = (Code + 130&)
    Case &H3AC&
      StringUpperUnit = (Code - 38&)
    Case &H3AD& To &H3AF&
      StringUpperUnit = (Code - 37&)
    Case &H3B1& To &H3C1&
      StringUpperUnit = (Code - 32&)
    Case &H3C3& To &H3CB&
      StringUpperUnit = (Code - 32&)
    Case &H3CC&
      StringUpperUnit = (Code - 64&)
    Case &H3CD& To &H3CE&
      StringUpperUnit = (Code - 63&)
    Case &H3D7&
      StringUpperUnit = (Code - 8&)
    Case &H3D9& To &H3EF&
      If (((Code - &H3D9&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H3F2&
      StringUpperUnit = (Code + 7&)
    Case &H3F8&
      StringUpperUnit = (Code - 1&)
    Case &H3FB&
      StringUpperUnit = (Code - 1&)
    Case &H430& To &H44F&
      StringUpperUnit = (Code - 32&)
    Case &H450& To &H45F&
      StringUpperUnit = (Code - 80&)
    Case &H461& To &H481&
      If (((Code - &H461&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H48B& To &H4BF&
      If (((Code - &H48B&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H4C2& To &H4CE&
      If (((Code - &H4C2&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H4CF&
      StringUpperUnit = (Code - 15&)
    Case &H4D1& To &H523&
      If (((Code - &H4D1&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H561& To &H586&
      StringUpperUnit = (Code - 48&)
    Case &H1D79&
      StringUpperUnit = (Code + 35332&)
    Case &H1D7D&
      StringUpperUnit = (Code + 3814&)
    Case &H1E01& To &H1E95&
      If (((Code - &H1E01&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1EA1& To &H1EFF&
      If (((Code - &H1EA1&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H1F00& To &H1F07&
      StringUpperUnit = (Code + 8&)
    Case &H1F10& To &H1F15&
      StringUpperUnit = (Code + 8&)
    Case &H1F20& To &H1F27&
      StringUpperUnit = (Code + 8&)
    Case &H1F30& To &H1F37&
      StringUpperUnit = (Code + 8&)
    Case &H1F40& To &H1F45&
      StringUpperUnit = (Code + 8&)
    Case &H1F51& To &H1F57&
      If (((Code - &H1F51&) And 1&) = 0&) Then StringUpperUnit = (Code + 8&)
    Case &H1F60& To &H1F67&
      StringUpperUnit = (Code + 8&)
    Case &H1F70& To &H1F71&
      StringUpperUnit = (Code + 74&)
    Case &H1F72& To &H1F75&
      StringUpperUnit = (Code + 86&)
    Case &H1F76& To &H1F77&
      StringUpperUnit = (Code + 100&)
    Case &H1F78& To &H1F79&
      StringUpperUnit = (Code + 128&)
    Case &H1F7A& To &H1F7B&
      StringUpperUnit = (Code + 112&)
    Case &H1F7C& To &H1F7D&
      StringUpperUnit = (Code + 126&)
    Case &H1F80& To &H1F87&
      StringUpperUnit = (Code + 8&)
    Case &H1F90& To &H1F97&
      StringUpperUnit = (Code + 8&)
    Case &H1FA0& To &H1FA7&
      StringUpperUnit = (Code + 8&)
    Case &H1FB0& To &H1FB1&
      StringUpperUnit = (Code + 8&)
    Case &H1FB3&
      StringUpperUnit = (Code + 9&)
    Case &H1FC3&
      StringUpperUnit = (Code + 9&)
    Case &H1FD0& To &H1FD1&
      StringUpperUnit = (Code + 8&)
    Case &H1FE0& To &H1FE1&
      StringUpperUnit = (Code + 8&)
    Case &H1FE5&
      StringUpperUnit = (Code + 7&)
    Case &H1FF3&
      StringUpperUnit = (Code + 9&)
    Case &H214E&
      StringUpperUnit = (Code - 28&)
    Case &H2170& To &H217F&
      StringUpperUnit = (Code - 16&)
    Case &H2184&
      StringUpperUnit = (Code - 1&)
    Case &H24D0& To &H24E9&
      StringUpperUnit = (Code - 26&)
    Case &H2C30& To &H2C5E&
      StringUpperUnit = (Code - 48&)
    Case &H2C61&
      StringUpperUnit = (Code - 1&)
    Case &H2C65&
      StringUpperUnit = (Code - 10795&)
    Case &H2C66&
      StringUpperUnit = (Code - 10792&)
    Case &H2C68& To &H2C6C&
      If (((Code - &H2C68&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H2C73&
      StringUpperUnit = (Code - 1&)
    Case &H2C76&
      StringUpperUnit = (Code - 1&)
    Case &H2C81& To &H2CE3&
      If (((Code - &H2C81&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &H2D00& To &H2D25&
      StringUpperUnit = (Code - 7264&)
    Case &HA641& To &HA65F&
      If (((Code - &HA641&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA663& To &HA66D&
      If (((Code - &HA663&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA681& To &HA697&
      If (((Code - &HA681&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA723& To &HA72F&
      If (((Code - &HA723&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA733& To &HA76F&
      If (((Code - &HA733&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA77A& To &HA77C&
      If (((Code - &HA77A&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA77F& To &HA787&
      If (((Code - &HA77F&) And 1&) = 0&) Then StringUpperUnit = (Code - 1&)
    Case &HA78C&
      StringUpperUnit = (Code - 1&)
    Case &HFF41& To &HFF5A&
      StringUpperUnit = (Code - 32&)
  End Select
End Function

'Returns the lower case of one UTF-16 unit (Code, 0 to 65535), or Code itself: the table VB6 uses on Windows
'(LCase$ of every unit, measured 2026-12-12), the same on every PC whatever its language (U+0130, capital I
'with a dot, stays). Public for Platform: Linux's StrComp with a text comparison lowers by it too (0.0.296).
Public Function StringLowerUnit(ByVal Code As Long) As Long
  StringLowerUnit = Code
  If (Code < 65&) Then Exit Function
  'Below 128 only A to Z change (the long list below is for the rest; measured: a lower-case letter ran
  'through all of it, 2026-12-14).
  If (Code < 128&) Then
    If (Code <= 90&) Then StringLowerUnit = (Code + 32&)
    Exit Function
  End If
  Select Case Code
    Case &H41& To &H5A&
      StringLowerUnit = (Code + 32&)
    Case &HC0& To &HD6&
      StringLowerUnit = (Code + 32&)
    Case &HD8& To &HDE&
      StringLowerUnit = (Code + 32&)
    Case &H100& To &H12E&
      If (((Code - &H100&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H132& To &H136&
      If (((Code - &H132&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H139& To &H147&
      If (((Code - &H139&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H14A& To &H176&
      If (((Code - &H14A&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H178&
      StringLowerUnit = (Code - 121&)
    Case &H179& To &H17D&
      If (((Code - &H179&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H181&
      StringLowerUnit = (Code + 210&)
    Case &H182& To &H184&
      If (((Code - &H182&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H186&
      StringLowerUnit = (Code + 206&)
    Case &H187&
      StringLowerUnit = (Code + 1&)
    Case &H189& To &H18A&
      StringLowerUnit = (Code + 205&)
    Case &H18B&
      StringLowerUnit = (Code + 1&)
    Case &H18E&
      StringLowerUnit = (Code + 79&)
    Case &H18F&
      StringLowerUnit = (Code + 202&)
    Case &H190&
      StringLowerUnit = (Code + 203&)
    Case &H191&
      StringLowerUnit = (Code + 1&)
    Case &H193&
      StringLowerUnit = (Code + 205&)
    Case &H194&
      StringLowerUnit = (Code + 207&)
    Case &H196&
      StringLowerUnit = (Code + 211&)
    Case &H197&
      StringLowerUnit = (Code + 209&)
    Case &H198&
      StringLowerUnit = (Code + 1&)
    Case &H19C&
      StringLowerUnit = (Code + 211&)
    Case &H19D&
      StringLowerUnit = (Code + 213&)
    Case &H19F&
      StringLowerUnit = (Code + 214&)
    Case &H1A0& To &H1A4&
      If (((Code - &H1A0&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1A6&
      StringLowerUnit = (Code + 218&)
    Case &H1A7&
      StringLowerUnit = (Code + 1&)
    Case &H1A9&
      StringLowerUnit = (Code + 218&)
    Case &H1AC&
      StringLowerUnit = (Code + 1&)
    Case &H1AE&
      StringLowerUnit = (Code + 218&)
    Case &H1AF&
      StringLowerUnit = (Code + 1&)
    Case &H1B1& To &H1B2&
      StringLowerUnit = (Code + 217&)
    Case &H1B3& To &H1B5&
      If (((Code - &H1B3&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1B7&
      StringLowerUnit = (Code + 219&)
    Case &H1B8&
      StringLowerUnit = (Code + 1&)
    Case &H1BC&
      StringLowerUnit = (Code + 1&)
    Case &H1C4&
      StringLowerUnit = (Code + 2&)
    Case &H1C7&
      StringLowerUnit = (Code + 2&)
    Case &H1CA&
      StringLowerUnit = (Code + 2&)
    Case &H1CD& To &H1DB&
      If (((Code - &H1CD&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1DE& To &H1EE&
      If (((Code - &H1DE&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1F1&
      StringLowerUnit = (Code + 2&)
    Case &H1F4&
      StringLowerUnit = (Code + 1&)
    Case &H1F6&
      StringLowerUnit = (Code - 97&)
    Case &H1F7&
      StringLowerUnit = (Code - 56&)
    Case &H1F8& To &H21E&
      If (((Code - &H1F8&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H220&
      StringLowerUnit = (Code - 130&)
    Case &H222& To &H232&
      If (((Code - &H222&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H23A&
      StringLowerUnit = (Code + 10795&)
    Case &H23B&
      StringLowerUnit = (Code + 1&)
    Case &H23D&
      StringLowerUnit = (Code - 163&)
    Case &H23E&
      StringLowerUnit = (Code + 10792&)
    Case &H241&
      StringLowerUnit = (Code + 1&)
    Case &H243&
      StringLowerUnit = (Code - 195&)
    Case &H244&
      StringLowerUnit = (Code + 69&)
    Case &H245&
      StringLowerUnit = (Code + 71&)
    Case &H246& To &H24E&
      If (((Code - &H246&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H370& To &H372&
      If (((Code - &H370&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H376&
      StringLowerUnit = (Code + 1&)
    Case &H386&
      StringLowerUnit = (Code + 38&)
    Case &H388& To &H38A&
      StringLowerUnit = (Code + 37&)
    Case &H38C&
      StringLowerUnit = (Code + 64&)
    Case &H38E& To &H38F&
      StringLowerUnit = (Code + 63&)
    Case &H391& To &H3A1&
      StringLowerUnit = (Code + 32&)
    Case &H3A3& To &H3AB&
      StringLowerUnit = (Code + 32&)
    Case &H3CF&
      StringLowerUnit = (Code + 8&)
    Case &H3D8& To &H3EE&
      If (((Code - &H3D8&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H3F7&
      StringLowerUnit = (Code + 1&)
    Case &H3F9&
      StringLowerUnit = (Code - 7&)
    Case &H3FA&
      StringLowerUnit = (Code + 1&)
    Case &H3FD& To &H3FF&
      StringLowerUnit = (Code - 130&)
    Case &H400& To &H40F&
      StringLowerUnit = (Code + 80&)
    Case &H410& To &H42F&
      StringLowerUnit = (Code + 32&)
    Case &H460& To &H480&
      If (((Code - &H460&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H48A& To &H4BE&
      If (((Code - &H48A&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H4C0&
      StringLowerUnit = (Code + 15&)
    Case &H4C1& To &H4CD&
      If (((Code - &H4C1&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H4D0& To &H522&
      If (((Code - &H4D0&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H531& To &H556&
      StringLowerUnit = (Code + 48&)
    Case &H10A0& To &H10C5&
      StringLowerUnit = (Code + 7264&)
    Case &H1E00& To &H1E94&
      If (((Code - &H1E00&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1EA0& To &H1EFE&
      If (((Code - &H1EA0&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H1F08& To &H1F0F&
      StringLowerUnit = (Code - 8&)
    Case &H1F18& To &H1F1D&
      StringLowerUnit = (Code - 8&)
    Case &H1F28& To &H1F2F&
      StringLowerUnit = (Code - 8&)
    Case &H1F38& To &H1F3F&
      StringLowerUnit = (Code - 8&)
    Case &H1F48& To &H1F4D&
      StringLowerUnit = (Code - 8&)
    Case &H1F59& To &H1F5F&
      If (((Code - &H1F59&) And 1&) = 0&) Then StringLowerUnit = (Code - 8&)
    Case &H1F68& To &H1F6F&
      StringLowerUnit = (Code - 8&)
    Case &H1F88& To &H1F8F&
      StringLowerUnit = (Code - 8&)
    Case &H1F98& To &H1F9F&
      StringLowerUnit = (Code - 8&)
    Case &H1FA8& To &H1FAF&
      StringLowerUnit = (Code - 8&)
    Case &H1FB8& To &H1FB9&
      StringLowerUnit = (Code - 8&)
    Case &H1FBA& To &H1FBB&
      StringLowerUnit = (Code - 74&)
    Case &H1FBC&
      StringLowerUnit = (Code - 9&)
    Case &H1FC8& To &H1FCB&
      StringLowerUnit = (Code - 86&)
    Case &H1FCC&
      StringLowerUnit = (Code - 9&)
    Case &H1FD8& To &H1FD9&
      StringLowerUnit = (Code - 8&)
    Case &H1FDA& To &H1FDB&
      StringLowerUnit = (Code - 100&)
    Case &H1FE8& To &H1FE9&
      StringLowerUnit = (Code - 8&)
    Case &H1FEA& To &H1FEB&
      StringLowerUnit = (Code - 112&)
    Case &H1FEC&
      StringLowerUnit = (Code - 7&)
    Case &H1FF8& To &H1FF9&
      StringLowerUnit = (Code - 128&)
    Case &H1FFA& To &H1FFB&
      StringLowerUnit = (Code - 126&)
    Case &H1FFC&
      StringLowerUnit = (Code - 9&)
    Case &H2132&
      StringLowerUnit = (Code + 28&)
    Case &H2160& To &H216F&
      StringLowerUnit = (Code + 16&)
    Case &H2183&
      StringLowerUnit = (Code + 1&)
    Case &H24B6& To &H24CF&
      StringLowerUnit = (Code + 26&)
    Case &H2C00& To &H2C2E&
      StringLowerUnit = (Code + 48&)
    Case &H2C60&
      StringLowerUnit = (Code + 1&)
    Case &H2C62&
      StringLowerUnit = (Code - 10743&)
    Case &H2C63&
      StringLowerUnit = (Code - 3814&)
    Case &H2C64&
      StringLowerUnit = (Code - 10727&)
    Case &H2C67& To &H2C6B&
      If (((Code - &H2C67&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &H2C6D&
      StringLowerUnit = (Code - 10780&)
    Case &H2C6E&
      StringLowerUnit = (Code - 10749&)
    Case &H2C6F&
      StringLowerUnit = (Code - 10783&)
    Case &H2C72&
      StringLowerUnit = (Code + 1&)
    Case &H2C75&
      StringLowerUnit = (Code + 1&)
    Case &H2C80& To &H2CE2&
      If (((Code - &H2C80&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA640& To &HA65E&
      If (((Code - &HA640&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA662& To &HA66C&
      If (((Code - &HA662&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA680& To &HA696&
      If (((Code - &HA680&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA722& To &HA72E&
      If (((Code - &HA722&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA732& To &HA76E&
      If (((Code - &HA732&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA779& To &HA77B&
      If (((Code - &HA779&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA77D&
      StringLowerUnit = (Code - 35332&)
    Case &HA77E& To &HA786&
      If (((Code - &HA77E&) And 1&) = 0&) Then StringLowerUnit = (Code + 1&)
    Case &HA78B&
      StringLowerUnit = (Code + 1&)
    Case &HFF21& To &HFF3A&
      StringLowerUnit = (Code + 32&)
  End Select
End Function

'Returns Text without the spaces at both ends (VB6: Trim$): U+0020 and the ideographic space U+3000, not tabs
'(VB6, measured 2026-12-12). Without memory: error 7.
Private Function StringTrimSpaces(ByVal Text As LongPtr) As LongPtr
  Dim Fault As Long

  StringTrimSpaces = StringTrimEnds(Text, True, True, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns Text without the spaces at its start (VB6: LTrim$; spaces as StringTrimSpaces). Without memory:
'error 7.
Private Function StringTrimSpacesStart(ByVal Text As LongPtr) As LongPtr
  Dim Fault As Long

  StringTrimSpacesStart = StringTrimEnds(Text, True, False, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns Text without the spaces at its end (VB6: RTrim$; spaces as StringTrimSpaces). Without memory: error 7.
Private Function StringTrimSpacesEnd(ByVal Text As LongPtr) As LongPtr
  Dim Fault As Long

  StringTrimSpacesEnd = StringTrimEnds(Text, False, True, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns Text without the spaces (U+0020 and U+3000) at its start (AtStart) and its end (AtEnd); nothing left
'gives the empty text (VB6, also of a null Text). Without memory: 0 with Fault 7 (the caller raises it).
Private Function StringTrimEnds(ByVal Text As LongPtr, ByVal AtStart As Boolean, ByVal AtEnd As Boolean, ByRef Fault As Long) As LongPtr
  Dim First As LongLong
  Dim Last As LongLong
  Dim Code As Long

  Last = (StringLength(Text) - 1)
  If AtStart Then
    Do While (First <= Last)
      Code = StringUnitAt(Text, First)
      If ((Code <> 32&) And (Code <> 12288&)) Then Exit Do
      First = (First + 1)
    Loop
  End If
  If AtEnd Then
    Do While (Last >= First)
      Code = StringUnitAt(Text, Last)
      If ((Code <> 32&) And (Code <> 12288&)) Then Exit Do
      Last = (Last - 1)
    Loop
  End If
  If (Last < First) Then
    StringTrimEnds = StrPtr("")
    Exit Function
  End If
  StringTrimEnds = StringPart(Text, First, ((Last - First) + 1))
  If (StringTrimEnds = 0) Then Fault = 7
End Function

'Returns a String of Count spaces (VB6: Space$). A count below 0 is error 5 (VB6). Without memory: error 7.
Private Function StringSpaces(ByVal Count As LongLong) As LongPtr
  If (Count < 0) Then Err.Raise 5
  If (Count = 0) Then
    StringSpaces = StrPtr("")
    Exit Function
  End If
  StringSpaces = StringFill(Count, 32)
  If (StringSpaces = 0) Then Err.Raise 7
End Function

'Puts the characters of Value into Text from its character Start (1 is the first) on, at most Length of them
'and no more than Text has from there, so Text keeps its length (VB6: the Mid$ statement). Text's characters
'are its variable's own, so they change where they are; Value may be part of Text (the copy handles that). A
'start below 1 or past the end (also of an empty Text), or a length below 0, is error 5 (VB6). Returns 0: the
'compiler calls it as a Function.
Private Function StringPut(ByVal Text As LongPtr, ByVal Start As LongLong, ByVal Length As LongLong, ByVal Value As LongPtr) As Long
  Dim Total As LongLong
  Dim Count As LongLong

  Total = StringLength(Text)
  If ((Start < 1) Or (Start > Total) Or (Length < 0)) Then Err.Raise 5
  Count = StringLength(Value)
  If (Count > Length) Then Count = Length
  If (Count > ((Total - Start) + 1)) Then Count = ((Total - Start) + 1)
  If (Count > 0) Then Call PlatformCopy((Text + ((Start - 1) * 2)), Value, (Count * 2))
End Function

'Does what StringPut does with a String of the one character whose code is Code (-32768 to 65535, checked by
'the compiler as for ChrW$), without making that String: the compiler calls it for Mid$(Text, Start[, Length])
'= ChrW$(Code). The same errors: 5 for a start below 1 or past the end, or a length below 0. Returns 0.
Private Function StringPutUnit(ByVal Text As LongPtr, ByVal Start As LongLong, ByVal Length As LongLong, ByVal Code As LongLong) As Long
  If ((Start < 1) Or (Start > StringLength(Text)) Or (Length < 0)) Then Err.Raise 5
  If (Length = 0) Then Exit Function
  If (Code > 32767) Then Code = (Code - 65536)
  PokeInteger (Text + ((Start - 1) * 2)), Code
End Function

'Compares two Strings unit by unit (VB6's binary comparison): -1 when First comes before Other, 0 when they
'are equal, 1 when it comes after. A String that is the start of a longer one comes before it.
Private Function StringCompare(ByVal First As LongPtr, ByVal Other As LongPtr) As Long
  Dim FirstLength As LongLong
  Dim SecondLength As LongLong
  Dim Shorter As LongLong
  Dim Index As LongLong
  Dim UnitA As Long
  Dim UnitB As Long

  FirstLength = StringLength(First)
  SecondLength = StringLength(Other)
  If (FirstLength < SecondLength) Then Shorter = FirstLength Else Shorter = SecondLength
  'The first unit that differs: in a long String the system counts the bytes that are the same; else four
  'units at a time while they are the same; then one by one.
  If (Shorter >= 64) Then Index = ((PlatformCompare(First, Other, (Shorter * 2)) \ 2) And -4)
  Do While ((Index + 4) <= Shorter)
    If (PeekLongLong(First + (Index * 2)) <> PeekLongLong(Other + (Index * 2))) Then Exit Do
    Index = (Index + 4)
  Loop
  Do While (Index < Shorter)
    UnitA = (PeekInteger(First + (Index * 2)) And 65535)
    UnitB = (PeekInteger(Other + (Index * 2)) And 65535)
    If (UnitA <> UnitB) Then
      If (UnitA < UnitB) Then StringCompare = -1 Else StringCompare = 1
      Exit Function
    End If
    Index = (Index + 1)
  Loop
  If (FirstLength < SecondLength) Then
    StringCompare = -1
  ElseIf (FirstLength > SecondLength) Then
    StringCompare = 1
  End If
End Function

'Returns where Part is first found in Text from character Start on (1 is the first), or 0 (VB6: InStr, a
'binary comparison; measured 2026-12-10). An empty Part is found at Start when Text has characters, even past its
'end, and nowhere in an empty Text (VB6); both are given before Start is looked at, so InStr(0, "abc", "") is 0 and
'InStr(0, "", "a") 0 (VB6, measured 2026-12-22; until 0.0.296 error 5). Then a start below 1 is error 5. VB6's error 5
'from a start of 2147483647 on is a 32-bit limit; here such a start is past the end.
Private Function StringFind(ByVal Start As LongLong, ByVal Text As LongPtr, ByVal Part As LongPtr) As LongLong
  Dim TextLength As LongLong
  Dim PartLength As LongLong
  Dim Index As LongLong
  Dim Last As LongLong
  Dim First As Long
  Dim Found As LongLong

  TextLength = StringLength(Text)
  If (TextLength = 0) Then Exit Function
  PartLength = StringLength(Part)
  If (PartLength = 0) Then
    StringFind = Start
    Exit Function
  End If
  If (Start < 1) Then Err.Raise 5
  If (PartLength > TextLength) Then Exit Function
  Last = (TextLength - PartLength)
  If ((Start - 1) > Last) Then Exit Function
  'Where the first character matches (StringScanUnit, 8 characters a step), the system compares the rest.
  First = StringUnitAt(Part, 0)
  Index = (Start - 1)
  Do While (Index <= Last)
    Found = StringScanUnit((Text + (Index * 2)), ((Last - Index) + 1), First)
    If (Found < 0) Then Exit Function
    Index = (Index + Found)
    If (PlatformCompare((Text + (Index * 2)), Part, (PartLength * 2)) = (PartLength * 2)) Then
      StringFind = (Index + 1)
      Exit Function
    End If
    Index = (Index + 1)
  Loop
End Function

'Returns where the character Unit (0 to 65535) is first found among the Count characters at Address, counted
'from 0, or -1 (StringFind). SSE2 compares 8 characters a step while 8 are left, then one at a time, so it never
'reads past the last character (T41, measured 2026-12-17: InStr over 200 characters 0.39 s for 2,000,000 one at
'a time; VB6 does it one at a time too, with repne scasw).
Private Function StringScanUnit(ByVal Address As LongPtr, ByVal Count As LongLong, ByVal Unit As Long) As LongLong
  Asm
    mov r8, Address
    mov rcx, Count
    movd xmm1, Unit
    punpcklwd xmm1, xmm1
    pshufd xmm1, xmm1, 0
    xor eax, eax
  ScanWide:
    mov rdx, rcx
    sub rdx, rax
    cmp rdx, 8
    jb ScanNarrow
    movdqu xmm0, [r8 + rax*2]
    pcmpeqw xmm0, xmm1
    pmovmskb edx, xmm0
    test edx, edx
    jnz ScanFoundWide
    add rax, 8
    jmp ScanWide
  ScanFoundWide:
    bsf edx, edx
    shr edx, 1
    add rax, rdx
    jmp ScanDone
  ScanNarrow:
    cmp rax, rcx
    jae ScanNotFound
    movzx edx, word ptr [r8 + rax*2]
    cmp edx, Unit
    je ScanDone
    inc rax
    jmp ScanNarrow
  ScanNotFound:
    mov rax, -1
  ScanDone:
    mov StringScanUnit, rax
  End Asm
End Function

'Returns where Part is last found in Text, ending at or before character Start (1 is the first; -1 is the
'last), or 0 (VB6: InStrRev, a binary comparison; measured 2026-12-13). A start of 0 or below -1 is error 5,
'also for an empty Text. A start past the end gives 0. An empty Part is found at Start, but nowhere in an
'empty Text (VB6).
Private Function StringFindLast(ByVal Text As LongPtr, ByVal Part As LongPtr, ByVal Start As LongLong) As LongLong
  Dim TextLength As LongLong
  Dim PartLength As LongLong
  Dim Index As LongLong
  Dim First As Long

  If ((Start = 0) Or (Start < -1)) Then Err.Raise 5
  TextLength = StringLength(Text)
  If (TextLength = 0) Then Exit Function
  If (Start = -1) Then Start = TextLength
  If (Start > TextLength) Then Exit Function
  PartLength = StringLength(Part)
  If (PartLength = 0) Then
    StringFindLast = Start
    Exit Function
  End If
  If (PartLength > Start) Then Exit Function
  'Where the first character matches, the system compares the rest.
  First = StringUnitAt(Part, 0)
  For Index = (Start - PartLength) To 0 Step -1
    If (StringUnitAt(Text, Index) = First) Then
      If (PlatformCompare((Text + (Index * 2)), Part, (PartLength * 2)) = (PartLength * 2)) Then
        StringFindLast = (Index + 1)
        Exit Function
      End If
    End If
  Next Index
End Function

'Returns the characters of Text in the opposite order, UTF-16 unit by unit (VB6: StrReverse$, which turns a
'surrogate pair around too; measured 2026-12-13). Without memory: error 7.
Private Function StringReverse(ByVal Text As LongPtr) As LongPtr
  Dim Length As LongLong
  Dim Result As LongPtr
  Dim Index As LongLong

  'The null String stays null, an empty text stays the empty text (VB6, measured 2026-12-20).
  If (Text = 0) Then Exit Function
  Length = StringLength(Text)
  If (Length = 0) Then
    StringReverse = StrPtr("")
    Exit Function
  End If
  Result = StringMake(Length)
  If (Result = 0) Then Err.Raise 7
  For Index = 0 To (Length - 1)
    PokeInteger (Result + (((Length - 1) - Index) * 2)), PeekInteger(Text + (Index * 2))
  Next Index
  StringReverse = Result
End Function

'Returns Text from character Start on (1 is the first), with Find replaced by Value at most Count times (-1:
'every time), from left to right without overlaps (VB6: Replace$, a binary comparison; measured 2026-12-13). A
'start below 1 or a count below -1 is error 5, also for an empty Text; a start past the end gives the empty text,
'one more past it the null String (VB6, measured 2026-12-20). An empty Find or a count of 0 changes nothing.
'Without memory: error 7.
Private Function StringReplace(ByVal Text As LongPtr, ByVal Find As LongPtr, ByVal Value As LongPtr, ByVal Start As LongLong, ByVal Count As LongLong) As LongPtr
  Dim Fault As Long

  If ((Start < 1) Or (Count < -1)) Then Err.Raise 5
  StringReplace = StringReplaceWork(Text, Find, Value, Start, Count, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Does the work of StringReplace (Start 1 or more, Count -1 or more): the result, or 0 with Fault 7 without memory
'(0 with Fault 0 is the null String, for a start two past the end).
Private Function StringReplaceWork(ByVal Text As LongPtr, ByVal Find As LongPtr, ByVal Value As LongPtr, ByVal Start As LongLong, ByVal Count As LongLong, ByRef Fault As Long) As LongPtr
  Dim Total As LongLong
  Dim FindLength As LongLong
  Dim ValueLength As LongLong
  Dim Found As LongLong
  Dim Matches As LongLong
  Dim Length As LongLong
  Dim Result As LongPtr
  Dim Place As LongLong
  Dim Written As LongLong
  Dim Done As LongLong

  Total = StringLength(Text)
  If (Start > (Total + 1)) Then Exit Function
  If (Start > Total) Then
    StringReplaceWork = StrPtr("")
    Exit Function
  End If
  FindLength = StringLength(Find)
  ValueLength = StringLength(Value)
  'First count the matches, so the result is made once.
  If ((FindLength > 0) And (Count <> 0)) Then
    Found = StringFind(Start, Text, Find)
    Do While (Found <> 0)
      Matches = (Matches + 1)
      If (Matches = Count) Then Exit Do
      Found = StringFind((Found + FindLength), Text, Find)
    Loop
  End If
  Length = (((Total - Start) + 1) + (Matches * (ValueLength - FindLength)))
  If (Length = 0) Then
    StringReplaceWork = StrPtr("")
    Exit Function
  End If
  Result = StringMake(Length)
  If (Result = 0) Then
    Fault = 7
    Exit Function
  End If
  'Place: the next character of Text to copy (1 is the first); Written: the characters of Result so far.
  Place = Start
  Do While (Done < Matches)
    Found = StringFind(Place, Text, Find)
    If (Found > Place) Then
      Call PlatformCopy((Result + (Written * 2)), (Text + ((Place - 1) * 2)), ((Found - Place) * 2))
      Written = (Written + (Found - Place))
    End If
    If (ValueLength > 0) Then
      Call PlatformCopy((Result + (Written * 2)), Value, (ValueLength * 2))
      Written = (Written + ValueLength)
    End If
    Place = (Found + FindLength)
    Done = (Done + 1)
  Loop
  If (Place <= Total) Then Call PlatformCopy((Result + (Written * 2)), (Text + ((Place - 1) * 2)), (((Total - Place) + 1) * 2))
  StringReplaceWork = Result
End Function

'Text comparison: the compare argument of InStr, InStrRev, Replace, StrComp and Split when it is not 0 (0.0.296; VB6
'measured 2026-12-22 on a Danish PC). Its value is a locale (StringTextLocale): 1 (vbTextCompare) the user's, another
'a Windows locale ID (InStr and StrComp give error 5 for 2, vbDatabaseCompare; a value no locale has is error 5).
'InStr, InStrRev, Replace and Split compare the text forms of the texts, as VB6 does: each character in lower case as
'Windows makes it (StringTextLower), then each ligature the locale's table names spelled out (StringTextTable: a sharp s,
'U+00DF, is "ss" in Danish, German or English; U+00E6 stays itself in Danish and is "ae" in English). A form is searched unit
'by unit, and a place found in it is mapped back to the text's own. StrComp asks the system (PlatformTextCompare).

'Returns the locale of a compare value other than 0 (PlatformTextLocale), or 0 with Fault 5 for a value no locale
'has: below 1 or above &H7FFFFFFF too (VB6 reads a Long, so 3000000000 is its error 6 there; UBE reads 64 bits, so
'it is a value no locale has), 7 without memory.
Private Function StringTextLocale(ByVal Compare As LongLong, ByRef Fault As Long) As LongLong
  If ((Compare < 1) Or (Compare > 2147483647)) Then
    Fault = 5
    Exit Function
  End If
  StringTextLocale = PlatformTextLocale(Compare, Fault)
End Function

'Returns which ligatures the text form spells out for a locale (StringTextLocale's), as VB6's tables (measured
'2026-12-22 for each locale they name): 1 U+00E6 as ae, 2 U+0153 as oe, 4 U+00FE as th, 8 U+00DF as ss, 16 U+00DF as sz; 0 for none. Wide: the
'table of InStrRev, Replace and Split, which also knows German of Luxembourg and Liechtenstein, and takes &H400 (the
'user's default locale) as the user's locale (InStr's has neither). Linux's PlatformTextLocale gives the user's locale as
'its language's ID plus 2^32 (it is no Windows locale); the table is its language's. Fault 7 without memory.
Private Function StringTextTable(ByVal Locale As LongLong, ByVal Wide As Boolean, ByRef Fault As Long) As Long
  If (Wide And (Locale = &H400&)) Then
    Locale = PlatformTextLocale(1, Fault)
    If (Fault <> 0) Then Exit Function
  End If
  If (Locale >= 4294967296) Then Locale = (Locale - 4294967296)
  Select Case Locale
    Case &H407&, &H409&, &H40A&, &H40B&, &H40C&, &H410&, &H413&, &H416&, &H41D&, &H807&, &H809&, &H80A&, &H80C&, &H810&, &H813&, _
      &H816&, &HC09&, &HC0A&, &HC0C&, &H1009&, &H100C&, &H1409&
      StringTextTable = 15
    Case &H1007&, &H1407&
      If Wide Then StringTextTable = 15
    Case &HC07&
      StringTextTable = 23
    Case &H405&, &H40E&, &H415&, &H41B&
      StringTextTable = 8
    Case &H406&, &H40F&, &H414&
      StringTextTable = 10
    Case &H41F&
      StringTextTable = 11
  End Select
End Function

'Returns the two letters a ligature (Code, in lower case) is spelled with by a table (StringTextTable's), the first
'plus the second times 65536, or 0 when the table leaves it as it is.
Private Function StringTextSpelled(ByVal Code As Long, ByVal Table As Long) As Long
  Select Case Code
    Case &HE6&
      If ((Table And 1) <> 0) Then StringTextSpelled = (97 + (101 * 65536))
    Case &H153&
      If ((Table And 2) <> 0) Then StringTextSpelled = (111 + (101 * 65536))
    Case &HFE&
      If ((Table And 4) <> 0) Then StringTextSpelled = (116 + (104 * 65536))
    Case &HDF&
      If ((Table And 8) <> 0) Then
        StringTextSpelled = (115 + (115 * 65536))
      ElseIf ((Table And 16) <> 0) Then
        StringTextSpelled = (115 + (122 * 65536))
      End If
  End Select
End Function

'Makes the text form (Form) of the Count characters at Text by a locale's table of ligatures (Table); Mapped: the
'places of the ligatures are kept (needed to map a place back). Returns 0, or 7 without memory (nothing is kept then).
'StringTextFree gives the form back.
Private Function StringTextMake(Form As StringTextForm, ByVal Text As LongPtr, ByVal Count As LongLong, ByVal Table As Long, ByVal Mapped As Boolean) As Long
  Dim Lower As LongPtr
  Dim Units As LongPtr
  Dim Index As LongLong
  Dim Extra As LongLong
  Dim Last As LongLong
  Dim Written As LongLong
  Dim Code As Long
  Dim Spelled As Long

  Form.Units = 0
  Form.Places = 0
  Form.Count = 0
  Lower = StringMake(Count)
  If (Lower = 0) Then
    StringTextMake = 7
    Exit Function
  End If
  If (Count = 0) Then
    Form.Units = Lower
    Exit Function
  End If
  StringTextLower Text, Count, Lower
  'Every ligature is above U+00DE.
  If (Table <> 0) Then
    For Index = 0 To (Count - 1)
      Code = StringUnitAt(Lower, Index)
      If (Code > &HDE&) Then
        If (StringTextSpelled(Code, Table) <> 0) Then Extra = (Extra + 1)
      End If
    Next Index
  End If
  If (Extra = 0) Then
    Form.Units = Lower
    Exit Function
  End If
  Units = StringMake(Count + Extra)
  If ((Units <> 0) And Mapped) Then
    Form.Places = PlatformAllocate(Extra * 8)
    If (Form.Places = 0) Then
      StringFree Units
      Units = 0
    End If
  End If
  If (Units = 0) Then
    StringFree Lower
    StringTextMake = 7
    Exit Function
  End If
  'The characters between two ligatures are copied at once.
  For Index = 0 To (Count - 1)
    Code = StringUnitAt(Lower, Index)
    If (Code > &HDE&) Then
      Spelled = StringTextSpelled(Code, Table)
      If (Spelled <> 0) Then
        If (Index > Last) Then
          Call PlatformCopy((Units + (Written * 2)), (Lower + (Last * 2)), ((Index - Last) * 2))
          Written = (Written + (Index - Last))
        End If
        If Mapped Then
          PokeLongLong (Form.Places + (Form.Count * 8)), Written
          Form.Count = (Form.Count + 1)
        End If
        PokeInteger (Units + (Written * 2)), (Spelled And 65535)
        PokeInteger (Units + ((Written + 1) * 2)), (Spelled \ 65536)
        Written = (Written + 2)
        Last = (Index + 1)
      End If
    End If
  Next Index
  If (Count > Last) Then Call PlatformCopy((Units + (Written * 2)), (Lower + (Last * 2)), ((Count - Last) * 2))
  StringFree Lower
  Form.Units = Units
End Function

'Writes the Count UTF-16 characters at Text in lower case at Target, as many, as Windows' text comparison makes them
'(LCMapStringW with LCMAP_LOWERCASE, which VB6's InStr, InStrRev, Replace and Split use): each unit as LCase$ makes it
'(StringLowerUnit; the same for every unit of the BMP and in every locale Windows has, measured 2026-12-22 for all 468),
'a surrogate pair of Deseret's capitals (U+10400 to U+10427) as its small letter (+40, the only pairs Windows lowers),
'any other pair and a lone surrogate as they are. The same on every system (until the review of 0.0.296 Windows asked
'LCMapStringW and Linux towlower_l, which lowered U+212A and U+0130 where Windows does not). It cannot fail.
Private Sub StringTextLower(ByVal Text As LongPtr, ByVal Count As LongLong, ByVal Target As LongPtr)
  Dim Index As LongLong
  Dim Code As Long
  Dim Low As Long

  Do While (Index < Count)
    Code = StringUnitAt(Text, Index)
    If (Code < 128) Then
      If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
    ElseIf (Code = &HD801&) Then
      If ((Index + 1) < Count) Then
        Low = StringUnitAt(Text, (Index + 1))
        If ((Low >= &HDC00&) And (Low <= &HDC27&)) Then
          PokeInteger (Target + (Index * 2)), (Code - 65536)
          Index = (Index + 1)
          Code = (Low + 40)
        End If
      End If
    Else
      Code = StringLowerUnit(Code)
    End If
    If (Code > 32767) Then Code = (Code - 65536)
    PokeInteger (Target + (Index * 2)), Code
    Index = (Index + 1)
  Loop
End Sub

'Gives back what a text form holds (StringTextMake; one never made or given back already holds nothing).
Private Sub StringTextFree(Form As StringTextForm)
  StringFree Form.Units
  Call PlatformFree(Form.Places)
  Form.Units = 0
  Form.Places = 0
  Form.Count = 0
End Sub

'Returns how many of a form's ligatures start before its index Place (their places below it).
Private Function StringTextBefore(Form As StringTextForm, ByVal Place As LongLong) As LongLong
  Dim Low As LongLong
  Dim High As LongLong
  Dim Middle As LongLong

  High = Form.Count
  Do While (Low < High)
    Middle = ((Low + High) \ 2)
    If (PeekLongLong(Form.Places + (Middle * 8)) < Place) Then Low = (Middle + 1) Else High = Middle
  Loop
  StringTextBefore = Low
End Function

'Returns the text's own index of the form's index Place: a ligature's second letter is the ligature's own place.
Private Function StringTextOwnIndex(Form As StringTextForm, ByVal Place As LongLong) As LongLong
  StringTextOwnIndex = (Place - StringTextBefore(Form, Place))
End Function

'Tells whether Length units of a form from its index Place start in the second letter of a ligature or end in its
'first, so they match half of it (Replace and Split skip such a match, VB6).
Private Function StringTextSplits(Form As StringTextForm, ByVal Place As LongLong, ByVal Length As LongLong) As Boolean
  Dim Before As LongLong

  Before = StringTextBefore(Form, Place)
  If (Before > 0) Then
    If (PeekLongLong(Form.Places + ((Before - 1) * 8)) = (Place - 1)) Then
      StringTextSplits = True
      Exit Function
    End If
  End If
  Before = StringTextBefore(Form, ((Place + Length) - 1))
  If (Before < Form.Count) Then
    If (PeekLongLong(Form.Places + (Before * 8)) = ((Place + Length) - 1)) Then StringTextSplits = True
  End If
End Function

'Finds the next match of Part's form (not empty) in a form (Form, not empty) from its index From on that takes no half
'of a ligature, as Replace and Split take them (one that does is passed over and the search goes on one unit later).
'Tells whether there is one; First and Past are then its first character and the one after it in the text's own
'indexes, and From the form's index after it.
Private Function StringTextNext(Form As StringTextForm, Part As StringTextForm, ByRef From As LongLong, ByRef First As LongLong, ByRef Past As LongLong) As Boolean
  Dim PartLength As LongLong
  Dim Found As LongLong

  PartLength = StringLength(Part.Units)
  Do
    Found = StringFind((From + 1), Form.Units, Part.Units)
    If (Found = 0) Then Exit Function
    If Not StringTextSplits(Form, (Found - 1), PartLength) Then
      First = StringTextOwnIndex(Form, (Found - 1))
      Past = StringTextOwnIndex(Form, ((Found - 1) + PartLength))
      From = ((Found - 1) + PartLength)
      StringTextNext = True
      Exit Function
    End If
    From = Found
  Loop
End Function

'Returns where Part is first found in Text from character Start on, compared as Compare says (VB6: InStr with its
'fourth argument; measured 2026-12-22): 0 binary, as StringFind; otherwise as text (above). As in VB6, an empty Text
'gives 0 and an empty Part Start before anything else is looked at (InStr(1, "abc", "", -1) is 1); then a start below
'1, a compare value of 2 (vbDatabaseCompare) and one no locale has are error 5. Without memory: error 7.
Private Function StringTextFind(ByVal Start As LongLong, ByVal Text As LongPtr, ByVal Part As LongPtr, ByVal Compare As LongLong) As LongLong
  Dim Fault As Long

  StringTextFind = StringTextFindWork(Start, Text, Part, Compare, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Does the work of StringTextFind: the place, or 0 with Fault the error.
Private Function StringTextFindWork(ByVal Start As LongLong, ByVal Text As LongPtr, ByVal Part As LongPtr, ByVal Compare As LongLong, ByRef Fault As Long) As LongLong
  Dim TextLength As LongLong
  Dim PartLength As LongLong
  Dim Locale As LongLong
  Dim Table As Long
  Dim Found As LongLong
  Dim Rest As LongLong
  Dim Base As LongPtr
  Dim Piece As LongLong
  Dim Lead As LongLong
  Dim Code As Long
  Dim TextForm As StringTextForm
  Dim PartForm As StringTextForm

  TextLength = StringLength(Text)
  If (TextLength = 0) Then Exit Function
  PartLength = StringLength(Part)
  If (PartLength = 0) Then
    StringTextFindWork = Start
    Exit Function
  End If
  If ((Start < 1) Or (Compare = 2)) Then
    Fault = 5
    Exit Function
  End If
  If (Compare = 0) Then
    StringTextFindWork = StringFind(Start, Text, Part)
    Exit Function
  End If
  Locale = StringTextLocale(Compare, Fault)
  If (Fault <> 0) Then Exit Function
  If ((Start - 1) >= TextLength) Then Exit Function
  Table = StringTextTable(Locale, False, Fault)
  If (Fault <> 0) Then Exit Function
  Fault = StringTextMake(PartForm, Part, PartLength, Table, False)
  If (Fault <> 0) Then Exit Function
  'Only the text from Start on is made into its text form, a piece at a time: 4096 characters plus four times the
  'part's, then twice as many each time no match lies wholly inside the piece (the first match inside a piece is the
  'first in the text: one that starts earlier would end later too). So a loop that finds match after match with
  'InStr(P + 1, ...) does work in proportion to the text, not to its square (until the review of 0.0.296 every call
  'made the form of the whole text: 10,000 matches in 1,000,000 characters took 23 s).
  'Start in the second half of a surrogate pair: the piece takes the first half too (Lead), so the pair is lowered as
  'one, and the search starts after it.
  Lead = 0
  If (Start > 1) Then
    Code = StringUnitAt(Text, (Start - 1))
    If ((Code >= &HDC00&) And (Code <= &HDFFF&)) Then
      Code = StringUnitAt(Text, (Start - 2))
      If ((Code >= &HD800&) And (Code <= &HDBFF&)) Then Lead = 1
    End If
  End If
  Rest = ((TextLength - (Start - 1)) + Lead)
  Base = (Text + (((Start - 1) - Lead) * 2))
  Piece = (4096 + (PartLength * 4))
  Do
    If (Piece > Rest) Then Piece = Rest
    Fault = StringTextMake(TextForm, Base, Piece, Table, True)
    If (Fault <> 0) Then Exit Do
    Found = StringFind((1 + Lead), TextForm.Units, PartForm.Units)
    If (Found > 0) Then
      StringTextFindWork = ((StringTextOwnIndex(TextForm, (Found - 1)) + Start) - Lead)
      Exit Do
    End If
    StringTextFree TextForm
    If (Piece = Rest) Then Exit Do
    Piece = (Piece * 2)
  Loop
  StringTextFree TextForm
  StringTextFree PartForm
End Function

'Returns where Part is last found in Text, ending at or before character Start (-1 the last), compared as Compare
'says (VB6: InStrRev with its fourth argument; measured 2026-12-22): 0 binary, as StringFindLast; otherwise as text
'(above; 2 is the locale ID of Bulgarian there, as in VB6). The compare value is checked first (error 5 for one no
'locale has, also for an empty Text), then Start as StringFindLast does. Without memory: error 7.
Private Function StringTextFindLast(ByVal Text As LongPtr, ByVal Part As LongPtr, ByVal Start As LongLong, ByVal Compare As LongLong) As LongLong
  Dim Fault As Long

  StringTextFindLast = StringTextFindLastWork(Text, Part, Start, Compare, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Does the work of StringTextFindLast: the place, or 0 with Fault the error.
Private Function StringTextFindLastWork(ByVal Text As LongPtr, ByVal Part As LongPtr, ByVal Start As LongLong, ByVal Compare As LongLong, ByRef Fault As Long) As LongLong
  Dim TextLength As LongLong
  Dim PartLength As LongLong
  Dim Locale As LongLong
  Dim Table As Long
  Dim Found As LongLong
  Dim Piece As LongLong
  Dim First As LongLong
  Dim Code As Long
  Dim TextForm As StringTextForm
  Dim PartForm As StringTextForm

  If (Compare <> 0) Then
    Locale = StringTextLocale(Compare, Fault)
    If (Fault <> 0) Then Exit Function
  End If
  If ((Start = 0) Or (Start < -1)) Then
    Fault = 5
    Exit Function
  End If
  TextLength = StringLength(Text)
  If (TextLength = 0) Then Exit Function
  If (Start = -1) Then Start = TextLength
  If (Start > TextLength) Then Exit Function
  PartLength = StringLength(Part)
  If (PartLength = 0) Then
    StringTextFindLastWork = Start
    Exit Function
  End If
  If (Compare = 0) Then
    StringTextFindLastWork = StringFindLast(Text, Part, Start)
    Exit Function
  End If
  Table = StringTextTable(Locale, True, Fault)
  If (Fault <> 0) Then Exit Function
  Fault = StringTextMake(PartForm, Part, PartLength, Table, False)
  If (Fault <> 0) Then Exit Function
  'Only the characters up to Start are searched, made into their text form a piece at a time from Start back, as
  'StringTextFindWork does forward: the last match inside a piece is the last in the text. A piece that would start
  'with the second half of a surrogate pair takes its first half too, so the pair is lowered as one.
  Piece = (4096 + (PartLength * 4))
  Do
    If (Piece > Start) Then Piece = Start
    First = (Start - Piece)
    If (First > 0) Then
      Code = StringUnitAt(Text, First)
      If ((Code >= &HDC00&) And (Code <= &HDFFF&)) Then
        Code = StringUnitAt(Text, (First - 1))
        If ((Code >= &HD800&) And (Code <= &HDBFF&)) Then
          First = (First - 1)
          Piece = (Piece + 1)
        End If
      End If
    End If
    Fault = StringTextMake(TextForm, (Text + (First * 2)), Piece, Table, True)
    If (Fault <> 0) Then Exit Do
    Found = StringFindLast(TextForm.Units, PartForm.Units, -1)
    If (Found > 0) Then
      StringTextFindLastWork = ((StringTextOwnIndex(TextForm, (Found - 1)) + 1) + First)
      Exit Do
    End If
    StringTextFree TextForm
    If (Piece = Start) Then Exit Do
    Piece = (Piece * 2)
  Loop
  StringTextFree TextForm
  StringTextFree PartForm
End Function

'Returns Text from character Start on with Find replaced by Value at most Count times (-1: every time), compared as
'Compare says (VB6: Replace with its sixth argument; measured 2026-12-22): 0 binary, as StringReplace; otherwise as
'text (above; 2 is the locale ID of Bulgarian there, as in VB6): the parts between the matches keep their own case,
'and a match that would take half of a ligature is passed over. The compare value is checked first (error 5 for one
'no locale has, also for an empty Text), then Start and Count as StringReplace does. Without memory: error 7.
Private Function StringTextReplace(ByVal Text As LongPtr, ByVal Find As LongPtr, ByVal Value As LongPtr, ByVal Start As LongLong, ByVal Count As LongLong, ByVal Compare As LongLong) As LongPtr
  Dim Fault As Long

  StringTextReplace = StringTextReplaceWork(Text, Find, Value, Start, Count, Compare, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Does the work of StringTextReplace: the result, or 0 with Fault the error (0 with Fault 0 is the null String).
Private Function StringTextReplaceWork(ByVal Text As LongPtr, ByVal Find As LongPtr, ByVal Value As LongPtr, ByVal Start As LongLong, ByVal Count As LongLong, ByVal Compare As LongLong, ByRef Fault As Long) As LongPtr
  Dim Locale As LongLong
  Dim Table As Long
  Dim Total As LongLong
  Dim Rest As LongLong
  Dim Base As LongPtr
  Dim FindLength As LongLong
  Dim ValueLength As LongLong
  Dim Matches As LongLong
  Dim Covered As LongLong
  Dim Length As LongLong
  Dim Result As LongPtr
  Dim From As LongLong
  Dim First As LongLong
  Dim Past As LongLong
  Dim Place As LongLong
  Dim Written As LongLong
  Dim Done As LongLong
  Dim TextForm As StringTextForm
  Dim FindForm As StringTextForm

  If (Compare <> 0) Then
    Locale = StringTextLocale(Compare, Fault)
    If (Fault <> 0) Then Exit Function
  End If
  If ((Start < 1) Or (Count < -1)) Then
    Fault = 5
    Exit Function
  End If
  If (Compare = 0) Then
    StringTextReplaceWork = StringReplaceWork(Text, Find, Value, Start, Count, Fault)
    Exit Function
  End If
  Total = StringLength(Text)
  If (Start > (Total + 1)) Then Exit Function
  If (Start > Total) Then
    StringTextReplaceWork = StrPtr("")
    Exit Function
  End If
  'The text from Start on (Base, Rest characters) is what is searched and given.
  Rest = ((Total - Start) + 1)
  Base = (Text + ((Start - 1) * 2))
  FindLength = StringLength(Find)
  If ((FindLength = 0) Or (Count = 0)) Then
    StringTextReplaceWork = StringMake(Rest)
    If (StringTextReplaceWork = 0) Then
      Fault = 7
    Else
      Call PlatformCopy(StringTextReplaceWork, Base, (Rest * 2))
    End If
    Exit Function
  End If
  ValueLength = StringLength(Value)
  Table = StringTextTable(Locale, True, Fault)
  If (Fault <> 0) Then Exit Function
  Fault = StringTextMake(TextForm, Base, Rest, Table, True)
  If (Fault = 0) Then Fault = StringTextMake(FindForm, Find, FindLength, Table, False)
  If (Fault = 0) Then
    'First count the matches and the characters they take, so the result is made once.
    Do While StringTextNext(TextForm, FindForm, From, First, Past)
      Matches = (Matches + 1)
      Covered = (Covered + (Past - First))
      If (Matches = Count) Then Exit Do
    Loop
    Length = ((Rest - Covered) + (Matches * ValueLength))
    If (Length = 0) Then
      StringTextReplaceWork = StrPtr("")
    Else
      Result = StringMake(Length)
      If (Result = 0) Then
        Fault = 7
      Else
        'Place: the next character of Base to copy (0 is the first); Written: the characters of Result so far.
        From = 0
        Do While (Done < Matches)
          Call StringTextNext(TextForm, FindForm, From, First, Past)
          If (First > Place) Then
            Call PlatformCopy((Result + (Written * 2)), (Base + (Place * 2)), ((First - Place) * 2))
            Written = (Written + (First - Place))
          End If
          If (ValueLength > 0) Then
            Call PlatformCopy((Result + (Written * 2)), Value, (ValueLength * 2))
            Written = (Written + ValueLength)
          End If
          Place = Past
          Done = (Done + 1)
        Loop
        If (Place < Rest) Then Call PlatformCopy((Result + (Written * 2)), (Base + (Place * 2)), ((Rest - Place) * 2))
        StringTextReplaceWork = Result
      End If
    End If
  End If
  StringTextFree TextForm
  StringTextFree FindForm
End Function

'Compares two Strings as Compare says (VB6: StrComp with its third argument, which gives an Integer; measured
'2026-12-22): 0 binary, as StringCompare; 2 (vbDatabaseCompare) error 5; otherwise by the locale (StringTextLocale)
'as the system compares text, ignoring case (PlatformTextCompare: "a" and "A" are the same, "a" comes before "B").
'An empty or null String comes before any other and is the same as another empty one, whatever the compare value
'(VB6 then gives no error 5 for one no locale has). -1, 0 or 1; error 5 for a compare value no locale has (on Linux
'also for a locale not installed there), 7 without memory, 17 (Can't perform requested operation) with a description
'saying it is not built yet for a text Windows cannot compare at once.
Private Function StringTextCompare(ByVal First As LongPtr, ByVal Other As LongPtr, ByVal Compare As LongLong) As Long
  Dim FirstLength As LongLong
  Dim OtherLength As LongLong
  Dim Locale As LongLong
  Dim Fault As Long
  Dim Missing As String

  If (Compare = 0) Then
    StringTextCompare = StringCompare(First, Other)
    Exit Function
  End If
  If (Compare = 2) Then Err.Raise 5
  FirstLength = StringLength(First)
  OtherLength = StringLength(Other)
  If (FirstLength = 0) Then
    If (OtherLength > 0) Then StringTextCompare = -1
    Exit Function
  End If
  If (OtherLength = 0) Then
    StringTextCompare = 1
    Exit Function
  End If
  Locale = StringTextLocale(Compare, Fault)
  If (Fault = 0) Then StringTextCompare = PlatformTextCompare(First, FirstLength, Other, OtherLength, Locale, Fault)
  If (Fault = 17) Then
    'Windows' CompareStringW takes at most 2^31 - 1 characters of each text; comparing longer ones is work to do.
    Err.Raise 17, , "StrComp with a text comparison of a String of more than 2147483647 characters is not built yet."
  End If
  If (Fault = 5) Then
    'On Linux a Windows locale ID whose locale is not installed: the description names the locale to install.
    Missing = PlatformTextMissing(Locale)
    If (Len(Missing) > 0) Then Err.Raise 5, , Missing
  End If
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Fills Parts (from 0) with the pieces of Text (not empty) between the matches of Separator (not empty) by a text
'comparison (Locale: StringTextLocale's), at most Limit pieces (-1: no limit), the last one holding the rest of Text
'(Split). Returns 0, or the error: 7 without memory, 6 for more pieces than a Long holds.
Private Function StringTextSplit(Parts() As String, ByVal Text As String, ByVal Separator As String, ByVal Limit As Long, ByVal Locale As LongLong) As Long
  Dim TextForm As StringTextForm
  Dim PartForm As StringTextForm
  Dim Table As Long
  Dim Fault As Long
  Dim Count As Long
  Dim Index As Long
  Dim From As LongLong
  Dim First As LongLong
  Dim Past As LongLong
  Dim Place As LongLong

  On Error GoTo Failed
  Table = StringTextTable(Locale, True, Fault)
  If (Fault = 0) Then Fault = StringTextMake(TextForm, StrPtr(Text), Len(Text), Table, True)
  If (Fault = 0) Then Fault = StringTextMake(PartForm, StrPtr(Separator), Len(Separator), Table, False)
  If (Fault = 0) Then
    Count = 1
    Do While (Count <> Limit)
      If Not StringTextNext(TextForm, PartForm, From, First, Past) Then Exit Do
      Count = (Count + 1)
    Loop
    ReDim Parts(0 To (Count - 1))
    From = 0
    For Index = 0 To (Count - 2)
      Call StringTextNext(TextForm, PartForm, From, First, Past)
      Parts(Index) = Mid$(Text, (Place + 1), (First - Place))
      Place = Past
    Next Index
    Parts(Count - 1) = Mid$(Text, (Place + 1))
  End If
  StringTextFree TextForm
  StringTextFree PartForm
  StringTextSplit = Fault
  Exit Function
Failed:
  StringTextSplit = Err.Number
  StringTextFree TextForm
  StringTextFree PartForm
End Function

'Returns the elements of a String array joined, Separator between every two (VB6: Join). Place holds the
'address of the array's block (0: a dynamic array without elements, which gives the null String as in VB6;
'elements that join to nothing give the empty text). An array of
'more than one dimension is error 5 (VB6, measured 2026-12-10). Without memory: error 7.
Private Function StringJoinArray(ByVal Place As LongPtr, ByVal Separator As LongPtr) As LongPtr
  Dim Fault As Long

  StringJoinArray = StringJoinElements(Place, Separator, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns the elements of a String array joined with a space between every two (VB6: Join without its
'separator). The space is a String of this routine's own: its length, then the character and the 0 after it.
Private Function StringJoinSpaced(ByVal Place As LongPtr) As LongPtr
  Dim Spaces(0 To 1) As LongLong
  Dim Fault As Long

  Spaces(0) = 1
  Spaces(1) = 32
  StringJoinSpaced = StringJoinElements(Place, VarPtr(Spaces(1)), Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Does the work of StringJoinArray: the result is made once. An error number goes into Fault (5 or 7), the
'result is then 0.
Private Function StringJoinElements(ByVal Place As LongPtr, ByVal Separator As LongPtr, ByRef Fault As Long) As LongPtr
  Dim Block As LongPtr
  Dim Dimensions As LongLong
  Dim Count As LongLong
  Dim Elements As LongPtr
  Dim Item As LongPtr
  Dim Index As LongLong
  Dim Length As LongLong
  Dim SeparatorLength As LongLong
  Dim ItemLength As LongLong
  Dim Text As LongPtr
  Dim Position As LongLong

  Block = PeekLongPtr(Place)
  If (Block = 0) Then Exit Function
  Dimensions = PeekInteger(Block)
  If (Dimensions <> 1) Then
    Fault = 5
    Exit Function
  End If
  Count = PeekLongLong(Block - 24)
  If (Count = 0) Then Exit Function
  Elements = PeekLongPtr(Block + 16)
  SeparatorLength = StringLength(Separator)
  Length = (SeparatorLength * (Count - 1))
  For Index = 0 To (Count - 1)
    Item = PeekLongPtr(Elements + (Index * 8))
    Length = (Length + StringLength(Item))
  Next Index
  If (Length = 0) Then
    StringJoinElements = StrPtr("")
    Exit Function
  End If
  Text = StringMake(Length)
  If (Text = 0) Then
    Fault = 7
    Exit Function
  End If
  For Index = 0 To (Count - 1)
    If ((Index > 0) And (SeparatorLength > 0)) Then
      Call PlatformCopy((Text + (Position * 2)), Separator, (SeparatorLength * 2))
      Position = (Position + SeparatorLength)
    End If
    Item = PeekLongPtr(Elements + (Index * 8))
    ItemLength = StringLength(Item)
    If (ItemLength > 0) Then
      Call PlatformCopy((Text + (Position * 2)), Item, (ItemLength * 2))
      Position = (Position + ItemLength)
    End If
  Next Index
  StringJoinElements = Text
End Function

'Returns Expression cut at every Delimiter into an array of Strings from 0, the delimiters left out (VB6:
'Split, measured 2026-12-13). Without a delimiter it is one space. The text is searched from the left, a
'found delimiter skipped whole, so n delimiters give n + 1 parts, empty ones included. Limit caps the count
'of parts, the last one holding the rest of the text unchanged; -1 is no limit. An empty Expression and a
'Limit of 0 give an array without elements (LBound 0, UBound -1), but an empty Delimiter always gives one
'part, the whole text. The lower bound is 0 also under Option Base 1 (VB6). Compare 0 (vbBinaryCompare) compares
'unit by unit, any other value as text (StringTextSplit; 0.0.296, VB6 measured 2026-12-22: Split("aXbxc", "x", -1,
'vbTextCompare) gives "a", "b", "c"). A compare value no locale has (StringTextLocale), then a Limit below -1, is
'error 5, checked before the delimiter is read (a Null delimiter is error 94 after it).
'Every error after that reaches the caller's statement (T38): the delimiter's (94 for Null, 13 for what is no
'text), no memory (7), more parts than a Long holds (6). Positions are LongLong, so a text past 2^31
'characters is cut right.
Public Function Split(ByVal Expression As String, Optional ByVal Delimiter As Variant, Optional ByVal Limit As Long = -1, Optional ByVal Compare As LongLong = 0) As String()
  Dim Separator As String
  Dim Length As LongLong
  Dim Count As Long
  Dim Found As LongLong
  Dim Locale As LongLong
  Dim Fault As Long

  If (Compare <> 0) Then
    Locale = StringTextLocale(Compare, Fault)
    If (Fault <> 0) Then Err.Raise Fault
  End If
  If (Limit < -1) Then Err.Raise 5
  On Error GoTo Failed
  If IsMissing(Delimiter) Then Separator = " " Else Separator = Delimiter
  Length = Len(Separator)
  If (Length = 0) Then
    Count = 1
  ElseIf ((Len(Expression) = 0) Or (Limit = 0)) Then
    Count = 0
  ElseIf (Compare <> 0) Then
    Fault = StringTextSplit(Split, Expression, Separator, Limit, Locale)
    If (Fault <> 0) Then Err.Raise Fault
    Exit Function
  Else
    Count = 1
    Found = InStr(1, Expression, Separator)
    Do While ((Found <> 0) And (Count <> Limit))
      Count = (Count + 1)
      Found = InStr((Found + Length), Expression, Separator)
    Loop
  End If
  ReDim Split(0 To (Count - 1))
  If (Count > 0) Then Call StringSplitFill(Split, Expression, Separator, Count)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Fills Parts (0 to Count - 1) with the pieces of Text between the first Count - 1 Separators, the last piece
'holding the rest of Text (Split). Without memory: error 7, for Split's statement.
Private Sub StringSplitFill(Parts() As String, ByVal Text As String, ByVal Separator As String, ByVal Count As Long)
  Dim Index As Long
  Dim Start As LongLong
  Dim Found As LongLong

  On Error GoTo Failed
  Start = 1
  For Index = 0 To (Count - 2)
    Found = InStr(Start, Text, Separator)
    Parts(Index) = Mid$(Text, Start, (Found - Start))
    Start = (Found + Len(Separator))
  Next Index
  Parts(Count - 1) = Mid$(Text, Start)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns the hex digits of a whole number (VB6: Hex$), upper case, without leading zeros ("0" for 0). A negative
'number shows Bits bits (8, 16, 32 or 64) in two's complement: its declared type's, or 64 for a number written
'or calculated (owner, 2026-12-10). Without memory: error 7.
Private Function StringHex(ByVal Number As LongLong, ByVal Bits As LongLong) As LongPtr
  StringHex = StringDigitsInBase(Number, Bits, 16)
  If (StringHex = 0) Then Err.Raise 7
End Function

'Returns the octal digits of a whole number (VB6: Oct$), as StringHex does the hex digits: a negative number
'shows Bits bits in two's complement (Oct$ of an Integer -1 is "177777", of a LongLong -1 22 digits).
Private Function StringOct(ByVal Number As LongLong, ByVal Bits As LongLong) As LongPtr
  StringOct = StringDigitsInBase(Number, Bits, 8)
  If (StringOct = 0) Then Err.Raise 7
End Function

'Returns the digits of a whole number in Base (8 or 16), for StringHex and StringOct: upper case, without
'leading zeros ("0" for 0); a negative number shows Bits bits (8, 16, 32 or 64) in two's complement. Without
'memory: 0 (the caller raises error 7, as for StringMake; a result has one digit at least).
Private Function StringDigitsInBase(ByVal Number As LongLong, ByVal Bits As LongLong, ByVal Base As Long) As LongPtr
  Dim Digits(0 To 21) As Integer
  Dim Units(0 To 21) As Integer
  Dim Count As Long
  Dim Rest As LongLong
  Dim Power As LongLong
  Dim Carry As LongLong
  Dim Digit As Long
  Dim Text As LongPtr
  Dim Index As Long

  Rest = Number
  If ((Rest < 0) And (Bits < 64)) Then
    Power = 1
    For Index = 1 To Bits
      Power = (Power * 2)
    Next Index
    Rest = (Rest + Power)
  End If
  'One digit at a time from the right; a negative rest is moved on as if it had no sign (2^64 / Base).
  If (Base = 16) Then Carry = 1152921504606846976 Else Carry = 2305843009213693952
  Do
    Digit = (Rest And (Base - 1))
    If (Digit < 10) Then Digits(Count) = (48 + Digit) Else Digits(Count) = (55 + Digit)
    Count = (Count + 1)
    Rest = ((Rest - Digit) \ Base)
    If (Rest < 0) Then Rest = (Rest + Carry)
    If (Rest = 0) Then Exit Do
  Loop
  For Index = 0 To (Count - 1)
    Units(Count - 1 - Index) = Digits(Index)
  Next Index
  Text = StringMake(Count)
  If (Text = 0) Then Exit Function
  Call PlatformCopy(Text, VarPtr(Units(0)), (Count * 2))
  StringDigitsInBase = Text
End Function

'Returns the hex digits of a Long128 (Hex$ of one), as StringHex does: a negative one shows its 128 bits in
'two's complement (32 digits). Without memory: error 7.
Private Function StringHexLong128(ByVal Number As Long128) As LongPtr
  StringHexLong128 = StringDigitsInBaseLong128(Number, 16)
  If (StringHexLong128 = 0) Then Err.Raise 7
End Function

'Returns the octal digits of a Long128 (Oct$ of one): a negative one shows its 128 bits (43 digits).
Private Function StringOctLong128(ByVal Number As Long128) As LongPtr
  StringOctLong128 = StringDigitsInBaseLong128(Number, 8)
  If (StringOctLong128 = 0) Then Err.Raise 7
End Function

'Returns the digits of a Long128 in Base (8 or 16), as StringDigitsInBase does in 64 bits; a negative number
'shows 128 bits in two's complement. Without memory: 0 (the caller raises error 7).
Private Function StringDigitsInBaseLong128(ByVal Number As Long128, ByVal Base As Long) As LongPtr
  Dim Digits(0 To 42) As Integer
  Dim Units(0 To 42) As Integer
  Dim Count As Long
  Dim Rest As Long128
  Dim Carry As Long128
  Dim Digit As Long
  Dim Text As LongPtr
  Dim Index As Long

  Rest = Number
  'One digit at a time from the right; a negative rest is moved on as if it had no sign (2^128 / Base).
  If (Base = 16) Then Carry = 21267647932558653966460912964485513216 Else Carry = 42535295865117307932921825928971026432
  Do
    Digit = (Rest And (Base - 1))
    If (Digit < 10) Then Digits(Count) = (48 + Digit) Else Digits(Count) = (55 + Digit)
    Count = (Count + 1)
    Rest = ((Rest - Digit) \ Base)
    If (Rest < 0) Then Rest = (Rest + Carry)
    If (Rest = 0) Then Exit Do
  Loop
  For Index = 0 To (Count - 1)
    Units(Count - 1 - Index) = Digits(Index)
  Next Index
  Text = StringMake(Count)
  If (Text = 0) Then Exit Function
  Call PlatformCopy(Text, VarPtr(Units(0)), (Count * 2))
  StringDigitsInBaseLong128 = Text
End Function

'VB6's Error(n) and Error$(n) (AddLibraryAliases; Error alone is Err.Description): the text of error n, read as
'a whole number where it is called (error 13, 94 or 6 there, as in VB6): "" for 0, "Application-defined or
'object-defined error" below 0, error 6 above 65535 or outside a Long (VB6, measured 2026-12-14).
Private Function StringErrorOf(ByVal Number As LongLong) As String
  If ((Number > 65535) Or (Number < (-2147483647 - 1))) Then Err.Raise 6
  If (Number < 0) Then
    StringErrorOf = "Application-defined or object-defined error"
  ElseIf (Number > 0) Then
    StringErrorOf = StringErrorText(Number)
  End If
  'Every number but 0 has a text: "" means a copy or StringErrorText failed without memory (its error 7
  'skipped only the statement).
  If ((Number <> 0) And (Len(StringErrorOf) = 0)) Then Err.Raise 7
End Function

'Returns the standard text of an error number (VB6's texts, measured 2026-12-10 for 1 to 65535): "" for 0,
'"Automation error" below 0, "Application-defined or object-defined error" for a number without a text of its
'own (Err.Description; owner, 2026-12-10: the text matches the number). Without memory: error 7 (each store
'below copies its text, and its error 7 skips only that statement; every number but 0 has a text).
Private Function StringErrorText(ByVal Number As LongLong) As String
  If (Number = 0) Then Exit Function
  If (Number < 0) Then
    StringErrorText = "Automation error"
    If (Len(StringErrorText) = 0) Then Err.Raise 7
    Exit Function
  End If
  Select Case Number
    Case 3
      StringErrorText = "Return without GoSub"
    Case 5
      StringErrorText = "Invalid procedure call or argument"
    Case 6
      StringErrorText = "Overflow"
    Case 7
      StringErrorText = "Out of memory"
    Case 9
      StringErrorText = "Subscript out of range"
    Case 10
      StringErrorText = "This array is fixed or temporarily locked"
    Case 11
      StringErrorText = "Division by zero"
    Case 13
      StringErrorText = "Type mismatch"
    Case 14
      StringErrorText = "Out of string space"
    Case 16
      StringErrorText = "Expression too complex"
    Case 17
      StringErrorText = "Can't perform requested operation"
    Case 18
      StringErrorText = "User interrupt occurred"
    Case 20
      StringErrorText = "Resume without error"
    Case 28
      StringErrorText = "Out of stack space"
    Case 35
      StringErrorText = "Sub or Function not defined"
    Case 47
      StringErrorText = "Too many DLL application clients"
    Case 48
      StringErrorText = "Error in loading DLL"
    Case 49
      StringErrorText = "Bad DLL calling convention"
    Case 51
      StringErrorText = "Internal error"
    Case 52
      StringErrorText = "Bad file name or number"
    Case 53
      StringErrorText = "File not found"
    Case 54
      StringErrorText = "Bad file mode"
    Case 55
      StringErrorText = "File already open"
    Case 57
      StringErrorText = "Device I/O error"
    Case 58
      StringErrorText = "File already exists"
    Case 59
      StringErrorText = "Bad record length"
    Case 61
      StringErrorText = "Disk full"
    Case 62
      StringErrorText = "Input past end of file"
    Case 63
      StringErrorText = "Bad record number"
    Case 67
      StringErrorText = "Too many files"
    Case 68
      StringErrorText = "Device unavailable"
    Case 70
      StringErrorText = "Permission denied"
    Case 71
      StringErrorText = "Disk not ready"
    Case 74
      StringErrorText = "Can't rename with different drive"
    Case 75
      StringErrorText = "Path/File access error"
    Case 76
      StringErrorText = "Path not found"
    Case 91
      StringErrorText = "Object variable or With block variable not set"
    Case 92
      StringErrorText = "For loop not initialized"
    Case 93
      StringErrorText = "Invalid pattern string"
    Case 94
      StringErrorText = "Invalid use of Null"
    Case 96
      StringErrorText = "Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports"
    Case 97
      StringErrorText = "Can not call friend function on object which is not an instance of defining class"
    Case 98
      StringErrorText = "A property or method call cannot include a reference to a private object, either as an argument or as a return value"
    Case 321
      StringErrorText = "Invalid file format"
    Case 322
      StringErrorText = "Can't create necessary temporary file"
    Case 325
      StringErrorText = "Invalid format in resource file"
    Case 380
      StringErrorText = "Invalid property value"
    Case 381
      StringErrorText = "Invalid property array index"
    Case 382
      StringErrorText = "Set not supported at runtime"
    Case 383
      StringErrorText = "Set not supported (read-only property)"
    Case 385
      StringErrorText = "Need property array index"
    Case 387
      StringErrorText = "Set not permitted"
    Case 393
      StringErrorText = "Get not supported at runtime"
    Case 394
      StringErrorText = "Get not supported (write-only property)"
    Case 422
      StringErrorText = "Property not found"
    Case 423
      StringErrorText = "Property or method not found"
    Case 424
      StringErrorText = "Object required"
    Case 429
      StringErrorText = "ActiveX component can't create object"
    Case 430
      StringErrorText = "Class does not support Automation or does not support expected interface"
    Case 432
      StringErrorText = "File name or class name not found during Automation operation"
    Case 438
      StringErrorText = "Object doesn't support this property or method"
    Case 440
      StringErrorText = "Automation error"
    Case 442
      StringErrorText = "Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference."
    Case 443
      StringErrorText = "Automation object does not have a default value"
    Case 445
      StringErrorText = "Object doesn't support this action"
    Case 446
      StringErrorText = "Object doesn't support named arguments"
    Case 447
      StringErrorText = "Object doesn't support current locale setting"
    Case 448
      StringErrorText = "Named argument not found"
    Case 449
      StringErrorText = "Argument not optional"
    Case 450
      StringErrorText = "Wrong number of arguments or invalid property assignment"
    Case 451
      StringErrorText = "Property let procedure not defined and property get procedure did not return an object"
    Case 452
      StringErrorText = "Invalid ordinal"
    Case 453
      StringErrorText = "Specified DLL function not found"
    Case 454
      StringErrorText = "Code resource not found"
    Case 455
      StringErrorText = "Code resource lock error"
    Case 457
      StringErrorText = "This key is already associated with an element of this collection"
    Case 458
      StringErrorText = "Variable uses an Automation type not supported in Visual Basic"
    Case 459
      StringErrorText = "Object or class does not support the set of events"
    Case 460
      StringErrorText = "Invalid clipboard format"
    Case 461
      StringErrorText = "Method or data member not found"
    Case 462
      StringErrorText = "The remote server machine does not exist or is unavailable"
    Case 463
      StringErrorText = "Class not registered on local machine"
    Case 481
      StringErrorText = "Invalid picture"
    Case 482
      StringErrorText = "Printer error"
    Case 735
      StringErrorText = "Can't save file to TEMP"
    Case 744
      StringErrorText = "Search text not found"
    Case 746
      StringErrorText = "Replacements too long"
    Case Else
      StringErrorText = "Application-defined or object-defined error"
  End Select
  If (Len(StringErrorText) = 0) Then Err.Raise 7
End Function

'Returns the Long a String reads as (VB6: CLng of a String), by the rules of StringToWhole, the same on every
'PC (VB6 uses the regional settings). Beyond a Long: error 6 (Overflow).
Private Function StringToLong(ByVal Text As LongPtr) As LongLong
  Dim Number As LongLong
  Dim Fault As Long

  Number = StringReadWhole(Text, Fault)
  If (Fault <> 0) Then Err.Raise Fault
  If ((Number < (-2147483647 - 1)) Or (Number > 2147483647)) Then Err.Raise 6
  StringToLong = Number
End Function

'Returns the whole number a String reads as (a String stored in a whole-number variable). The rules are the
'same on every PC (owner, 2026-12-09; VB6 uses the regional settings): spaces or tabs around, a sign (spaces
'may follow it), then decimal digits with "." as the decimal point and an exponent (E), rounded to even as
'VB6 does ("2.5" is 2), or &H and hex digits or &O and octal digits read as in a program (by their size,
'"&HFFFF" is -1; a type character %, & or && sets the size). Anything else is error 13 (VB6: Type mismatch),
'a number beyond a LongLong error 6 (Overflow); the compiler checks the variable's own range.
Private Function StringToWhole(ByVal Text As LongPtr) As LongLong
  Dim Fault As Long

  StringToWhole = StringReadWhole(Text, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns the Long128 a String reads as (a String stored in a Long128, CLng128 of one), by the rules of
'StringToWhole; beyond a Long128 error 6 (Overflow).
Private Function StringToLong128(ByVal Text As LongPtr) As Long128
  Dim Fault As Long

  StringToLong128 = StringReadScaled(Text, 0, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns the Currency a String reads as (a String stored in a Currency), as its whole number of 1/10000ths, by
'the rules of StringToWhole: its digits rounded half to even at the fourth place after the point (VB6, measured
'2026-12-11: "0.00025" is 0.0002, "0.000250001" 0.0003). Beyond a Currency: error 6 (Overflow); anything else
'StringToWhole refuses is error 13.
Private Function StringToCurrency(ByVal Text As LongPtr) As LongLong
  Dim Fault As Long
  Dim Units As Long128

  Units = StringReadScaled(Text, 4, Fault)
  If (Fault <> 0) Then Err.Raise Fault
  If ((Units < (-9223372036854775807 - 1)) Or (Units > 9223372036854775807)) Then Err.Raise 6
  StringToCurrency = Units
End Function

'Returns a Currency (Units: its whole number of 1/10000ths) as a new String, as VB6's CStr writes it but always
'with a point: the whole part, then the point and up to 4 digits without the zeros at the end ("-0.5",
'"922337203685477.5807", "100"), and a minus sign before a number below 0.
Private Function StringFromCurrency(ByVal Units As LongLong) As LongPtr
  Dim Digits(0 To 20) As Integer
  Dim Chars(0 To 22) As Integer
  Dim Count As Long
  Dim Places As Long
  Dim Rest As LongLong
  Dim Length As LongLong
  Dim Text As LongPtr
  Dim Index As Long

  'The digits from the last; the remainder keeps the sign of Units, so the smallest needs no negation.
  Rest = Units
  Do
    Digits(Count) = (48 + Abs(Rest Mod 10))
    Rest = (Rest \ 10)
    Count = (Count + 1)
  Loop While ((Rest <> 0) Or (Count < 5))
  'The places after the point: 4 without the zeros at the end.
  Places = 4
  Do While (Places > 0)
    If (Digits(4 - Places) <> 48) Then Exit Do
    Places = (Places - 1)
  Loop
  If (Units < 0) Then
    Chars(0) = 45
    Length = 1
  End If
  For Index = (Count - 1) To 4 Step -1
    Chars(Length) = Digits(Index)
    Length = (Length + 1)
  Next Index
  If (Places > 0) Then
    Chars(Length) = 46
    Length = (Length + 1)
    For Index = 3 To (4 - Places) Step -1
      Chars(Length) = Digits(Index)
      Length = (Length + 1)
    Next Index
  End If
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Chars(0)), (Length * 2))
  StringFromCurrency = Text
End Function

'Returns the Boolean a String reads as, -1 (True) or 0 (False): "True" or "False" in any case, spaces or
'tabs around, or a number (StringToDouble's rules), True when it is not 0 (VB6, measured 2026-12-20: "0.4" is True;
'until 0.0.279 the number was rounded to a whole one first, so "0.4" was False). Anything else is error 13.
Private Function StringToBoolean(ByVal Text As LongPtr) As Long
  Dim Fault As Long
  Dim First As LongLong
  Dim Last As LongLong
  Dim Word As Long

  First = 0
  Last = (StringLength(Text) - 1)
  Call StringTrimRange(Text, First, Last)
  Word = StringBooleanWord(Text, First, Last)
  If (Word = 1) Then
    StringToBoolean = -1
    Exit Function
  End If
  If (Word = 2) Then Exit Function
  If (StringReadFloat(Text, 53, -1074, 1023, Fault) <> 0) Then StringToBoolean = -1
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns 1 when the characters First to Last of Text are "True", 2 when "False", in any case, else 0.
Private Function StringBooleanWord(ByVal Text As LongPtr, ByVal First As LongLong, ByVal Last As LongLong) As Long
  Dim Count As LongLong

  Count = ((Last - First) + 1)
  If (Count = 4) Then
    If ((StringUnitAt(Text, First) Or 32) <> 116) Then Exit Function
    If ((StringUnitAt(Text, (First + 1)) Or 32) <> 114) Then Exit Function
    If ((StringUnitAt(Text, (First + 2)) Or 32) <> 117) Then Exit Function
    If ((StringUnitAt(Text, (First + 3)) Or 32) <> 101) Then Exit Function
    StringBooleanWord = 1
  ElseIf (Count = 5) Then
    If ((StringUnitAt(Text, First) Or 32) <> 102) Then Exit Function
    If ((StringUnitAt(Text, (First + 1)) Or 32) <> 97) Then Exit Function
    If ((StringUnitAt(Text, (First + 2)) Or 32) <> 108) Then Exit Function
    If ((StringUnitAt(Text, (First + 3)) Or 32) <> 115) Then Exit Function
    If ((StringUnitAt(Text, (First + 4)) Or 32) <> 101) Then Exit Function
    StringBooleanWord = 2
  End If
End Function

'Returns the UTF-16 unit at Index (0 is the first) of Text, 0 to 65535.
Private Function StringUnitAt(ByVal Text As LongPtr, ByVal Index As LongLong) As Long
  StringUnitAt = (PeekInteger(Text + (Index * 2)) And 65535)
End Function

'Moves First and Last (the range of characters to read) past the spaces and tabs at both ends.
Private Sub StringTrimRange(ByVal Text As LongPtr, ByRef First As LongLong, ByRef Last As LongLong)
  Do While (First <= Last)
    If Not StringIsSpace(StringUnitAt(Text, First)) Then Exit Do
    First = (First + 1)
  Loop
  Do While (Last >= First)
    If Not StringIsSpace(StringUnitAt(Text, Last)) Then Exit Do
    Last = (Last - 1)
  Loop
End Sub

'Tells whether a unit is a space or a tab.
Private Function StringIsSpace(ByVal Unit As Long) As Boolean
  StringIsSpace = ((Unit = 32) Or (Unit = 9))
End Function

'Returns the value of a decimal digit unit (48 to 57), or -1.
Private Function StringDigit(ByVal Unit As Long) As Long
  If ((Unit >= 48) And (Unit <= 57)) Then StringDigit = (Unit - 48) Else StringDigit = -1
End Function

'Reads a String as a whole number (StringToWhole's rules). Returns the value, or sets Fault to 13 or 6 (beyond a
'LongLong).
Private Function StringReadWhole(ByVal Text As LongPtr, ByRef Fault As Long) As LongLong
  Dim Value As Long128

  Value = StringReadScaled(Text, 0, Fault)
  If (Fault <> 0) Then Exit Function
  If ((Value < (-9223372036854775807 - 1)) Or (Value > 9223372036854775807)) Then
    Fault = 6
    Exit Function
  End If
  StringReadWhole = Value
End Function

'Reads a String by StringToWhole's rules as a whole number of 1/10^Scale ths (Scale 4: a Currency's 1/10000ths),
'rounded half to even on its digits, in 128 bits (the caller checks its own range). Returns the value, or sets
'Fault to 13 or 6 (beyond a Long128; &H and &O numbers beyond 64 bits).
Private Function StringReadScaled(ByVal Text As LongPtr, ByVal Scale As Long, ByRef Fault As Long) As Long128
  Dim First As LongLong
  Dim Last As LongLong
  Dim Negative As Boolean
  Dim Unit As Long
  Dim Value As LongLong
  Dim Power As Long

  Fault = 13
  First = 0
  Last = (StringLength(Text) - 1)
  Call StringTrimRange(Text, First, Last)
  If (First > Last) Then Exit Function
  Unit = StringUnitAt(Text, First)
  If ((Unit = 43) Or (Unit = 45)) Then
    Negative = (Unit = 45)
    First = (First + 1)
    Do While (First <= Last)
      If Not StringIsSpace(StringUnitAt(Text, First)) Then Exit Do
      First = (First + 1)
    Loop
    If (First > Last) Then Exit Function
  End If
  If (StringUnitAt(Text, First) = 38) Then
    Value = StringReadBased(Text, First, Last, Negative, Fault)
    If (Fault <> 0) Then Exit Function
    For Power = 1 To Scale
      If ((Value > 922337203685477580) Or (Value < -922337203685477580)) Then
        Fault = 6
        Exit Function
      End If
      Value = (Value * 10)
    Next Power
    StringReadScaled = Value
  Else
    StringReadScaled = StringReadDecimal(Text, First, Last, Negative, Scale, Fault)
  End If
End Function

'Reads a String as a Decimal (CDec of text, VB6 measured 2026-12-19) by StringToWhole's rules: returns its digits
'as a whole number of at most 96 bits, with the sign, and sets Scale to how many of them come after the point (0
'to 28). That is as many as the text's digits need (zeros at the end left out, as VB6 does), at most 28; when the
'number does not fit 96 bits at those places, one place fewer, and so on, each time rounded half to even from
'the text's own digits. No number: error 13; too large for a Decimal: error 6.
Public Function StringToDecimal(ByVal Text As String, ByRef Scale As Long) As Long128
  Dim Fault As Long
  Dim Value As Long128

  Scale = StringDecimalPlaces(StrPtr(Text))
  Do
    Value = StringReadScaled(StrPtr(Text), Scale, Fault)
    If (Fault = 13) Then Err.Raise 13
    If (Fault = 0) Then
      If ((Value <= 79228162514264337593543950335) And (Value >= -79228162514264337593543950335)) Then Exit Do
    End If
    If (Scale = 0) Then Err.Raise 6
    Scale = (Scale - 1)
  Loop
  StringToDecimal = Value
End Function

'Returns how many places after the point the digits of a number in text need (StringToDecimal): its digits after
'the point without the zeros at the end, less its exponent, from 0 to 28 (0 for &H and &O numbers). Text that is
'no number gives any count; StringReadScaled finds it out.
Private Function StringDecimalPlaces(ByVal Text As LongPtr) As Long
  Dim First As LongLong
  Dim Last As LongLong
  Dim Unit As Long
  Dim Digit As Long
  Dim Count As LongLong
  Dim Needed As LongLong
  Dim Exponent As LongLong
  Dim ExponentNegative As Boolean

  First = 0
  Last = (StringLength(Text) - 1)
  Call StringTrimRange(Text, First, Last)
  If (First > Last) Then Exit Function
  Unit = StringUnitAt(Text, First)
  If ((Unit = 43) Or (Unit = 45)) Then
    First = (First + 1)
    Do While (First <= Last)
      If Not StringIsSpace(StringUnitAt(Text, First)) Then Exit Do
      First = (First + 1)
    Loop
    If (First > Last) Then Exit Function
  End If
  If (StringUnitAt(Text, First) = 38) Then Exit Function
  Do While (First <= Last)
    If (StringDigit(StringUnitAt(Text, First)) < 0) Then Exit Do
    First = (First + 1)
  Loop
  If (First <= Last) Then
    If (StringUnitAt(Text, First) = 46) Then
      First = (First + 1)
      Do While (First <= Last)
        Digit = StringDigit(StringUnitAt(Text, First))
        If (Digit < 0) Then Exit Do
        Count = (Count + 1)
        If (Digit <> 0) Then Needed = Count
        First = (First + 1)
      Loop
    End If
  End If
  If (First < Last) Then
    If ((StringUnitAt(Text, First) Or 32) = 101) Then
      First = (First + 1)
      Unit = StringUnitAt(Text, First)
      If ((Unit = 43) Or (Unit = 45)) Then
        ExponentNegative = (Unit = 45)
        First = (First + 1)
      End If
      Do While (First <= Last)
        Digit = StringDigit(StringUnitAt(Text, First))
        If (Digit < 0) Then Exit Do
        If (Exponent < 1000000000) Then Exponent = ((Exponent * 10) + Digit)
        First = (First + 1)
      Loop
      If ExponentNegative Then Exponent = -Exponent
    End If
  End If
  Needed = (Needed - Exponent)
  If (Needed > 28) Then
    StringDecimalPlaces = 28
  ElseIf (Needed > 0) Then
    StringDecimalPlaces = Needed
  End If
End Function

'Reads &H or &O digits with a type character (First at the &) as a program does, by their size, and the sign
'before them. Returns the value and sets Fault to 0, or leaves it 13 (no such number) or sets 6 (too large).
'The value is gathered in two halves of 32 bits, so nothing overflows on the way.
Private Function StringReadBased(ByVal Text As LongPtr, ByVal First As LongLong, ByVal Last As LongLong, ByVal Negative As Boolean, ByRef Fault As Long) As LongLong
  Dim Base As Long
  Dim Digit As Long
  Dim Unit As Long
  Dim High As LongLong
  Dim Low As LongLong
  Dim Count As Long
  Dim Bits As Long
  Dim Value As LongLong

  If ((Last - First) < 2) Then Exit Function
  Unit = (StringUnitAt(Text, (First + 1)) Or 32)
  If (Unit = 104) Then
    Base = 16
  ElseIf (Unit = 111) Then
    Base = 8
  Else
    Exit Function
  End If
  'The type character: && (64 bits), & (32), % (16).
  If (StringUnitAt(Text, Last) = 38) Then
    If (StringUnitAt(Text, (Last - 1)) = 38) Then
      Bits = 64
      Last = (Last - 2)
    Else
      Bits = 32
      Last = (Last - 1)
    End If
  ElseIf (StringUnitAt(Text, Last) = 37) Then
    Bits = 16
    Last = (Last - 1)
  End If
  First = (First + 2)
  Do While (First <= Last)
    Unit = StringUnitAt(Text, First)
    Digit = StringDigit(Unit)
    If ((Digit < 0) And (Base = 16)) Then
      If (((Unit Or 32) >= 97) And ((Unit Or 32) <= 102)) Then Digit = ((Unit Or 32) - 87)
    End If
    If ((Digit < 0) Or (Digit >= Base)) Then Exit Function
    Low = ((Low * Base) + Digit)
    High = ((High * Base) + (Low \ 4294967296))
    Low = (Low Mod 4294967296)
    If (High >= 4294967296) Then
      Fault = 6
      Exit Function
    End If
    Count = (Count + 1)
    First = (First + 1)
  Loop
  If (Count = 0) Then Exit Function
  'The size: the type character's, else the smallest of 16, 32 and 64 bits that holds it.
  If (Bits = 0) Then
    If ((High = 0) And (Low <= 65535)) Then
      Bits = 16
    ElseIf (High = 0) Then
      Bits = 32
    Else
      Bits = 64
    End If
  ElseIf (Bits = 16) Then
    If ((High <> 0) Or (Low > 65535)) Then
      Fault = 6
      Exit Function
    End If
  ElseIf (Bits = 32) Then
    If (High <> 0) Then
      Fault = 6
      Exit Function
    End If
  End If
  If (Bits = 16) Then
    If (Low > 32767) Then Value = (Low - 65536) Else Value = Low
  ElseIf (Bits = 32) Then
    If (Low > 2147483647) Then Value = (Low - 4294967296) Else Value = Low
  ElseIf (High > 2147483647) Then
    Value = (((High - 4294967296) * 4294967296) + Low)
  Else
    Value = ((High * 4294967296) + Low)
  End If
  If Negative Then
    If (Value = (-9223372036854775807 - 1)) Then
      Fault = 6
      Exit Function
    End If
    Value = -Value
  End If
  Fault = 0
  StringReadBased = Value
End Function

'Reads decimal digits with "." and an exponent (First at the first digit or the point), times 10^Scale,
'rounded to even, with the sign, in 128 bits. Returns the value and sets Fault to 0, or leaves it 13 (no such
'number) or sets 6 (beyond a Long128). Before a digit is added the value is compared with a tenth of the
'limit, so nothing overflows on the way.
Private Function StringReadDecimal(ByVal Text As LongPtr, ByVal First As LongLong, ByVal Last As LongLong, ByVal Negative As Boolean, ByVal Scale As Long, ByRef Fault As Long) As Long128
  Dim IntStart As LongLong
  Dim IntCount As LongLong
  Dim FracStart As LongLong
  Dim FracCount As LongLong
  Dim Exponent As LongLong
  Dim ExponentNegative As Boolean
  Dim ExponentDigits As Long
  Dim Unit As Long
  Dim Digit As Long
  Dim Place As LongLong
  Dim Total As LongLong
  Dim Index As LongLong
  Dim Value As Long128
  Dim RoundDigit As Long
  Dim RestNonZero As Boolean
  Dim Up As Boolean

  IntStart = First
  Do While (First <= Last)
    If (StringDigit(StringUnitAt(Text, First)) < 0) Then Exit Do
    First = (First + 1)
  Loop
  IntCount = (First - IntStart)
  FracStart = First
  If (First <= Last) Then
    If (StringUnitAt(Text, First) = 46) Then
      First = (First + 1)
      FracStart = First
      Do While (First <= Last)
        If (StringDigit(StringUnitAt(Text, First)) < 0) Then Exit Do
        First = (First + 1)
      Loop
      FracCount = (First - FracStart)
    End If
  End If
  If ((IntCount + FracCount) = 0) Then Exit Function
  If (First <= Last) Then
    'The exponent: E, a sign, digits (beyond 9 digits it only says "very large" or "very small").
    If ((StringUnitAt(Text, First) Or 32) <> 101) Then Exit Function
    First = (First + 1)
    If (First > Last) Then Exit Function
    Unit = StringUnitAt(Text, First)
    If ((Unit = 43) Or (Unit = 45)) Then
      ExponentNegative = (Unit = 45)
      First = (First + 1)
    End If
    If (First > Last) Then Exit Function
    Do While (First <= Last)
      Digit = StringDigit(StringUnitAt(Text, First))
      If (Digit < 0) Then Exit Function
      If (Exponent < 1000000000) Then Exponent = ((Exponent * 10) + Digit)
      ExponentDigits = (ExponentDigits + 1)
      First = (First + 1)
    Loop
    If ExponentNegative Then Exponent = -Exponent
  End If
  'Place: how many of the digits (those before the point, then those after) come before the point now.
  Total = (IntCount + FracCount)
  Place = (IntCount + Exponent + Scale)
  Fault = 0
  Index = 0
  Do While (Index < Place)
    If (Index < Total) Then Digit = StringDigitAt(Text, IntStart, IntCount, FracStart, Index) Else Digit = 0
    If ((Index >= Total) And (Value = 0)) Then Exit Do
    If Negative Then
      If ((Value < -17014118346046923173168730371588410572) Or ((Value = -17014118346046923173168730371588410572) And (Digit > 8))) Then
        Fault = 6
        Exit Function
      End If
      Value = ((Value * 10) - Digit)
    Else
      If ((Value > 17014118346046923173168730371588410572) Or ((Value = 17014118346046923173168730371588410572) And (Digit > 7))) Then
        Fault = 6
        Exit Function
      End If
      Value = ((Value * 10) + Digit)
    End If
    Index = (Index + 1)
  Loop
  'Rounding: by the first digit after the point, to even when it is a 5 with nothing after it.
  If ((Place >= 0) And (Place < Total)) Then
    RoundDigit = StringDigitAt(Text, IntStart, IntCount, FracStart, Place)
    For Index = (Place + 1) To (Total - 1)
      If (StringDigitAt(Text, IntStart, IntCount, FracStart, Index) <> 0) Then
        RestNonZero = True
        Exit For
      End If
    Next Index
    If (RoundDigit > 5) Then
      Up = True
    ElseIf (RoundDigit = 5) Then
      Up = (RestNonZero Or ((Value And 1) <> 0))
    End If
    If Up Then
      If Negative Then
        If (Value = (-170141183460469231731687303715884105727 - 1)) Then
          Fault = 6
          Exit Function
        End If
        Value = (Value - 1)
      Else
        If (Value = 170141183460469231731687303715884105727) Then
          Fault = 6
          Exit Function
        End If
        Value = (Value + 1)
      End If
    End If
  End If
  StringReadDecimal = Value
End Function

'Returns the digit at Index of a decimal number's digits: those before its point (IntCount from IntStart),
'then those after it (from FracStart).
Private Function StringDigitAt(ByVal Text As LongPtr, ByVal IntStart As LongLong, ByVal IntCount As LongLong, ByVal FracStart As LongLong, ByVal Index As LongLong) As Long
  If (Index < IntCount) Then
    StringDigitAt = StringDigit(StringUnitAt(Text, (IntStart + Index)))
  Else
    StringDigitAt = StringDigit(StringUnitAt(Text, (FracStart + (Index - IntCount))))
  End If
End Function

'Returns a Double as a new String as VB6's CStr and & write it (StringFromFloat, 15 significant digits).
'Without memory: error 7 (StringFromFloat's skips only the statement; its text is never "").
Private Function StringFromDouble(ByVal Number As Double) As LongPtr
  StringFromDouble = StringFromFloat(Number, 15)
  If (StringFromDouble = 0) Then Err.Raise 7
End Function

'Returns a Single as a new String as VB6's CStr and & write it (StringFromFloat, 7 significant digits).
'Without memory: error 7, as StringFromDouble.
Private Function StringFromSingle(ByVal Number As Single) As LongPtr
  Dim Wide As Double

  Wide = Number
  StringFromSingle = StringFromFloat(Wide, 7)
  If (StringFromSingle = 0) Then Err.Raise 7
End Function

'Returns a floating-point number as a new String the way VB6 writes it (measured 2026-12-10), but always with
'"." as the decimal point (owner, 2026-12-10): its exact value rounded to Precision significant digits, halves
'away from zero, without the zeros at the end; "E" and a power of ten with a sign and at least two digits
'(1E+15, 1.5E-07) from 10^Precision up, and below 1 when the digits would reach past Precision places after the
'point (0.000000000000001 but 1.5E-15). Zero (also -0) is "0"; VB6's texts for the infinities and NaN.
'The digits come from StringFloatDigits.
Private Function StringFromFloat(ByVal Number As Double, ByVal Precision As Long) As LongPtr
  Dim Significand As LongLong
  Dim Bits As LongLong
  Dim Negative As Boolean
  Dim Field As LongLong
  Dim Mantissa As LongLong
  Dim Index As Long
  Dim Exponent As Long
  Dim Digits(0 To 16) As Long
  Dim Used As Long
  Dim Units(0 To 39) As Integer
  Dim Length As Long
  Dim Text As LongPtr

  Call PlatformCopy(VarPtr(Bits), VarPtr(Number), 8)
  Negative = (Bits < 0)
  Bits = (Bits And 9223372036854775807)
  Field = (Bits \ 4503599627370496)
  Mantissa = (Bits And 4503599627370495)
  If (Field = 2047) Then
    StringFromFloat = StringFloatSpecial(Negative, Mantissa)
    Exit Function
  End If
  If ((Field = 0) And (Mantissa = 0)) Then
    Units(0) = 48
    Length = 1
  Else
    Call StringFloatDigits(Field, Mantissa, Precision, Significand, Used, Exponent)
    For Index = (Used - 1) To 0 Step -1
      Digits(Index) = (Significand Mod 10)
      Significand = (Significand \ 10)
    Next Index
    If Negative Then
      Units(0) = 45
      Length = 1
    End If
    If ((Exponent >= Precision) Or ((Exponent < 0) And (((-Exponent - 1) + Used) > Precision))) Then
      Units(Length) = (48 + Digits(0))
      Length = (Length + 1)
      If (Used > 1) Then
        Units(Length) = 46
        Length = (Length + 1)
        For Index = 1 To (Used - 1)
          Units(Length) = (48 + Digits(Index))
          Length = (Length + 1)
        Next Index
      End If
      Units(Length) = 69
      If (Exponent < 0) Then Units(Length + 1) = 45 Else Units(Length + 1) = 43
      Length = (Length + 2)
      If (Exponent < 0) Then Exponent = -Exponent
      If (Exponent >= 100) Then
        Units(Length) = (48 + (Exponent \ 100))
        Length = (Length + 1)
      End If
      Units(Length) = (48 + ((Exponent \ 10) Mod 10))
      Units(Length + 1) = (48 + (Exponent Mod 10))
      Length = (Length + 2)
    ElseIf (Exponent >= 0) Then
      For Index = 0 To Exponent
        If (Index < Used) Then Units(Length) = (48 + Digits(Index)) Else Units(Length) = 48
        Length = (Length + 1)
      Next Index
      If (Used > (Exponent + 1)) Then
        Units(Length) = 46
        Length = (Length + 1)
        For Index = (Exponent + 1) To (Used - 1)
          Units(Length) = (48 + Digits(Index))
          Length = (Length + 1)
        Next Index
      End If
    Else
      Units(Length) = 48
      Units(Length + 1) = 46
      Length = (Length + 2)
      For Index = 1 To (-Exponent - 1)
        Units(Length) = 48
        Length = (Length + 1)
      Next Index
      For Index = 0 To (Used - 1)
        Units(Length) = (48 + Digits(Index))
        Length = (Length + 1)
      Next Index
    End If
  End If
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Units(0)), (Length * 2))
  StringFromFloat = Text
End Function

'Works out a finite floating-point number that is not 0 (Field: its exponent's bits, Mantissa: its 52 bits) to
'Precision significant digits, as StringFromFloat writes it: its exact value rounded, halves away from zero.
'Significand gets the digits as a whole number without the zeros at the end, Used how many digits it has, and
'Exponent the power of ten of the first. The exact value is worked out in decimal: the 53 bits times 2^Power,
'or times 5^-Power with the point moved, in limbs of 9 digits, so no digit is guessed.
'Gives a Double's significant digits as CStr writes them (15; without zeros at either end, "" for zero), its
'point (the value is 0.Digits times 10 ^ Point) and its sign, without writing it as text (Format). Returns False
'for an infinity or NaN, which have no digits. Without memory: error 7.
Public Function StringDoubleDigits(ByVal Number As Double, ByRef Digits As String, ByRef Point As Long, ByRef Negative As Boolean) As Boolean
  Dim Bits As LongLong
  Dim Field As LongLong
  Dim Mantissa As LongLong
  Dim Significand As LongLong
  Dim Used As Long
  Dim Exponent As Long

  Call PlatformCopy(VarPtr(Bits), VarPtr(Number), 8)
  Negative = (Bits < 0)
  Bits = (Bits And 9223372036854775807)
  Field = (Bits \ 4503599627370496)
  Mantissa = (Bits And 4503599627370495)
  If (Field = 2047) Then Exit Function
  StringDoubleDigits = True
  If ((Field = 0) And (Mantissa = 0)) Then
    Digits = ""
    Point = 0
    Negative = False
    Exit Function
  End If
  Call StringFloatDigits(Field, Mantissa, 15, Significand, Used, Exponent)
  Digits = ""
  Digits = CStr(Significand)
  If (Len(Digits) = 0) Then Err.Raise 7
  Point = (Exponent + 1)
End Function

'Gives a floating-point number's first Precision (15 or 7) significant digits, rounded halves away from zero,
'without the zeros at the end: Significand holds them (Used of them), Exponent is the power of ten of the first.
'Field and Mantissa are the number's bits (not 0, not an infinity or NaN). The fast way first; the exact way
'when the fast one cannot be certain (0.0.163; measured 2026-12-14: the exact way took 150 to 230 ns a number,
'and 2 to 10 microseconds for very large or small ones, VB6 120 to 150 ns; the fast way 80 to 125 ns).
Private Sub StringFloatDigits(ByVal Field As LongLong, ByVal Mantissa As LongLong, ByVal Precision As Long, ByRef Significand As LongLong, ByRef Used As Long, ByRef Exponent As Long)
  If StringFloatDigitsFast(Field, Mantissa, Precision, Significand, Used, Exponent) Then Exit Sub
  Call StringFloatDigitsExact(Field, Mantissa, Precision, Significand, Used, Exponent)
End Sub

'Gives the product of two Doubles exactly, as High + Low (Dekker's product, no fused multiply-add).
Private Sub StringTwoProduct(ByVal First As Double, ByVal Other As Double, ByRef High As Double, ByRef Low As Double)
  Dim Big As Double
  Dim FirstHigh As Double
  Dim FirstLow As Double
  Dim SecondHigh As Double
  Dim SecondLow As Double

  High = (First * Other)
  Big = (134217729# * First)
  FirstHigh = (Big - (Big - First))
  FirstLow = (First - FirstHigh)
  Big = (134217729# * Other)
  SecondHigh = (Big - (Big - Other))
  SecondLow = (Other - SecondHigh)
  Low = (((((FirstHigh * SecondHigh) - High) + (FirstHigh * SecondLow)) + (FirstLow * SecondHigh)) + (FirstLow * SecondLow))
End Sub

'Makes the table of powers of ten (10^-330 to 10^345) as two Doubles and a power of two each: one step of times
'or divided by 10 at a time, each exact to about 2^-105, so an entry is within about 2^-96 of the true power.
Private Sub StringFloatPowersMake()
  Dim Index As Long
  Dim High As Double
  Dim Low As Double
  Dim Shift As Long
  Dim Product As Double
  Dim Excess As Double
  Dim Quotient As Double
  Dim Rest As Double
  Dim Sum As Double

  FloatPowerHigh(330) = 1
  FloatPowerLow(330) = 0
  FloatPowerShift(330) = 0
  High = 1
  Low = 0
  Shift = 0
  For Index = 1 To 345
    Call StringTwoProduct(High, 10#, Product, Excess)
    Excess = (Excess + (Low * 10#))
    Sum = (Product + Excess)
    Low = (Excess - (Sum - Product))
    High = Sum
    If (High >= 16#) Then
      High = (High / 16#)
      Low = (Low / 16#)
      Shift = (Shift + 4)
    End If
    FloatPowerHigh(330 + Index) = High
    FloatPowerLow(330 + Index) = Low
    FloatPowerShift(330 + Index) = Shift
  Next Index
  High = 1
  Low = 0
  Shift = 0
  For Index = 1 To 330
    Quotient = (High / 10#)
    Call StringTwoProduct(Quotient, 10#, Product, Excess)
    Rest = ((((High - Product) - Excess) + Low) / 10#)
    Sum = (Quotient + Rest)
    Low = (Rest - (Sum - Quotient))
    High = Sum
    If (High < 1#) Then
      High = (High * 16#)
      Low = (Low * 16#)
      Shift = (Shift - 4)
    End If
    FloatPowerHigh(330 - Index) = High
    FloatPowerLow(330 - Index) = Low
    FloatPowerShift(330 - Index) = Shift
  Next Index
  FloatPowersReady = True
End Sub

'StringFloatDigits the fast way: the number times a power of ten held in two Doubles (about 100 bits, within
'about 1E-14 of the true product), so its Precision digits and their rounding are certain unless the rest is
'within 1E-9 of a half (an exact half among them), or the power is outside the table; then it returns False
'and the exact way decides. Its rounding to a whole number needs fewer than 16 digits (below 2^52).
Private Function StringFloatDigitsFast(ByVal Field As LongLong, ByVal Mantissa As LongLong, ByVal Precision As Long, ByRef Significand As LongLong, ByRef Used As Long, ByRef Exponent As Long) As Boolean
  Dim Power As Long
  Dim Bits As Long
  Dim Log2 As Long
  Dim Estimate As Long
  Dim Scale As Long
  Dim Index As Long
  Dim Count As Long
  Dim Two As Double
  Dim Whole As Double
  Dim High As Double
  Dim Low As Double
  Dim Sum As Double
  Dim Top As Double
  Dim Nearest As Double
  Dim Rest As Double
  Dim Attempt As Long
  Dim Digits As LongLong

  If (Precision > 15) Then Exit Function
  If Not FloatPowersReady Then Call StringFloatPowersMake
  If (Field = 0) Then
    Power = -1074
    Bits = 0
    Digits = Mantissa
    Do While (Digits > 0)
      Bits = (Bits + 1)
      Digits = (Digits \ 2)
    Loop
  Else
    Mantissa = (Mantissa + 4503599627370496)
    Power = (Field - 1075)
    Bits = 53
  End If
  Whole = Mantissa
  Top = 1
  For Index = 1 To Precision
    Top = (Top * 10#)
  Next Index
  'The power of ten of the first digit is Estimate or one more: floor(Log2 * log10(2)), with 78913 / 2^18.
  Log2 = ((Bits - 1) + Power)
  If (Log2 >= 0) Then
    Estimate = ((Log2 * 78913) \ 262144)
  Else
    Estimate = -((((-Log2) * 78913) + 262143) \ 262144)
  End If
  For Attempt = 1 To 3
    Scale = ((Precision - 1) - Estimate)
    If ((Scale < -330) Or (Scale > 345)) Then Exit Function
    Index = (Scale + 330)
    Call StringTwoProduct(Whole, FloatPowerHigh(Index), High, Low)
    Low = (Low + (Whole * FloatPowerLow(Index)))
    Count = (FloatPowerShift(Index) + Power)
    Two = 1
    If (Count > 0) Then
      For Index = 1 To Count
        Two = (Two * 2#)
      Next Index
    Else
      For Index = 1 To -Count
        Two = (Two * 0.5)
      Next Index
    End If
    High = (High * Two)
    Low = (Low * Two)
    Sum = (High + Low)
    Low = (Low - (Sum - High))
    High = Sum
    If (High >= Top) Then
      Estimate = (Estimate + 1)
    ElseIf ((High * 10#) < Top) Then
      Estimate = (Estimate - 1)
    Else
      Exit For
    End If
  Next Attempt
  If (Attempt > 3) Then Exit Function
  'High + Low is the number times 10^Scale: round to a whole number, halves away from zero.
  Nearest = ((High + 4503599627370496#) - 4503599627370496#)
  Rest = ((High - Nearest) + Low)
  If ((Rest > 0.499999999) And (Rest < 0.500000001)) Then Exit Function
  If ((Rest > -0.500000001) And (Rest < -0.499999999)) Then Exit Function
  If (Rest > 0.5) Then
    Nearest = (Nearest + 1)
  ElseIf (Rest < -0.5) Then
    Nearest = (Nearest - 1)
  End If
  If (Nearest >= Top) Then
    Nearest = (Top / 10#)
    Estimate = (Estimate + 1)
  End If
  Digits = Nearest
  Used = Precision
  Do While (Used > 1)
    If ((Digits Mod 10) <> 0) Then Exit Do
    Digits = (Digits \ 10)
    Used = (Used - 1)
  Loop
  Significand = Digits
  Exponent = Estimate
  StringFloatDigitsFast = True
End Function

'The exact way of StringFloatDigits: the number's exact value in limbs of nine digits.
Private Sub StringFloatDigitsExact(ByVal Field As LongLong, ByVal Mantissa As LongLong, ByVal Precision As Long, ByRef Significand As LongLong, ByRef Used As Long, ByRef Exponent As Long)
  Dim Power As Long
  Dim Limbs(0 To 89) As LongLong
  Dim Count As Long
  Dim Point As Long
  Dim Rest As Long
  Dim Factor As LongLong
  Dim Steps As Long
  Dim Carry As LongLong
  Dim Value As LongLong
  Dim Index As Long
  Dim Tens(0 To 9) As LongLong
  Dim TopDigits As Long
  Dim Total As Long
  Dim Digits(0 To 16) As Long
  Dim Position As Long
  Dim Span As Long
  Dim Place As Long

  If (Field = 0) Then
    Power = -1074
  Else
    Mantissa = (Mantissa + 4503599627370496)
    Power = (Field - 1075)
  End If
  Tens(0) = 1
  For Index = 1 To 9
    Tens(Index) = (Tens(Index - 1) * 10)
  Next Index
  Limbs(0) = (Mantissa Mod 1000000000)
  Limbs(1) = (Mantissa \ 1000000000)
  If (Limbs(1) = 0) Then Count = 1 Else Count = 2
  'Times 2^Power (2^29 at a time) or 5^-Power (5^13 at a time): a limb times the factor fits a LongLong.
  If (Power < 0) Then
    Point = Power
    Rest = -Power
  Else
    Rest = Power
  End If
  Do While (Rest > 0)
    If (Power > 0) Then
      If (Rest >= 29) Then Steps = 29 Else Steps = Rest
      Factor = 1
      For Index = 1 To Steps
        Factor = (Factor * 2)
      Next Index
    Else
      If (Rest >= 13) Then Steps = 13 Else Steps = Rest
      Factor = 1
      For Index = 1 To Steps
        Factor = (Factor * 5)
      Next Index
    End If
    Carry = 0
    For Index = 0 To (Count - 1)
      Value = ((Limbs(Index) * Factor) + Carry)
      Limbs(Index) = (Value Mod 1000000000)
      Carry = (Value \ 1000000000)
    Next Index
    Do While (Carry > 0)
      Limbs(Count) = (Carry Mod 1000000000)
      Carry = (Carry \ 1000000000)
      Count = (Count + 1)
    Loop
    Rest = (Rest - Steps)
  Loop
  'The digits: the highest limb has 1 to 9, every other 9. Exponent: the power of ten of the first digit.
  TopDigits = 1
  Do While (TopDigits < 9)
    If (Limbs(Count - 1) < Tens(TopDigits)) Then Exit Do
    TopDigits = (TopDigits + 1)
  Loop
  Total = (TopDigits + (9 * (Count - 1)))
  Exponent = ((Total - 1) + Point)
  Used = (Precision + 1)
  If (Used > Total) Then Used = Total
  'Each limb's digits taken from the right, by 10 (a division by a constant is a multiplication): the highest
  'limb has TopDigits of them, every other 9; only the first Used are kept.
  Index = 0
  Position = (Count - 1)
  Span = TopDigits
  Do While (Index < Used)
    Value = Limbs(Position)
    For Place = (Span - 1) To 0 Step -1
      If ((Index + Place) <= 16) Then Digits(Index + Place) = (Value Mod 10)
      Value = (Value \ 10)
    Next Place
    Index = (Index + Span)
    Position = (Position - 1)
    Span = 9
  Loop
  'Rounded to Precision digits, a 5 up (away from zero, VB6); all nines become 1 and a power of ten more.
  If (Used > Precision) Then
    Used = Precision
    If (Digits(Precision) >= 5) Then
      Index = (Precision - 1)
      Do
        If (Digits(Index) < 9) Then
          Digits(Index) = (Digits(Index) + 1)
          Exit Do
        End If
        Digits(Index) = 0
        If (Index = 0) Then
          Digits(0) = 1
          Exponent = (Exponent + 1)
          Exit Do
        End If
        Index = (Index - 1)
      Loop
    End If
  End If
  Do While (Used > 1)
    If (Digits(Used - 1) <> 0) Then Exit Do
    Used = (Used - 1)
  Loop
  Significand = 0
  For Index = 0 To (Used - 1)
    Significand = ((Significand * 10) + Digits(Index))
  Next Index
End Sub

'Returns a Double rounded to Decimals places after the point (Round of a Double; VB6: Round). With no places,
'its exact value to a whole number, halves to even, as VB6 does (Round(2.5) is 2, Round(3.5) is 4). With
'places, the number as CStr shows it (15 significant digits), halves away from zero: Round(2.345, 2) is 2.35
'and Round(0.125, 2) is 0.13 (owner, 2026-12-10; VB6 itself is not consistent there). Decimals below 0 or above
'22 is error 5 (Invalid procedure call, VB6).
Private Function StringRoundDouble(ByVal Number As Double, Optional ByVal Decimals As Long = 0) As Double
  If ((Decimals < 0) Or (Decimals > 22)) Then Err.Raise 5
  If (Decimals = 0) Then
    StringRoundDouble = StringRoundEven(Number)
  Else
    StringRoundDouble = StringRoundPlaces(Number, Decimals, 15)
  End If
End Function

'Returns a Date rounded as a Double (Round of a Date: a Date, VB6). Its errors are raised here, so the caller's
'statement fails: Decimals outside 0 to 22 error 5, a result outside the dates 6 (VB6 keeps that one).
Private Function StringRoundDate(ByVal Number As Date, Optional ByVal Decimals As Long = 0) As Date
  Dim Result As Double

  If ((Decimals < 0) Or (Decimals > 22)) Then Err.Raise 5
  Result = StringRoundDouble(Number, Decimals)
  If ((Result <= -657435) Or (Result >= 2958466)) Then Err.Raise 6
  StringRoundDate = Result
End Function

'Returns a Single rounded to Decimals places after the point (Round of a Single): StringRoundDouble's rules, with
'the 7 significant digits CStr shows of a Single.
Private Function StringRoundSingle(ByVal Number As Single, Optional ByVal Decimals As Long = 0) As Single
  If ((Decimals < 0) Or (Decimals > 22)) Then Err.Raise 5
  If (Decimals = 0) Then
    StringRoundSingle = StringRoundEven(Number)
  Else
    StringRoundSingle = StringRoundPlaces(Number, Decimals, 7)
  End If
End Function

'Returns a floating-point number rounded to a whole number, halves to even: from 2^52 up it is whole already;
'below, adding and taking away 2^52 rounds it so (IEEE). The sign stays (Round(-0.4) is -0, shown as 0).
Private Function StringRoundEven(ByVal Number As Double) As Double
  Dim Size As Double
  Dim Whole As Double

  If (Number < 0) Then Size = -Number Else Size = Number
  If Not (Size < 4503599627370496#) Then
    StringRoundEven = Number
    Exit Function
  End If
  Whole = ((Size + 4503599627370496#) - 4503599627370496#)
  If (Number < 0) Then StringRoundEven = -Whole Else StringRoundEven = Whole
End Function

'Returns a floating-point number rounded to Places (1 to 22) places after the point as it is shown with
'Precision significant digits (StringFloatDigits), halves away from zero. A whole number, an infinity and NaN
'stay as they are; one that rounds away entirely is 0. The result is the Double nearest the rounded decimal: its
'digits (below 2^53) divided or multiplied by a power of ten up to 10^22, both exact, so IEEE rounds once.
Private Function StringRoundPlaces(ByVal Number As Double, ByVal Places As Long, ByVal Precision As Long) As Double
  Dim Bits As LongLong
  Dim Negative As Boolean
  Dim Field As LongLong
  Dim Mantissa As LongLong
  Dim Significand As LongLong
  Dim Used As Long
  Dim Exponent As Long
  Dim Kept As Long
  Dim Divisor As LongLong
  Dim Remainder As LongLong
  Dim Index As Long
  Dim Shift As Long
  Dim Power As Double
  Dim Result As Double

  Call PlatformCopy(VarPtr(Bits), VarPtr(Number), 8)
  Negative = (Bits < 0)
  Bits = (Bits And 9223372036854775807)
  Field = (Bits \ 4503599627370496)
  Mantissa = (Bits And 4503599627370495)
  If ((Field = 2047) Or (Number = StringRoundEven(Number))) Then
    StringRoundPlaces = Number
    Exit Function
  End If
  Call StringFloatDigits(Field, Mantissa, Precision, Significand, Used, Exponent)
  'Kept: how many of the digits stand before the place it is rounded at.
  Kept = ((Exponent + Places) + 1)
  If (Kept < 0) Then Exit Function
  If (Kept >= Used) Then
    'Shown with no more places than that already (0.1 + 0.2 is 0.3): the digits as shown.
    Shift = ((Used - 1) - Exponent)
  Else
    Divisor = 1
    For Index = 1 To (Used - Kept)
      Divisor = (Divisor * 10)
    Next Index
    Remainder = (Significand Mod Divisor)
    Significand = (Significand \ Divisor)
    If ((Remainder * 2) >= Divisor) Then Significand = (Significand + 1)
    Shift = Places
  End If
  Power = 1
  If (Shift < 0) Then
    For Index = 1 To -Shift
      Power = (Power * 10)
    Next Index
  Else
    For Index = 1 To Shift
      Power = (Power * 10)
    Next Index
  End If
  Result = Significand
  If (Shift > 0) Then Result = (Result / Power) Else Result = (Result * Power)
  If Negative Then StringRoundPlaces = -Result Else StringRoundPlaces = Result
End Function

'Returns VB6's text of an infinity (Mantissa 0) or a NaN as a new String: "1.#INF", "-1.#INF", "1.#QNAN",
'"-1.#QNAN", and "-1.#IND" for the negative NaN that has only the quiet bit (measured 2026-12-10).
Private Function StringFloatSpecial(ByVal Negative As Boolean, ByVal Mantissa As LongLong) As LongPtr
  Dim Units(0 To 7) As Integer
  Dim Length As Long
  Dim Text As LongPtr

  If Negative Then
    Units(0) = 45
    Length = 1
  End If
  Units(Length) = 49
  Units(Length + 1) = 46
  Units(Length + 2) = 35
  Length = (Length + 3)
  If (Mantissa = 0) Then
    Units(Length) = 73
    Units(Length + 1) = 78
    Units(Length + 2) = 70
    Length = (Length + 3)
  ElseIf (Negative And (Mantissa = 2251799813685248)) Then
    Units(Length) = 73
    Units(Length + 1) = 78
    Units(Length + 2) = 68
    Length = (Length + 3)
  Else
    Units(Length) = 81
    Units(Length + 1) = 78
    Units(Length + 2) = 65
    Units(Length + 3) = 78
    Length = (Length + 4)
  End If
  Text = StringMake(Length)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Units(0)), (Length * 2))
  StringFloatSpecial = Text
End Function

'Returns the Double a String reads as (a String stored in a Double), by the rules of StringToWhole but keeping
'the fraction: the nearest Double, halves to even (IEEE). Too large for a Double: error 6 (Overflow); too
'small: 0 (VB6). Anything else StringToWhole refuses is error 13.
Private Function StringToDouble(ByVal Text As LongPtr) As Double
  Dim Fault As Long

  StringToDouble = StringReadFloat(Text, 53, -1074, 1023, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Tells whether a String reads as a number (StringToDouble's rules, without raising: Variants.bas, IsNumeric).
'Without memory to tell (a long number is read with big numbers): error 7.
Public Function StringIsNumber(ByVal Text As String) As Boolean
  Dim Fault As Long

  Call StringReadFloat(StrPtr(Text), 53, -1074, 1023, Fault)
  If (Fault = 7) Then Err.Raise 7
  StringIsNumber = (Fault = 0)
End Function

'Returns the Single a String reads as (StringToDouble's rules, rounded once, to a Single's 24 bits).
Private Function StringToSingle(ByVal Text As LongPtr) As Single
  Dim Fault As Long
  Dim Value As Double

  Value = StringReadFloat(Text, 24, -149, 127, Fault)
  If (Fault <> 0) Then Err.Raise Fault
  StringToSingle = Value
End Function

'Returns the number at the start of Text as a Double (VB6: Val, measured 2026-12-10), read as far as it goes:
'spaces, tabs, line feeds and carriage returns are skipped everywhere; a sign, digits with "." as the point
'(the same on every PC), then E or D, a sign and digits (without digits the E is not part of the number), or
'&H and hex digits, &O (or only &) and octal digits read as in a program, with their type character. What
'cannot be read is 0. The nearest Double, halves to even; too large: error 6 (Overflow).
Public Function Val(ByVal Text As String) As Double
  Dim Fault As Long
  Dim Value As Double

  Value = StringReadVal(StrPtr(Text), Fault)
  If (Fault <> 0) Then Err.Raise Fault
  Val = Value
End Function

'Returns a String converted (VB6: StrConv). vbFromUnicode (128): the text in the PC's ANSI code page, its bytes
'packed two to a character, for a DLL's "A" function: Strings go to a DLL as Unicode, and only StrConv converts
'(the owner's decision, 2026-12-11); a 0 byte is added when the count of bytes is odd, so they always end in a
'0 (VB6's String can hold an odd count; LenB is one more then). vbUnicode (64): the other way, the String's
'bytes read in the code page, a 0 byte at the very end left out as that padding. A character the code page
'lacks becomes Windows' nearest one or "?" (on a Western PC Omega is "O", Zhe "?": VB6 the same, measured
'2026-12-11). The other conversions (vbUpperCase and on) and a LocaleID are not
'supported yet: error 5, as is any other number (VB6).
Public Function StrConv(ByVal Text As String, ByVal Conversion As Long, Optional ByVal LocaleID As Long = 0) As String
  Dim Count As Long
  Dim Bytes As Long
  Dim Last As Integer
  Dim Result As String

  If (LocaleID <> 0) Then Err.Raise 5
  If ((Conversion <> 64) And (Conversion <> 128)) Then Err.Raise 5
  'An empty Text, also a null one, gives the empty text (VB6, measured 2026-12-20).
  If (Len(Text) = 0) Then
    StrConv = ""
    Exit Function
  End If
  If (Len(Text) > 1073741823) Then Err.Raise 7
  Count = Len(Text)
  If (Conversion = 128) Then
    Bytes = PlatformToAnsi(StrPtr(Text), Count, 0, 0)
    If (Bytes = 0) Then Err.Raise 5
    Result = String$(((Bytes + 1) \ 2), 0)
    If (Len(Result) <> ((Bytes + 1) \ 2)) Then Err.Raise 7
    Call PlatformToAnsi(StrPtr(Text), Count, StrPtr(Result), Bytes)
  Else
    Bytes = (Count * 2)
    'The last byte is the high one of the last character.
    Call PlatformCopy(VarPtr(Last), ((StrPtr(Text) + Bytes) - 2), 2)
    If ((Last And -256) = 0) Then Bytes = (Bytes - 1)
    If (Bytes = 0) Then
      StrConv = ""
      Exit Function
    End If
    Count = PlatformFromAnsi(StrPtr(Text), Bytes, 0, 0)
    If (Count = 0) Then Err.Raise 5
    Result = String$(Count, 0)
    If (Len(Result) <> Count) Then Err.Raise 7
    Call PlatformFromAnsi(StrPtr(Text), Bytes, StrPtr(Result), Count)
  End If
  'Result is not "" here: a copy that failed without memory left "".
  StrConv = Result
  If (Len(StrConv) = 0) Then Err.Raise 7
End Function

'In the Str routines below, a statement that fails without memory (a copy, CStr, &) is skipped and leaves "":
'as no text they give is "", that "" is raised as error 7.

'Returns a whole number as Str writes it: a space before a number that is not below 0, else its minus sign.
Public Function Str(ByVal Number As LongLong) As String
  If (Number >= 0) Then Str = " " & CStr(Number) Else Str = CStr(Number)
  If (Len(Str) = 0) Then Err.Raise 7
End Function

'Returns a Long128 as Str writes it, as Str does a whole number.
Private Function StringStrLong128(ByVal Number As Long128) As String
  If (Number >= 0) Then StringStrLong128 = " " & CStr(Number) Else StringStrLong128 = CStr(Number)
  If (Len(StringStrLong128) = 0) Then Err.Raise 7
End Function

'Returns a Double as Str writes it (StringStrText).
Private Function StringStrDouble(ByVal Number As Double) As String
  StringStrDouble = StringStrText(CStr(Number))
  If (Len(StringStrDouble) = 0) Then Err.Raise 7
End Function

'Returns a Single as Str writes it (StringStrText).
Private Function StringStrSingle(ByVal Number As Single) As String
  StringStrSingle = StringStrText(CStr(Number))
  If (Len(StringStrSingle) = 0) Then Err.Raise 7
End Function

'Returns a Currency as Str writes it (StringStrText): " 1.5", "-.0001" (VB6, measured 2026-12-11).
Private Function StringStrCurrency(ByVal Number As Currency) As String
  StringStrCurrency = StringStrText(CStr(Number))
  If (Len(StringStrCurrency) = 0) Then Err.Raise 7
End Function

'Returns a Boolean as CStr writes it, "True" for any value but 0, else "False" (VB6), as a new String.
'Without memory: error 7.
Private Function StringFromBoolean(ByVal Value As LongLong) As LongPtr
  Dim Text As String

  If (Value <> 0) Then Text = "True" Else Text = "False"
  StringFromBoolean = StringCopy(StrPtr(Text))
  If (StringFromBoolean = 0) Then Err.Raise 7
End Function

'Returns True or False as Str writes it: "True" or "False" (VB6).
Private Function StringStrBoolean(ByVal Value As Boolean) As String
  If Value Then StringStrBoolean = "True" Else StringStrBoolean = "False"
  If (Len(StringStrBoolean) = 0) Then Err.Raise 7
End Function

'Returns a floating-point number's CStr text as Str writes it: a space before a number that is not below 0
'(also -0, which CStr writes as 0), and no 0 before the point (" .5", "-.5"). Its tests make no String, so
'they cannot fail without memory and take the wrong branch; the text it gives is "" then (the caller raises
'error 7).
Private Function StringStrText(ByVal Text As String) As String
  If (Len(Text) = 0) Then Exit Function
  If (AscW(Text) = 45) Then
    If (InStr(Text, "-0.") = 1) Then StringStrText = "-" & Mid$(Text, 3) Else StringStrText = Text
  ElseIf (InStr(Text, "0.") = 1) Then
    StringStrText = " " & Mid$(Text, 2)
  Else
    StringStrText = " " & Text
  End If
End Function

'Reads the number at the start of Text by Val's rules: the characters that make it are gathered without the
'spaces into a String of their own (StringValGather), which is read as a String stored in a Double is
'(StringReadFloat). When the type character was !, # or @ (Wide) and the digits do not fit a Long, they are
'read again without it. Returns the value, or sets Fault to 6 (too large) or 7 (no memory).
Private Function StringReadVal(ByVal Text As LongPtr, ByRef Fault As Long) As Double
  Dim Length As LongLong
  Dim Clean As LongPtr
  Dim Count As LongLong
  Dim Negative As Boolean
  Dim Wide As Boolean
  Dim Value As Double

  Length = StringLength(Text)
  If (Length = 0) Then Exit Function
  'Room for every character and the two that may be added (O after a lone &, & for !, # or @).
  Clean = StringMake(Length + 3)
  If (Clean = 0) Then
    Fault = 7
    Exit Function
  End If
  Count = StringValGather(Text, Length, Clean, Negative, Wide)
  If (Count > 0) Then
    Value = StringValRead(Clean, Count, Fault)
    If (Wide And (Fault = 6)) Then Value = StringValRead(Clean, (Count - 1), Fault)
    If (Fault = 13) Then Fault = 0
    'Multiplied, not negated, so that -0 stays -0 (VB6: Val("-0") is -0).
    If ((Fault = 0) And Negative) Then Value = (Value * -1)
  End If
  Call StringFree(Clean)
  If (Fault = 0) Then StringReadVal = Value
End Function

'Gathers the characters of the number at the start of Text (Length characters) into Clean without the
'spaces, tabs, line feeds and carriage returns, and returns how many (0 when there is no number). Negative
'gets its sign. A sign before & is no number, as in VB6. Hex or octal digits get "&H" or "&O" before them and
'their type character after them; a !, # or @ there becomes & and sets Wide (VB6: "&HFFFF#" is 65535). An E
'or D and the exponent's sign and digits become E and them; an E without digits is left out.
Private Function StringValGather(ByVal Text As LongPtr, ByVal Length As LongLong, ByVal Clean As LongPtr, ByRef Negative As Boolean, ByRef Wide As Boolean) As LongLong
  Dim Index As LongLong
  Dim Count As LongLong
  Dim Unit As Long
  Dim Base As Long
  Dim Digit As Long
  Dim Digits As LongLong
  Dim Point As Boolean
  Dim Mark As LongLong

  Index = StringValSkip(Text, 0, Length)
  If (Index >= Length) Then Exit Function
  Unit = StringUnitAt(Text, Index)
  If ((Unit = 43) Or (Unit = 45)) Then
    Negative = (Unit = 45)
    Index = StringValSkip(Text, (Index + 1), Length)
    If (Index >= Length) Then Exit Function
    Unit = StringUnitAt(Text, Index)
    If (Unit = 38) Then Exit Function
  End If
  If (Unit = 38) Then
    Index = StringValSkip(Text, (Index + 1), Length)
    If (Index >= Length) Then Exit Function
    Unit = (StringUnitAt(Text, Index) Or 32)
    Base = 8
    If (Unit = 104) Then
      Base = 16
      Index = (Index + 1)
    ElseIf (Unit = 111) Then
      Index = (Index + 1)
    End If
    Call StringValPut(Clean, 0, 38)
    If (Base = 16) Then Call StringValPut(Clean, 1, 72) Else Call StringValPut(Clean, 1, 79)
    Count = 2
    Do
      Index = StringValSkip(Text, Index, Length)
      If (Index >= Length) Then Exit Do
      Unit = StringUnitAt(Text, Index)
      Digit = StringDigit(Unit)
      If ((Digit < 0) And (Base = 16)) Then
        If (((Unit Or 32) >= 97) And ((Unit Or 32) <= 102)) Then Digit = ((Unit Or 32) - 87)
      End If
      If ((Digit < 0) Or (Digit >= Base)) Then Exit Do
      Call StringValPut(Clean, Count, Unit)
      Count = (Count + 1)
      Index = (Index + 1)
    Loop
    If (Count = 2) Then Exit Function
    If (Index < Length) Then
      Unit = StringUnitAt(Text, Index)
      If ((Unit = 37) Or (Unit = 38)) Then
        Call StringValPut(Clean, Count, Unit)
        Count = (Count + 1)
        If (Unit = 38) Then
          Index = StringValSkip(Text, (Index + 1), Length)
          If (Index < Length) Then
            If (StringUnitAt(Text, Index) = 38) Then
              Call StringValPut(Clean, Count, 38)
              Count = (Count + 1)
            End If
          End If
        End If
      ElseIf ((Unit = 33) Or (Unit = 35) Or (Unit = 64)) Then
        Wide = True
        Call StringValPut(Clean, Count, 38)
        Count = (Count + 1)
      End If
    End If
  Else
    Do
      Index = StringValSkip(Text, Index, Length)
      If (Index >= Length) Then Exit Do
      Unit = StringUnitAt(Text, Index)
      If (StringDigit(Unit) >= 0) Then
        Digits = (Digits + 1)
      ElseIf ((Unit = 46) And Not Point) Then
        Point = True
      Else
        Exit Do
      End If
      Call StringValPut(Clean, Count, Unit)
      Count = (Count + 1)
      Index = (Index + 1)
    Loop
    If (Digits = 0) Then Exit Function
    If (Index < Length) Then
      Unit = (StringUnitAt(Text, Index) Or 32)
      If ((Unit = 101) Or (Unit = 100)) Then
        Mark = Count
        Call StringValPut(Clean, Count, 69)
        Count = (Count + 1)
        Index = StringValSkip(Text, (Index + 1), Length)
        If (Index < Length) Then
          Unit = StringUnitAt(Text, Index)
          If ((Unit = 43) Or (Unit = 45)) Then
            Call StringValPut(Clean, Count, Unit)
            Count = (Count + 1)
            Index = (Index + 1)
          End If
        End If
        Digits = 0
        Do
          Index = StringValSkip(Text, Index, Length)
          If (Index >= Length) Then Exit Do
          Unit = StringUnitAt(Text, Index)
          If (StringDigit(Unit) < 0) Then Exit Do
          Call StringValPut(Clean, Count, Unit)
          Count = (Count + 1)
          Digits = (Digits + 1)
          Index = (Index + 1)
        Loop
        If (Digits = 0) Then Count = Mark
      End If
    End If
  End If
  StringValGather = Count
End Function

'Writes one character (Unit) at Index of the String Clean.
Private Sub StringValPut(ByVal Clean As LongPtr, ByVal Index As LongLong, ByVal Unit As Long)
  If (Unit > 32767) Then Unit = (Unit - 65536)
  PokeInteger (Clean + (Index * 2)), Unit
End Sub

'Returns the place of the first character from Index on that is not a space, tab, line feed or carriage
'return (Length when there is none).
Private Function StringValSkip(ByVal Text As LongPtr, ByVal Index As LongLong, ByVal Length As LongLong) As LongLong
  Dim Unit As Long

  Do While (Index < Length)
    Unit = StringUnitAt(Text, Index)
    If Not ((Unit = 32) Or (Unit = 9) Or (Unit = 10) Or (Unit = 13)) Then Exit Do
    Index = (Index + 1)
  Loop
  StringValSkip = Index
End Function

'Reads the first Count characters of the String Clean (made for more) as a String stored in a Double
'(StringReadFloat): its length becomes Count, with the 0 after them. Returns the value, or sets Fault.
Private Function StringValRead(ByVal Clean As LongPtr, ByVal Count As LongLong, ByRef Fault As Long) As Double
  PokeLongLong (Clean - 8), Count
  PokeInteger (Clean + (Count * 2)), 0
  StringValRead = StringReadFloat(Clean, 53, -1074, 1023, Fault)
End Function

'Reads a String as a floating-point number (StringToDouble's rules) of Precision bits whose lowest bit is never
'below 2^Lowest and whose highest is at most 2^Highest. Returns it as the Double it is exactly, or sets Fault
'to 13 or 6, or to 7 without memory for its big numbers. Digits below 2^53 (2^24 for a Single) with a power of
'ten up to 22 (10) are worked out with one exact multiplication or division, which IEEE rounds right; any other
'number with big whole numbers (StringNearestBinary), its digits read a second time.
Private Function StringReadFloat(ByVal Text As LongPtr, ByVal Precision As Long, ByVal Lowest As Long, ByVal Highest As Long, ByRef Fault As Long) As Double
  Dim First As LongLong
  Dim Last As LongLong
  Dim DigitsFirst As LongLong
  Dim DigitsLast As LongLong
  Dim Negative As Boolean
  Dim Unit As Long
  Dim Digit As Long
  Dim Small As LongLong
  Dim Significant As Long
  Dim Kept As Long
  Dim Dropped As Boolean
  Dim Exponent As LongLong
  Dim Written As LongLong
  Dim ExponentNegative As Boolean
  Dim DigitCount As Long
  Dim InFraction As Boolean
  Dim IsBased As Boolean
  Dim Whole As StringBig
  Dim Mantissa As StringBig
  Dim Power As Long
  Dim Result As Double
  Dim Ten As Double
  Dim SmallSingle As Single
  Dim TenSingle As Single
  Dim Index As LongLong

  Fault = 13
  First = 0
  Last = (StringLength(Text) - 1)
  Call StringTrimRange(Text, First, Last)
  If (First > Last) Then Exit Function
  Unit = StringUnitAt(Text, First)
  If ((Unit = 43) Or (Unit = 45)) Then
    Negative = (Unit = 45)
    First = (First + 1)
    Do While (First <= Last)
      If Not StringIsSpace(StringUnitAt(Text, First)) Then Exit Do
      First = (First + 1)
    Loop
    If (First > Last) Then Exit Function
  End If
  If (StringUnitAt(Text, First) = 38) Then
    '&H or &O: a whole number as a program reads it (StringReadBased); its size, then rounded to the type.
    Small = StringReadBased(Text, First, Last, False, Fault)
    If (Fault <> 0) Then Exit Function
    IsBased = True
    If (Small < 0) Then
      Negative = Not Negative
      'The smallest LongLong has no positive one: 2^63 is made on the long way.
      If (Small = (-9223372036854775807 - 1)) Then Significant = 19 Else Small = -Small
    End If
    If ((Small <> 0) And (Significant = 0)) Then Significant = 1
  Else
    'Digits with a point. Up to 800 significant ones count (768 decide how a Double rounds); any others only
    'move the point and say whether they are all 0 (Dropped). Exponent counts the places the point moves.
    DigitsFirst = First
    Do While (First <= Last)
      Unit = StringUnitAt(Text, First)
      Digit = StringDigit(Unit)
      If (Digit >= 0) Then
        DigitCount = (DigitCount + 1)
        If (Significant >= 800) Then
          If (Digit <> 0) Then Dropped = True
          If Not InFraction Then Exponent = (Exponent + 1)
        Else
          If ((Significant > 0) Or (Digit <> 0)) Then
            If (Significant < 18) Then Small = ((Small * 10) + Digit)
            Significant = (Significant + 1)
          End If
          If InFraction Then Exponent = (Exponent - 1)
        End If
      ElseIf ((Unit = 46) And Not InFraction) Then
        InFraction = True
      Else
        Exit Do
      End If
      First = (First + 1)
    Loop
    DigitsLast = (First - 1)
    If (DigitCount = 0) Then Exit Function
    If (First <= Last) Then
      'The exponent: E, a sign, digits (beyond 9 digits it only says "very large" or "very small").
      If ((StringUnitAt(Text, First) Or 32) <> 101) Then Exit Function
      First = (First + 1)
      If (First > Last) Then Exit Function
      Unit = StringUnitAt(Text, First)
      If ((Unit = 43) Or (Unit = 45)) Then
        ExponentNegative = (Unit = 45)
        First = (First + 1)
      End If
      If (First > Last) Then Exit Function
      Do While (First <= Last)
        Digit = StringDigit(StringUnitAt(Text, First))
        If (Digit < 0) Then Exit Function
        If (Written < 1000000000) Then Written = ((Written * 10) + Digit)
        First = (First + 1)
      Loop
      If ExponentNegative Then Written = -Written
    End If
    Exponent = (Exponent + Written)
  End If
  Fault = 0
  If (Significant = 0) Then Exit Function
  'Far beyond any type: too large above 1E+310, zero below 1E-400.
  If ((Significant + Exponent) > 310) Then
    Fault = 6
    Exit Function
  End If
  If ((Significant + Exponent) < -400) Then Exit Function
  If ((Precision = 53) And (Significant <= 18) And Not Dropped And (Small < 9007199254740992) And (Exponent >= -22) And (Exponent <= 22)) Then
    Result = Small
    Ten = 1
    For Index = 1 To Abs(Exponent)
      Ten = (Ten * 10)
    Next Index
    If (Exponent < 0) Then Result = (Result / Ten) Else Result = (Result * Ten)
  ElseIf ((Precision = 24) And (Significant <= 18) And Not Dropped And (Small < 16777216) And (Exponent >= -10) And (Exponent <= 10)) Then
    SmallSingle = Small
    TenSingle = 1
    For Index = 1 To Abs(Exponent)
      TenSingle = (TenSingle * 10)
    Next Index
    If (Exponent < 0) Then SmallSingle = (SmallSingle / TenSingle) Else SmallSingle = (SmallSingle * TenSingle)
    Result = SmallSingle
  Else
    Call StringBigSet(Whole, 0)
    If IsBased Then
      If (Significant = 19) Then
        Call StringBigSet(Whole, 32768)
        Call StringBigShiftLeft(Whole, 48)
      Else
        Do While (Small > 0)
          Call StringBigReserve(Whole, (Whole.Count + 1))
          Whole.Limbs(Whole.Count) = (Small Mod 65536)
          Whole.Count = (Whole.Count + 1)
          Small = (Small \ 65536)
        Loop
      End If
    Else
      'The significant digits again, a 1 after them standing for dropped ones that are not 0.
      For Index = DigitsFirst To DigitsLast
        Digit = StringDigit(StringUnitAt(Text, Index))
        If (Digit >= 0) Then
          If (Kept >= 800) Then Exit For
          If ((Kept > 0) Or (Digit <> 0)) Then
            Call StringBigMultiplySmall(Whole, 10)
            Call StringBigAddSmall(Whole, Digit)
            Kept = (Kept + 1)
          End If
        End If
      Next Index
      If Dropped Then
        Call StringBigMultiplySmall(Whole, 10)
        Call StringBigAddSmall(Whole, 1)
        Exponent = (Exponent - 1)
      End If
    End If
    If Whole.Failed Then
      Fault = 7
      Exit Function
    End If
    If Not StringNearestBinary(Whole, Exponent, Precision, Lowest, Mantissa, Power, Fault) Then Exit Function
    If ((StringBigBits(Mantissa) + Power - 1) > Highest) Then
      Fault = 6
      Exit Function
    End If
    Result = StringBigToDouble(Mantissa, Power)
  End If
  If Negative Then Result = -Result
  StringReadFloat = Result
End Function

'Works out the nearest number Mantissa * 2^Power to Whole * 10^Exponent with at most Precision bits, halves to
'even; Power is never below Lowest (smaller numbers lose bits, as IEEE's subnormal numbers do). Returns False
'when it rounds to zero, or with Fault 7 when a big number failed without memory (StringBig's Failed).
Private Function StringNearestBinary(Whole As StringBig, ByVal Exponent As Long, ByVal Precision As Long, ByVal Lowest As Long, Mantissa As StringBig, ByRef Power As Long, ByRef Fault As Long) As Boolean
  Dim Top As StringBig
  Dim Bottom As StringBig
  Dim Scaled As StringBig
  Dim Divisor As StringBig
  Dim Rest As StringBig
  Dim Index As Long
  Dim Comparison As Long

  Call StringBigCopy(Top, Whole)
  Call StringBigSet(Bottom, 1)
  For Index = 1 To Abs(Exponent)
    If (Exponent > 0) Then Call StringBigMultiplySmall(Top, 10) Else Call StringBigMultiplySmall(Bottom, 10)
  Next Index
  If (Top.Failed Or Bottom.Failed) Then
    Fault = 7
    Exit Function
  End If
  'A first guess of the power of two that leaves Precision bits, then at most one step up.
  Power = (StringBigBits(Top) - StringBigBits(Bottom) - Precision)
  If (Power < Lowest) Then Power = Lowest
  Do
    Call StringBigCopy(Scaled, Top)
    Call StringBigCopy(Divisor, Bottom)
    If (Power > 0) Then Call StringBigShiftLeft(Divisor, Power) Else Call StringBigShiftLeft(Scaled, -Power)
    Call StringBigDivide(Scaled, Divisor, Mantissa, Rest)
    If (Scaled.Failed Or Divisor.Failed Or Mantissa.Failed Or Rest.Failed) Then
      Fault = 7
      Exit Function
    End If
    If (StringBigBits(Mantissa) <= Precision) Then Exit Do
    Power = (Power + 1)
  Loop
  'Halves to even: twice the rest against the divisor.
  Call StringBigShiftLeft(Rest, 1)
  Comparison = StringBigCompare(Rest, Divisor)
  If ((Comparison > 0) Or ((Comparison = 0) And StringBigIsOdd(Mantissa))) Then
    Call StringBigAddSmall(Mantissa, 1)
    If (StringBigBits(Mantissa) > Precision) Then
      Call StringBigShiftRightOne(Mantissa)
      Power = (Power + 1)
    End If
  End If
  If (Rest.Failed Or Mantissa.Failed) Then
    Fault = 7
    Exit Function
  End If
  StringNearestBinary = (Mantissa.Count > 0)
End Function

'Returns Mantissa * 2^Power (at most 53 bits, within a Double's range) as a Double.
Private Function StringBigToDouble(Mantissa As StringBig, ByVal Power As Long) As Double
  Dim Value As LongLong
  Dim Index As Long
  Dim Field As LongLong
  Dim Bits As LongLong
  Dim Result As Double

  For Index = (Mantissa.Count - 1) To 0 Step -1
    Value = ((Value * 65536) + Mantissa.Limbs(Index))
  Next Index
  Do While ((Value < 4503599627370496) And (Power > -1074))
    Value = (Value * 2)
    Power = (Power - 1)
  Loop
  If (Value >= 4503599627370496) Then
    Field = (Power + 1075)
    Value = (Value - 4503599627370496)
  End If
  Bits = ((Field * 4503599627370496) + Value)
  Call PlatformCopy(VarPtr(Result), VarPtr(Bits), 8)
  StringBigToDouble = Result
End Function

'Sets a big number to a small one (0 to 65535). Without memory for its limbs: Failed.
Private Sub StringBigSet(Number As StringBig, ByVal Value As Long)
  ReDim Number.Limbs(0 To 7) As Long
  If (StringBigRoom(Number) < 8) Then
    Number.Failed = True
    Number.Count = 0
    Exit Sub
  End If
  Number.Limbs(0) = Value
  If (Value = 0) Then Number.Count = 0 Else Number.Count = 1
End Sub

'Copies a big number, and its Failed mark. Without memory for its limbs: Failed.
Private Sub StringBigCopy(Target As StringBig, Source As StringBig)
  Dim Index As Long

  If Source.Failed Then Target.Failed = True
  If (Source.Count = 0) Then
    Call StringBigSet(Target, 0)
    Exit Sub
  End If
  ReDim Target.Limbs(0 To (Source.Count - 1)) As Long
  If (StringBigRoom(Target) < Source.Count) Then
    Target.Failed = True
    Target.Count = 0
    Exit Sub
  End If
  For Index = 0 To (Source.Count - 1)
    Target.Limbs(Index) = Source.Limbs(Index)
  Next Index
  Target.Count = Source.Count
End Sub

'Makes room for Count limbs, keeping those there. Without memory for them: Failed (the callers' stores past
'the end then fail with error 9 inside, harmless: the number is thrown away).
Private Sub StringBigReserve(Number As StringBig, ByVal Count As Long)
  If (Count > StringBigRoom(Number)) Then
    ReDim Preserve Number.Limbs(0 To (Count + 15)) As Long
    If (StringBigRoom(Number) < Count) Then Number.Failed = True
  End If
End Sub

'Returns how many limbs a big number has room for: 0 when its array has none (also after a ReDim that failed
'without memory; UBound's error 9 there skips only its own statement).
Private Function StringBigRoom(Number As StringBig) As Long
  Dim Last As Long

  Last = -1
  Last = UBound(Number.Limbs)
  StringBigRoom = (Last + 1)
End Function

'Multiplies a big number by a small one (0 to 32767).
Private Sub StringBigMultiplySmall(Number As StringBig, ByVal Factor As Long)
  Dim Index As Long
  Dim Carry As Long
  Dim Value As Long

  For Index = 0 To (Number.Count - 1)
    Value = ((Number.Limbs(Index) * Factor) + Carry)
    Number.Limbs(Index) = (Value And 65535)
    Carry = (Value \ 65536)
  Next Index
  If (Carry > 0) Then
    Call StringBigReserve(Number, (Number.Count + 1))
    Number.Limbs(Number.Count) = Carry
    Number.Count = (Number.Count + 1)
  End If
  If (Factor = 0) Then Number.Count = 0
End Sub

'Adds a small number (0 to 65535) to a big one.
Private Sub StringBigAddSmall(Number As StringBig, ByVal Value As Long)
  Dim Index As Long

  Do While (Value > 0)
    If (Index = Number.Count) Then
      Call StringBigReserve(Number, (Number.Count + 1))
      Number.Limbs(Index) = 0
      Number.Count = (Number.Count + 1)
    End If
    Value = (Value + Number.Limbs(Index))
    Number.Limbs(Index) = (Value And 65535)
    Value = (Value \ 65536)
    Index = (Index + 1)
  Loop
End Sub

'Multiplies a big number by 2^Shift.
Private Sub StringBigShiftLeft(Number As StringBig, ByVal Shift As Long)
  Dim Whole As Long
  Dim Part As Long
  Dim Index As Long
  Dim Carry As Long
  Dim Value As Long
  Dim Factor As Long

  If ((Number.Count = 0) Or (Shift <= 0)) Then Exit Sub
  Whole = (Shift \ 16)
  Part = (Shift Mod 16)
  If (Whole > 0) Then
    Call StringBigReserve(Number, (Number.Count + Whole))
    For Index = (Number.Count - 1) To 0 Step -1
      Number.Limbs(Index + Whole) = Number.Limbs(Index)
    Next Index
    For Index = 0 To (Whole - 1)
      Number.Limbs(Index) = 0
    Next Index
    Number.Count = (Number.Count + Whole)
  End If
  If (Part > 0) Then
    'At most 15 bits at a time, so a limb times 2^Part plus the carry fits a Long.
    Factor = 1
    For Index = 1 To Part
      Factor = (Factor * 2)
    Next Index
    For Index = 0 To (Number.Count - 1)
      Value = ((Number.Limbs(Index) * Factor) + Carry)
      Number.Limbs(Index) = (Value And 65535)
      Carry = (Value \ 65536)
    Next Index
    If (Carry > 0) Then
      Call StringBigReserve(Number, (Number.Count + 1))
      Number.Limbs(Number.Count) = Carry
      Number.Count = (Number.Count + 1)
    End If
  End If
End Sub

'Halves a big number, dropping the lowest bit.
Private Sub StringBigShiftRightOne(Number As StringBig)
  Dim Index As Long

  For Index = 0 To (Number.Count - 1)
    Number.Limbs(Index) = (Number.Limbs(Index) \ 2)
    If (Index < (Number.Count - 1)) Then
      If ((Number.Limbs(Index + 1) And 1) <> 0) Then Number.Limbs(Index) = (Number.Limbs(Index) Or 32768)
    End If
  Next Index
  Call StringBigTrim(Number)
End Sub

'Drops the highest limbs that are 0.
Private Sub StringBigTrim(Number As StringBig)
  Do While (Number.Count > 0)
    If (Number.Limbs(Number.Count - 1) <> 0) Then Exit Do
    Number.Count = (Number.Count - 1)
  Loop
End Sub

'Returns -1, 0 or 1 as A is below, equal to or above B.
Private Function StringBigCompare(A As StringBig, B As StringBig) As Long
  Dim Index As Long

  If (A.Count <> B.Count) Then
    If (A.Count < B.Count) Then StringBigCompare = -1 Else StringBigCompare = 1
    Exit Function
  End If
  For Index = (A.Count - 1) To 0 Step -1
    If (A.Limbs(Index) <> B.Limbs(Index)) Then
      If (A.Limbs(Index) < B.Limbs(Index)) Then StringBigCompare = -1 Else StringBigCompare = 1
      Exit Function
    End If
  Next Index
End Function

'Subtracts B from A (A is not below B).
Private Sub StringBigSubtract(A As StringBig, B As StringBig)
  Dim Index As Long
  Dim Borrow As Long
  Dim Value As Long

  For Index = 0 To (A.Count - 1)
    Value = (A.Limbs(Index) - Borrow)
    If (Index < B.Count) Then Value = (Value - B.Limbs(Index))
    If (Value < 0) Then
      Value = (Value + 65536)
      Borrow = 1
    Else
      Borrow = 0
    End If
    A.Limbs(Index) = Value
  Next Index
  Call StringBigTrim(A)
End Sub

'Divides Top by Bottom (not zero): Quotient and Rest, a bit at a time from the highest the quotient can have:
'Bottom moved up to that bit once, then halved in place for each lower bit.
Private Sub StringBigDivide(Top As StringBig, Bottom As StringBig, Quotient As StringBig, Rest As StringBig)
  Dim Shift As Long
  Dim Shifted As StringBig
  Dim Position As Long
  Dim Mask As Long
  Dim Index As Long

  Call StringBigSet(Quotient, 0)
  Call StringBigCopy(Rest, Top)
  Shift = (StringBigBits(Top) - StringBigBits(Bottom))
  If (Shift < 0) Then Exit Sub
  Call StringBigCopy(Shifted, Bottom)
  Call StringBigShiftLeft(Shifted, Shift)
  Position = (Shift \ 16)
  Call StringBigReserve(Quotient, (Position + 1))
  For Index = 0 To Position
    Quotient.Limbs(Index) = 0
  Next Index
  Quotient.Count = (Position + 1)
  Mask = 1
  For Index = 1 To (Shift Mod 16)
    Mask = (Mask * 2)
  Next Index
  Do While (Shift >= 0)
    If (StringBigCompare(Rest, Shifted) >= 0) Then
      Call StringBigSubtract(Rest, Shifted)
      Quotient.Limbs(Position) = (Quotient.Limbs(Position) Or Mask)
    End If
    Call StringBigShiftRightOne(Shifted)
    If (Mask = 1) Then
      Mask = 32768
      Position = (Position - 1)
    Else
      Mask = (Mask \ 2)
    End If
    Shift = (Shift - 1)
  Loop
  Call StringBigTrim(Quotient)
End Sub

'Returns how many bits a big number has (0 for zero).
Private Function StringBigBits(Number As StringBig) As Long
  Dim Value As Long

  If (Number.Count = 0) Then Exit Function
  Value = Number.Limbs(Number.Count - 1)
  StringBigBits = ((Number.Count - 1) * 16)
  Do While (Value > 0)
    StringBigBits = (StringBigBits + 1)
    Value = (Value \ 2)
  Loop
End Function

'Tells whether a big number is odd.
Private Function StringBigIsOdd(Number As StringBig) As Boolean
  If (Number.Count > 0) Then StringBigIsOdd = ((Number.Limbs(0) And 1) <> 0)
End Function
