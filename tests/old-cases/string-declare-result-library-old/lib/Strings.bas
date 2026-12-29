Attribute VB_Name = "Strings"
'VB6's strings (VBA.Strings), as UBE library code. A String is the address of its characters (UTF-16, with a
'0 after the last), or 0 for the empty string; the LongLong just before the characters is their number. The
'compiler calls the Private procedures here for every String: a value stored is a new copy (StringCopy), a
'value replaced or a procedure's local String at its end is freed (StringFree). Memory is asked for, given
'back, copied and compared through the module Platform (std-lib\win-lib on Windows), so nothing here is tied
'to one system.
Option Explicit

'A whole number of any size for StringReadFloat: Limbs(0) holds its lowest 16 bits; Count limbs are used (0
'for zero).
Private Type StringBig
  Limbs() As Long
  Count As Long
End Type

'Returns a new copy of a String (an empty one stays 0). Without memory for it: error 7 (Out of memory).
Private Function StringCopy(ByVal Text As LongPtr) As LongPtr
  Dim Length As LongLong
  Dim Block As LongPtr

  If (Text = 0) Then Exit Function
  Call PlatformCopy(VarPtr(Length), (Text - 8), 8)
  Block = PlatformAllocate(((Length * 2) + 10))
  If (Block = 0) Then Err.Raise 7
  Call PlatformCopy(Block, VarPtr(Length), 8)
  Call PlatformCopy((Block + 8), Text, ((Length * 2) + 2))
  StringCopy = (Block + 8)
End Function

'Gives back the memory of a String made by StringCopy (0 is nothing to free).
Private Sub StringFree(ByVal Text As LongPtr)
  If (Text <> 0) Then Call PlatformFree(Text - 8)
End Sub

'Returns the number of characters of a String (VB6: Len).
Private Function StringLength(ByVal Text As LongPtr) As LongLong
  Dim Length As LongLong

  If (Text = 0) Then Exit Function
  Call PlatformCopy(VarPtr(Length), (Text - 8), 8)
  StringLength = Length
End Function

'Returns a new String of Length characters (not 0), still to be filled in (its 0 at the end is written), or
'0 without memory for it: the routine the compiler called raises error 7 then (an error raised here would
'only end the caller's statement, not the caller). A length whose bytes would not fit a LongLong is no memory
'there is.
Private Function StringMake(ByVal Length As LongLong) As LongPtr
  Dim Block As LongPtr
  Dim Zero As Integer

  If (Length > 4611686018427387000) Then Exit Function
  Block = PlatformAllocate(((Length * 2) + 10))
  If (Block = 0) Then Exit Function
  Call PlatformCopy(Block, VarPtr(Length), 8)
  Call PlatformCopy((Block + 8 + (Length * 2)), VarPtr(Zero), 2)
  StringMake = (Block + 8)
End Function

'Returns a new String of two joined (VB6: First & Second).
Private Function StringJoin(ByVal First As LongPtr, ByVal Second As LongPtr) As LongPtr
  Dim FirstLength As LongLong
  Dim SecondLength As LongLong
  Dim Text As LongPtr

  FirstLength = StringLength(First)
  SecondLength = StringLength(Second)
  If ((FirstLength + SecondLength) = 0) Then Exit Function
  Text = StringMake(FirstLength + SecondLength)
  If (Text = 0) Then Err.Raise 7
  If (FirstLength > 0) Then Call PlatformCopy(Text, First, (FirstLength * 2))
  If (SecondLength > 0) Then Call PlatformCopy((Text + (FirstLength * 2)), Second, (SecondLength * 2))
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
  If (Start > Total) Then Exit Function
  Rest = ((Total - Start) + 1)
  If (Length > Rest) Then Length = Rest
  If (Length = 0) Then Exit Function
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
  If (Count = 0) Then Exit Function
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
  If (Count = 0) Then Exit Function
  StringRight = StringPart(Text, (Total - Count), Count)
  If (StringRight = 0) Then Err.Raise 7
End Function

'Returns the code of the first character of Text, 0 to 65535 (VB6: AscW, which gives -32768 to 32767; owner,
'2026-12-09). An empty String is error 5 (VB6).
Private Function StringAscW(ByVal Text As LongPtr) As Long
  Dim Unit As Integer

  If (Text = 0) Then Err.Raise 5
  Call PlatformCopy(VarPtr(Unit), Text, 2)
  StringAscW = (Unit And 65535)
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
  Call PlatformCopy(Text, VarPtr(Unit), 2)
  StringChrW = Text
End Function

'Returns a String of Count times the first character of Text (VB6: String$ with a String). A count below 0
'or an empty Text is error 5 (VB6). Without memory: error 7.
Private Function StringRepeat(ByVal Count As LongLong, ByVal Text As LongPtr) As LongPtr
  Dim Unit As Integer

  If ((Count < 0) Or (Text = 0)) Then Err.Raise 5
  If (Count = 0) Then Exit Function
  Call PlatformCopy(VarPtr(Unit), Text, 2)
  StringRepeat = StringFill(Count, Unit)
  If (StringRepeat = 0) Then Err.Raise 7
End Function

'Returns a String of Count times the character whose code is Code, 0 to 65535 (String$ with a number: a
'Unicode character, owner 2026-12-09; VB6 reads it through the code page). A count below 0 or a code outside
'0 to 65535 is error 5. Without memory: error 7.
Private Function StringRepeatCode(ByVal Count As LongLong, ByVal Code As LongLong) As LongPtr
  Dim Unit As Integer

  If ((Count < 0) Or (Code < 0) Or (Code > 65535)) Then Err.Raise 5
  If (Count = 0) Then Exit Function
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
  Call PlatformCopy(Result, VarPtr(Unit), 2)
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

'Compares two Strings unit by unit (VB6's binary comparison): -1 when First comes before Second, 0 when they
'are equal, 1 when it comes after. A String that is the start of a longer one comes before it.
Private Function StringCompare(ByVal First As LongPtr, ByVal Second As LongPtr) As Long
  Dim FirstLength As LongLong
  Dim SecondLength As LongLong
  Dim Shorter As LongLong
  Dim Index As LongLong
  Dim UnitA As Integer
  Dim UnitB As Integer

  FirstLength = StringLength(First)
  SecondLength = StringLength(Second)
  If (FirstLength < SecondLength) Then Shorter = FirstLength Else Shorter = SecondLength
  If (Shorter > 0) Then
    'The first unit that differs: the system counts the bytes that are the same.
    Index = (PlatformCompare(First, Second, (Shorter * 2)) \ 2)
    If (Index < Shorter) Then
      Call PlatformCopy(VarPtr(UnitA), (First + (Index * 2)), 2)
      Call PlatformCopy(VarPtr(UnitB), (Second + (Index * 2)), 2)
      If ((UnitA And 65535) < (UnitB And 65535)) Then StringCompare = -1 Else StringCompare = 1
      Exit Function
    End If
  End If
  If (FirstLength < SecondLength) Then
    StringCompare = -1
  ElseIf (FirstLength > SecondLength) Then
    StringCompare = 1
  End If
End Function

'Returns where Part is first found in Text from character Start on (1 is the first), or 0 (VB6: InStr, a
'binary comparison; measured 2026-12-10). A start below 1 is error 5. An empty Part is found at Start when
'Text has characters, even past its end, and nowhere in an empty Text (VB6). VB6's error 5 from a start of
'2147483647 on is a 32-bit limit; here such a start is past the end.
Private Function StringFind(ByVal Start As LongLong, ByVal Text As LongPtr, ByVal Part As LongPtr) As LongLong
  Dim TextLength As LongLong
  Dim PartLength As LongLong
  Dim Index As LongLong
  Dim Last As LongLong
  Dim First As Long

  If (Start < 1) Then Err.Raise 5
  TextLength = StringLength(Text)
  If (TextLength = 0) Then Exit Function
  PartLength = StringLength(Part)
  If (PartLength = 0) Then
    StringFind = Start
    Exit Function
  End If
  If (PartLength > TextLength) Then Exit Function
  Last = (TextLength - PartLength)
  If ((Start - 1) > Last) Then Exit Function
  'Where the first character matches, the system compares the rest.
  First = StringUnitAt(Part, 0)
  For Index = (Start - 1) To Last
    If (StringUnitAt(Text, Index) = First) Then
      If (PlatformCompare((Text + (Index * 2)), Part, (PartLength * 2)) = (PartLength * 2)) Then
        StringFind = (Index + 1)
        Exit Function
      End If
    End If
  Next Index
End Function

'Returns the elements of a String array joined, Separator between every two (VB6: Join). Place holds the
'address of the array's block (0: a dynamic array without elements, which gives "" as in VB6). An array of
'more than one dimension is error 5 (VB6, measured 2026-12-10). Without memory: error 7.
Private Function StringJoinArray(ByVal Place As LongPtr, ByVal Separator As LongPtr) As LongPtr
  Dim Fault As Long

  StringJoinArray = StringJoinElements(Place, Separator, Fault)
  If (Fault <> 0) Then Err.Raise Fault
End Function

'Returns the elements of a String array joined with a space between every two (VB6: Join without its
'separator). The space is a String of this routine's own: its length, then the character and the 0 after it.
Private Function StringJoinSpaced(ByVal Place As LongPtr) As LongPtr
  Dim Space(0 To 1) As LongLong
  Dim Fault As Long

  Space(0) = 1
  Space(1) = 32
  StringJoinSpaced = StringJoinElements(Place, VarPtr(Space(1)), Fault)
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

  Call PlatformCopy(VarPtr(Block), Place, 8)
  If (Block = 0) Then Exit Function
  Call PlatformCopy(VarPtr(Dimensions), Block, 8)
  If (Dimensions <> 1) Then
    Fault = 5
    Exit Function
  End If
  Call PlatformCopy(VarPtr(Count), (Block + 8), 8)
  If (Count = 0) Then Exit Function
  Call PlatformCopy(VarPtr(Elements), (Block + 32), 8)
  SeparatorLength = StringLength(Separator)
  Length = (SeparatorLength * (Count - 1))
  For Index = 0 To (Count - 1)
    Call PlatformCopy(VarPtr(Item), (Elements + (Index * 8)), 8)
    Length = (Length + StringLength(Item))
  Next Index
  If (Length = 0) Then Exit Function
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
    Call PlatformCopy(VarPtr(Item), (Elements + (Index * 8)), 8)
    ItemLength = StringLength(Item)
    If (ItemLength > 0) Then
      Call PlatformCopy((Text + (Position * 2)), Item, (ItemLength * 2))
      Position = (Position + ItemLength)
    End If
  Next Index
  StringJoinElements = Text
End Function

'Returns the hex digits of a whole number (VB6: Hex$), upper case, without leading zeros ("0" for 0). A negative
'number shows Bits bits (8, 16, 32 or 64) in two's complement: its declared type's, or 64 for a number written
'or calculated (owner, 2026-12-10). Without memory: error 7.
Private Function StringHex(ByVal Number As LongLong, ByVal Bits As LongLong) As LongPtr
  Dim Digits(0 To 15) As Integer
  Dim Units(0 To 15) As Integer
  Dim Count As Long
  Dim Rest As LongLong
  Dim Power As LongLong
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
  'Four bits at a time from the right; a negative rest is moved on as if it had no sign (2^60 is 2^64 / 16).
  Do
    Digit = (Rest And 15)
    If (Digit < 10) Then Digits(Count) = (48 + Digit) Else Digits(Count) = (55 + Digit)
    Count = (Count + 1)
    Rest = ((Rest - Digit) \ 16)
    If (Rest < 0) Then Rest = (Rest + 1152921504606846976)
    If (Rest = 0) Then Exit Do
  Loop
  For Index = 0 To (Count - 1)
    Units(Count - 1 - Index) = Digits(Index)
  Next Index
  Text = StringMake(Count)
  If (Text = 0) Then Err.Raise 7
  Call PlatformCopy(Text, VarPtr(Units(0)), (Count * 2))
  StringHex = Text
End Function

'Returns the standard text of an error number (VB6's texts, measured 2026-12-10 for 1 to 65535): "" for 0,
'"Automation error" below 0, "Application-defined or object-defined error" for a number without a text of its
'own (Err.Description; owner, 2026-12-10: the text matches the number).
Private Function StringErrorText(ByVal Number As LongLong) As String
  If (Number = 0) Then Exit Function
  If (Number < 0) Then
    StringErrorText = "Automation error"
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

'Returns the Boolean a String reads as, -1 (True) or 0 (False): "True" or "False" in any case, spaces or
'tabs around, or a number (StringToWhole's rules), True when it is not 0 (VB6). Anything else is error 13.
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
  If (StringReadWhole(Text, Fault) <> 0) Then StringToBoolean = -1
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
  Dim Unit As Integer

  Call PlatformCopy(VarPtr(Unit), (Text + (Index * 2)), 2)
  StringUnitAt = (Unit And 65535)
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

'Reads a String as a whole number (StringToWhole's rules). Returns the value, or sets Fault to 13 or 6.
Private Function StringReadWhole(ByVal Text As LongPtr, ByRef Fault As Long) As LongLong
  Dim First As LongLong
  Dim Last As LongLong
  Dim Negative As Boolean
  Dim Unit As Long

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
    StringReadWhole = StringReadBased(Text, First, Last, Negative, Fault)
  Else
    StringReadWhole = StringReadDecimal(Text, First, Last, Negative, Fault)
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

'Reads decimal digits with "." and an exponent (First at the first digit or the point), rounded to even, with
'the sign. Returns the value and sets Fault to 0, or leaves it 13 (no such number) or sets 6 (too large).
Private Function StringReadDecimal(ByVal Text As LongPtr, ByVal First As LongLong, ByVal Last As LongLong, ByVal Negative As Boolean, ByRef Fault As Long) As LongLong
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
  Dim Value As LongLong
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
  Place = (IntCount + Exponent)
  Fault = 0
  Index = 0
  Do While (Index < Place)
    If (Index < Total) Then Digit = StringDigitAt(Text, IntStart, IntCount, FracStart, Index) Else Digit = 0
    If ((Index >= Total) And (Value = 0)) Then Exit Do
    If Negative Then
      If (Value < ((-9223372036854775807 - 1 + Digit) \ 10)) Then
        Fault = 6
        Exit Function
      End If
      Value = ((Value * 10) - Digit)
    Else
      If (Value > ((9223372036854775807 - Digit) \ 10)) Then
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
      Up = (RestNonZero Or ((Value Mod 2) <> 0))
    End If
    If Up Then
      If Negative Then
        If (Value = (-9223372036854775807 - 1)) Then
          Fault = 6
          Exit Function
        End If
        Value = (Value - 1)
      Else
        If (Value = 9223372036854775807) Then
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
Private Function StringFromDouble(ByVal Number As Double) As LongPtr
  StringFromDouble = StringFromFloat(Number, 15)
End Function

'Returns a Single as a new String as VB6's CStr and & write it (StringFromFloat, 7 significant digits).
Private Function StringFromSingle(ByVal Number As Single) As LongPtr
  Dim Wide As Double

  Wide = Number
  StringFromSingle = StringFromFloat(Wide, 7)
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
Private Sub StringFloatDigits(ByVal Field As LongLong, ByVal Mantissa As LongLong, ByVal Precision As Long, ByRef Significand As LongLong, ByRef Used As Long, ByRef Exponent As Long)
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
  For Index = 0 To (Used - 1)
    If (Index < TopDigits) Then
      Digits(Index) = ((Limbs(Count - 1) \ Tens(TopDigits - 1 - Index)) Mod 10)
    Else
      Position = (Index - TopDigits)
      Digits(Index) = ((Limbs(Count - 2 - (Position \ 9)) \ Tens(8 - (Position Mod 9))) Mod 10)
    End If
  Next Index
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

'Returns a whole number as Str writes it: a space before a number that is not below 0, else its minus sign.
Public Function Str(ByVal Number As LongLong) As String
  If (Number >= 0) Then Str = " " & CStr(Number) Else Str = CStr(Number)
End Function


'Returns a Single as Str writes it (StringStrText).
Private Function StringStrSingle(ByVal Number As Single) As String
  StringStrSingle = StringStrText(CStr(Number))
End Function

'Returns True or False as Str writes it: "True" or "False" (VB6).
Private Function StringStrBoolean(ByVal Value As Boolean) As String
  If Value Then StringStrBoolean = "True" Else StringStrBoolean = "False"
End Function

'Returns a floating-point number's CStr text as Str writes it: a space before a number that is not below 0
'(also -0, which CStr writes as 0), and no 0 before the point (" .5", "-.5").
Private Function StringStrText(ByVal Text As String) As String
  If (Left$(Text, 1) = "-") Then
    If (Left$(Text, 3) = "-0.") Then StringStrText = "-" & Mid$(Text, 3) Else StringStrText = Text
  ElseIf (Left$(Text, 2) = "0.") Then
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
  Dim Value As Integer

  Value = Unit
  Call PlatformCopy((Clean + (Index * 2)), VarPtr(Value), 2)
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
  Dim Zero As Integer

  Call PlatformCopy((Clean - 8), VarPtr(Count), 8)
  Call PlatformCopy((Clean + (Count * 2)), VarPtr(Zero), 2)
  StringValRead = StringReadFloat(Clean, 53, -1074, 1023, Fault)
End Function

'Reads a String as a floating-point number (StringToDouble's rules) of Precision bits whose lowest bit is never
'below 2^Lowest and whose highest is at most 2^Highest. Returns it as the Double it is exactly, or sets Fault
'to 13 or 6. Digits below 2^53 (2^24 for a Single) with a power of ten up to 22 (10) are worked out with one
'exact multiplication or division, which IEEE rounds right; any other number with big whole numbers
'(StringNearestBinary), its digits read a second time.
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
    If Not StringNearestBinary(Whole, Exponent, Precision, Lowest, Mantissa, Power) Then Exit Function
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
'when it rounds to zero.
Private Function StringNearestBinary(Whole As StringBig, ByVal Exponent As Long, ByVal Precision As Long, ByVal Lowest As Long, Mantissa As StringBig, ByRef Power As Long) As Boolean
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
  'A first guess of the power of two that leaves Precision bits, then at most one step up.
  Power = (StringBigBits(Top) - StringBigBits(Bottom) - Precision)
  If (Power < Lowest) Then Power = Lowest
  Do
    Call StringBigCopy(Scaled, Top)
    Call StringBigCopy(Divisor, Bottom)
    If (Power > 0) Then Call StringBigShiftLeft(Divisor, Power) Else Call StringBigShiftLeft(Scaled, -Power)
    Call StringBigDivide(Scaled, Divisor, Mantissa, Rest)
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

'Sets a big number to a small one (0 to 65535).
Private Sub StringBigSet(Number As StringBig, ByVal Value As Long)
  ReDim Number.Limbs(0 To 7) As Long
  Number.Limbs(0) = Value
  If (Value = 0) Then Number.Count = 0 Else Number.Count = 1
End Sub

'Copies a big number.
Private Sub StringBigCopy(Target As StringBig, Source As StringBig)
  Dim Index As Long

  If (Source.Count = 0) Then
    Call StringBigSet(Target, 0)
    Exit Sub
  End If
  ReDim Target.Limbs(0 To (Source.Count - 1)) As Long
  For Index = 0 To (Source.Count - 1)
    Target.Limbs(Index) = Source.Limbs(Index)
  Next Index
  Target.Count = Source.Count
End Sub

'Makes room for Count limbs, keeping those there.
Private Sub StringBigReserve(Number As StringBig, ByVal Count As Long)
  If (Count > (UBound(Number.Limbs) + 1)) Then ReDim Preserve Number.Limbs(0 To (Count + 15)) As Long
End Sub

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
