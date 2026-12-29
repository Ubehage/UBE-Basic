Attribute VB_Name = "Strings"
'VB6's strings (VBA.Strings), as UBE library code. A String is the address of its characters (UTF-16, with a
'0 after the last), or 0 for the empty string; the LongLong just before the characters is their number. The
'compiler calls the Private procedures here for every String: a value stored is a new copy (StringCopy), a
'value replaced or a procedure's local String at its end is freed (StringFree). Memory is asked for, given
'back, copied and compared through the module Platform (std-lib\win-lib on Windows), so nothing here is tied
'to one system.
Option Explicit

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
