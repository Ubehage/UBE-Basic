Attribute VB_Name = "Strings"
'VB6's strings (VBA.Strings), as UBE library code. A String is the address of its characters (UTF-16, with a
'0 after the last), or 0 for the empty string; the LongLong just before the characters is their number. The
'compiler calls the Private procedures here for every String: a value stored is a new copy (StringCopy), a
'value replaced or a procedure's local String at its end is freed (StringFree). Their memory comes from
'Windows' process heap (the Declares below are the only part tied to Windows). Memory is read and written
'through the system, not with Peek and Poke, so a program that uses no String does not get their fault
'handling.
Option Explicit

Private Declare Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare Function HeapAlloc Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Bytes As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Address As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare Function CompareMemory Lib "ntdll" Alias "RtlCompareMemory" (ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As LongPtr

'The process heap, found at the first String made.
Private Heap As LongPtr

'Returns a new copy of a String (an empty one stays 0). Without memory for it: error 7 (Out of memory).
Private Function StringCopy(ByVal Text As LongPtr) As LongPtr
  Dim Length As LongLong
  Dim Block As LongPtr

  If (Text = 0) Then Exit Function
  Call CopyMemory(VarPtr(Length), (Text - 8), 8)
  If (Heap = 0) Then Heap = GetProcessHeap()
  Block = HeapAlloc(Heap, 0, ((Length * 2) + 10))
  If (Block = 0) Then Err.Raise 7
  Call CopyMemory(Block, VarPtr(Length), 8)
  Call CopyMemory((Block + 8), Text, ((Length * 2) + 2))
  StringCopy = (Block + 8)
End Function

'Gives back the memory of a String made by StringCopy (0 is nothing to free).
Private Sub StringFree(ByVal Text As LongPtr)
  If (Text <> 0) Then Call HeapFree(Heap, 0, (Text - 8))
End Sub

'Returns the number of characters of a String (VB6: Len).
Private Function StringLength(ByVal Text As LongPtr) As LongLong
  Dim Length As LongLong

  If (Text = 0) Then Exit Function
  Call CopyMemory(VarPtr(Length), (Text - 8), 8)
  StringLength = Length
End Function

'Returns a new String of Length characters (not 0), still to be filled in (its 0 at the end is written), or
'0 without memory for it: the routine the compiler called raises error 7 then (an error raised here would
'only end the caller's statement, not the caller).
Private Function StringMake(ByVal Length As LongLong) As LongPtr
  Dim Block As LongPtr
  Dim Zero As Integer

  If (Heap = 0) Then Heap = GetProcessHeap()
  Block = HeapAlloc(Heap, 0, ((Length * 2) + 10))
  If (Block = 0) Then Exit Function
  Call CopyMemory(Block, VarPtr(Length), 8)
  Call CopyMemory((Block + 8 + (Length * 2)), VarPtr(Zero), 2)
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
  If (FirstLength > 0) Then Call CopyMemory(Text, First, (FirstLength * 2))
  If (SecondLength > 0) Then Call CopyMemory((Text + (FirstLength * 2)), Second, (SecondLength * 2))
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
  Call CopyMemory(Text, VarPtr(Units(0)), (Length * 2))
  StringFromWhole = Text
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
    Index = (CompareMemory(First, Second, (Shorter * 2)) \ 2)
    If (Index < Shorter) Then
      Call CopyMemory(VarPtr(UnitA), (First + (Index * 2)), 2)
      Call CopyMemory(VarPtr(UnitB), (Second + (Index * 2)), 2)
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
