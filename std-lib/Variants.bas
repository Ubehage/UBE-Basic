Attribute VB_Name = "Variants"
'VB6's Variant, as UBE library code (owner, 2026-12-11: "Keep Variants fully as in VB6."). A Variant is the
'record VariantData below, which programs cannot name: Dim V As Variant (or a Dim without a type) is one. The
'compiler stores a value into it itself (its kind, number and text); the functions here read it. What VB6 does
'was measured with VB6 (2026-12-11).
Option Explicit

'A Variant: 24 bytes, the size of Windows' VARIANT. Kind is its VarType (vbEmpty 0, vbNull 1, vbInteger 2,
'vbLong 3, vbSingle 4, vbDouble 5, vbCurrency 6, vbDate 7, vbString 8, vbObject 9, vbError 10 (only a missing
'Optional parameter: Number 448), vbBoolean 11, vbDecimal 14, vbByte 17, vbLongLong 20, and UBE's vbLong128 128);
'Number holds a whole number, a Boolean (-1 or 0), a Currency's 1/10000ths, a Single's, Double's or Date's
'bits as a Double, or an object's address (0 for Nothing; the Variant holds a reference to it); Text holds a
'String's characters (else it is empty). A Long128 fills both: its low 64 bits in Number, its high 64 bits
'where Text is (as Windows' VARIANT holds a 16-byte Decimal), so Text is no String then. A Decimal (14) is laid
'out as Windows' DECIMAL, with Text left empty: its scale in byte 2 and its sign in byte 3 (beside Kind), its
'high 32 bits in bytes 4 to 7, its low 64 bits in Number (VariantDecimalBits).
'An array (vbArray 8192 plus its elements' VarType, 12 for Variants) has the address of its block in Number (as a
'dynamic array's place, 0 for none) and Text 0; the compiler copies and frees it (modEmit: EmitVariantArrayRoutines). The compiler's copy
'and free look at Kind first (modEmit: EmitRecordWalk, EmitVariantPut, EmitReleaseTemp), and code here that
'gives Text a String clears that place first when Kind is 128. The compiler writes these places directly
'(modEmit: EmitVariantStore) and copies and frees an object's reference (EmitRecordWalk), so their order and
'types must stay as they are.
Private Type VariantData
  Kind As Integer
  Number As LongLong
  Text As String
End Type

'Returns what a Variant holds, as a number (VB6: VarType): vbEmpty, vbNull, vbInteger and so on. A Long, as in VB6
'(measured 2026-12-24, scratchpad t301\fix2\vb6\u1: TypeName(VarType(5)) is "Long"; an Integer until 0.0.301's fix round 2).
Public Function VarType(Value As Variant) As Long
  VarType = HeldKind(Value)
End Function

'Returns a Variant's VarType without VB6's VT_BYREF (16384), which the call's Variant of an array variable passed
'itself to a ByRef Variant parameter has (modEmit: EmitLinkedArgument): its Number is then the address of the
'array's place, not of its block (HeldBlock).
Private Function HeldKind(Value As Variant) As Long
  HeldKind = Value.Kind
  If (HeldKind >= 16384) Then HeldKind = (HeldKind - 16384)
End Function

'Returns the address of the block of the array a Variant holds (0 for none): its Number, or for a caller's array
'passed itself (HeldKind) the block its place holds now.
Private Function HeldBlock(Value As Variant) As LongLong
  If (Value.Kind >= 16384) Then
    HeldBlock = PeekLongLong(Value.Number)
  Else
    HeldBlock = Value.Number
  End If
End Function

'Returns the name of what a Variant holds (VB6: TypeName): "Empty", "Null", "Integer", "Long", "Single",
'"Double", "Currency", "Date", "String", "Boolean", "Byte" or "LongLong"; for an object its class's name, or
'"Nothing" (VB6, measured 2026-12-12); for an array its elements' name and "()", as "Long()" or "Variant()"
'(VB6, measured 2026-12-14; an array of objects is "Object()", whatever their class). Without memory: error 7.
'It has no error handler, so when it succeeds it leaves Err as it was, as VB6 does. A store that fails for want of
'memory raises 7, which goes up from here; a name is never "", so a "" from ClassName is raised as 7 too.
Public Function TypeName(Value As Variant) As String
  If (Value.Kind = 9) Then
    If (Value.Number = 0) Then
      TypeName = "Nothing"
    Else
      TypeName = ClassName(Value.Number)
    End If
  ElseIf (Value.Kind >= 8192) Then
    TypeName = KindName(HeldKind(Value) - 8192) & "()"
  Else
    TypeName = KindName(Value.Kind)
  End If
  If (Len(TypeName) = 0) Then Err.Raise 7
End Function

'Returns the name of an object's class (TypeName), or "" without memory; its first statement is On Error Resume
'Next, so it keeps the caller's Err when it succeeds (the library's rule), and TypeName keeps Err. The object's
'first place points into its class's table, whose place before holds the class's entry, whose first place holds
'the class's name (modEmit: EmitClassRoutines). The name is read through a Variant that borrows it, cleared after
'the read also when the read failed (Resume Next skips the failed statement).
Private Function ClassName(ByVal Object As LongLong) As String
  'Resume Next: a name that could not be copied (no memory) gives "", and Borrowed is cleared all the same.
  On Error Resume Next
  Dim Borrowed As Variant

  Borrowed.Kind = 8
  PokeLongLong VarPtr(Borrowed) + 16, PeekLongLong(PeekLongLong(PeekLongLong(Object) - 8))
  ClassName = Borrowed.Text
  PokeLongLong VarPtr(Borrowed) + 16, 0
End Function

'Returns the name of a VarType (TypeName), "Object" for an object and "Variant" for an array's Variants.
'Without memory: error 7 (it has no error handler, so TypeName keeps Err when it succeeds).
Private Function KindName(ByVal Kind As Long) As String
  Select Case Kind
    Case 0
      KindName = "Empty"
    Case 1
      KindName = "Null"
    Case 2
      KindName = "Integer"
    Case 3
      KindName = "Long"
    Case 4
      KindName = "Single"
    Case 5
      KindName = "Double"
    Case 6
      KindName = "Currency"
    Case 7
      KindName = "Date"
    Case 8
      KindName = "String"
    Case 9
      KindName = "Object"
    Case 10
      KindName = "Error"
    Case 11
      KindName = "Boolean"
    Case 12
      KindName = "Variant"
    Case 14
      KindName = "Decimal"
    Case 17
      KindName = "Byte"
    Case 20
      KindName = "LongLong"
    Case 128
      KindName = "Long128"
    Case Else
      KindName = "Unknown"
  End Select
End Function

'Tells whether a Variant is Empty: never given a value, or given Empty (VB6: IsEmpty).
Public Function IsEmpty(Value As Variant) As Boolean
  IsEmpty = (Value.Kind = 0)
End Function

'Tells whether a Variant is Null (VB6: IsNull).
Public Function IsNull(Value As Variant) As Boolean
  IsNull = (Value.Kind = 1)
End Function

'Tells whether an Optional Variant parameter was left out (VB6: IsMissing, measured 2026-12-11): it then holds
'an error value (VarType 10, vbError) of 448, which stays missing when copied or passed on. Any other value,
'a typed one too, is not missing.
Public Function IsMissing(Value As Variant) As Boolean
  If (Value.Kind = 10) Then IsMissing = (Value.Number = 448)
End Function

'Tells whether a Variant holds an array (VB6: IsArray): its VarType has vbArray (8192) in it. IsArray of an
'array itself is True when the program is compiled (the compiler's checks), so only values come here.
Public Function IsArray(Value As Variant) As Boolean
  IsArray = ((Value.Kind And 8192) <> 0)
End Function

'Tells whether a Variant holds an object, also Nothing (VB6: IsObject, measured 2026-12-12).
Public Function IsObject(Value As Variant) As Boolean
  IsObject = (Value.Kind = 9)
End Function

'Returns a value as a Variant (VB6: CVar): it keeps its type (CVar(1) an Integer, CVar(1.5) a Double), Null
'and Empty stay, an object stays the object (VarType 9; VB6, measured 2026-12-13). The conversion is the
'parameter's store. Without memory (a String's copy): error 7. It has no error handler, so when it succeeds it
'leaves Err as it was, as VB6 does; a store that fails raises 7, which goes up from here (the Kind check after it
'is from the rule before 0.0.300, when a failed store was skipped and left the result Empty).
Public Function CVar(ByVal Value As Variant) As Variant
  If IsObject(Value) Then
    Set CVar = Value
  Else
    CVar = Value
    If (CVar.Kind <> Value.Kind) Then Err.Raise 7
  End If
End Function

'Returns a value as a Decimal (VB6: CDec, a Variant whose VarType is vbDecimal; since 0.0.271): as
'VariantToDecimal reads it, kept by VariantDecimal. Null is error 94, text that is no number error 13, a value
'beyond a Decimal's (79228162514264337593543950335 either way) error 6.
Public Function CDec(ByVal Value As Variant) As Variant
  Dim Scale As Long
  Dim Number As Long128

  On Error GoTo Failed
  Number = VariantToDecimal(Value, Scale)
  CDec = VariantDecimal(Number, Scale)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns an empty Variant: the word Empty where no Variant takes it directly (L = Empty, Empty + 1,
'Left$(Empty, 1)), under that name (the compiler's alias, modCheck AddLibraryAliases), so it is read as VB6 reads
'an empty Variant (measured 2026-12-18): 0, "" or False. It cannot fail.
Private Function VariantEmpty() As Variant
End Function

'Returns a Variant holding Null: the word Null written in an expression where no Variant takes it directly (-Null, Null + 1,
'Not Null, UCase(Null), If Null Then), under a name no program can write (the compiler's alias, modCheck
'AddLibraryAliases), so it works there as a Variant holding Null does, as in VB6 (measured 2026-12-24: -Null, Null + 1
'and UCase(Null) are Null, Null & "x" is "x", Null And 0 is 0, If Null Then is False). It cannot fail.
Private Function VariantNull() As Variant
  VariantNull = Null
End Function

'Returns its values as an array of Variants in a Variant (VB6: Array, measured 2026-12-14): VarType 8204, from
'0, so Array() has no elements (UBound -1). A module with Option Base 1 gets ArrayFromOne instead. Without
'memory: error 7. It has no error handler, so when it succeeds it leaves Err as it was, as VB6 does; a store that
'fails raises 7, which goes up from here (the Kind check after it is from the rule before 0.0.300).
Public Function Array(ParamArray Items() As Variant) As Variant
  Array = Items
  If (Array.Kind < 8192) Then Err.Raise 7
End Function

'Array in a module with Option Base 1 (VB6: Array follows the calling module's Option Base, measured
'2026-12-14): the same array, from 1; Array() then has UBound 0. Without memory: error 7; no error handler, as
'Array.
Public Function ArrayFromOne(ParamArray Items() As Variant) As Variant
  Dim Result As Variant

  Result = Items
  If (Result.Kind < 8192) Then Err.Raise 7
  'The lower bound: UBE's (64 bytes before the block, modEmit: BLOCK_LOCKS) and the SAFEARRAY's (one dimension).
  If (Result.Number <> 0) Then
    PokeLongLong (Result.Number - 64), 1
    PokeLong (Result.Number + 28), 1
  End If
  ArrayFromOne = Result
  If (ArrayFromOne.Kind < 8192) Then Err.Raise 7
End Function

'Raises an error when a Variant holds an object or an array, whose value is asked for: 438 for an object (VB6:
'Object doesn't support this property or method, measured 2026-12-12: the program's classes have no default
'member), 91 for Nothing (VB6: Object variable not set, measured for most uses; VB6 gives 13 for & and +), 13 for
'an array (VB6: Type mismatch, measured 2026-12-14: V + 1, V = V).
Private Sub RefuseNoValue(Value As Variant)
  If (Value.Kind >= 8192) Then Err.Raise 13
  If (Value.Kind <> 9) Then Exit Sub
  If (Value.Number = 0) Then Err.Raise 91
  Err.Raise 438
End Sub

'Reads a Variant as an object, where Set, Is or an object parameter takes it: the object it holds (0 for
'Nothing), not given a reference of its own; any other value raises error 424 (VB6: Object required, measured
'2026-12-12 with 5 and Empty).
Public Function VariantToObject(Value As Variant) As LongLong
  If (Value.Kind <> 9) Then Err.Raise 424
  VariantToObject = Value.Number
End Function

'Reads a Variant as the object of TypeOf (TypeOf V Is Class1): the object it holds, not given a reference of its
'own; Nothing raises error 91 (VB6: Object variable not set); any other value gives 0, and TypeOf is False
'(VB6, measured 2026-12-12 with 5 and Empty).
Public Function VariantTypeOfObject(Value As Variant) As LongLong
  If (Value.Kind <> 9) Then Exit Function
  If (Value.Number = 0) Then Err.Raise 91
  VariantTypeOfObject = Value.Number
End Function

'Tells whether a Variant holds a number (VB6: IsNumeric, measured 2026-12-11): Empty, a number and a Boolean
'do; Null, a Date and an object do not; a String does when UBE reads it as one ("&H10", " 12 ", "1e5"; not ""
'or "12abc"). UBE reads text by its own rules, not the PC's (owner, 2026-12-11). Without memory to read a String:
'error 7.
Public Function IsNumeric(Value As Variant) As Boolean
  On Error GoTo Failed
  'An array is no number (VB6, measured 2026-12-14).
  If (Value.Kind >= 8192) Then Exit Function
  Select Case Value.Kind
    Case 1, 7, 9, 10
      IsNumeric = False
    Case 8
      IsNumeric = StringIsNumber(Value.Text)
    Case Else
      IsNumeric = True
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Tells whether a Variant holds a Date (VB6: IsDate, measured 2026-12-11): a Date does, a String that reads as
'one (ISO, as StringToDate reads it) too; a number, Empty and Null do not.
Public Function IsDate(Value As Variant) As Boolean
  Select Case Value.Kind
    Case 7
      IsDate = True
    Case 8
      IsDate = DateIsText(Value.Text)
    Case Else
      IsDate = False
  End Select
End Function

'The routines below read a Variant's value as a typed value; the compiler calls them where a program reads
'one (modEmit: EmitVariantRead). They convert as a store into that type does (a String is read as a number,
'a number becomes text); Empty is 0, "" or False; Null is error 94 (VB6: Invalid use of Null). An error
'leaves the routine (Err.Raise), so the program's statement that read the Variant fails as in VB6.

'Returns a Variant's Single, Double or Date bits as a Double.
Private Function VariantBits(Value As Variant) As Double
  Dim D As Double

  PokeLongLong VarPtr(D), Value.Number
  VariantBits = D
End Function

'Returns a Variant's Currency (its 1/10000ths in Number).
Private Function VariantCurrencyBits(Value As Variant) As Currency
  Dim C As Currency

  PokeLongLong VarPtr(C), Value.Number
  VariantCurrencyBits = C
End Function

'Returns the Long128 a Variant of Kind 128 holds: its low 64 bits in Number, its high 64 bits where Text is.
'StrPtr reads the high bits without taking the Variant's address: an address taken (VarPtr) tells LLVM the
'Variant may change behind the caller's back, which made every caller of the Variant routines slower.
Private Function VariantLong128Bits(Value As Variant) As Long128
  Dim Wide As Long128
  Dim Low As Long128

  Wide = ((CLng128(StrPtr(Value.Text)) * 4294967296) * 4294967296)
  Low = Value.Number
  If (Low < 0) Then Low = (((Low + 9223372036854775807) + 9223372036854775807) + 2)
  VariantLong128Bits = (Wide + Low)
End Function

'Returns a Variant's value as a Long128 (as VariantToWhole, in 128 bits).
Private Function VariantToLong128(Value As Variant) As Long128
  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToLong128 = 0
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToLong128 = Value.Number
    Case 128
      VariantToLong128 = VariantLong128Bits(Value)
    Case 14
      VariantToLong128 = VariantDecimalWhole(Value)
    Case 4, 5, 7
      VariantToLong128 = VariantBits(Value)
    Case 6
      VariantToLong128 = VariantCurrencyBits(Value)
    Case 8
      VariantToLong128 = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the Decimal a Variant of Kind 14 holds as its digits with their sign (Decimals' form), and sets Scale to
'its scale, laid out as Windows' DECIMAL: its scale in byte 2, its sign in byte 3 (128: negative), its high 32
'bits in bytes 4 to 7 and its low 64 bits in Number.
Private Function VariantDecimalBits(Value As Variant, ByRef Scale As Long) As Long128
  Dim High As LongLong
  Dim Low As Long128

  Scale = PeekByte(VarPtr(Value) + 2)
  High = PeekLong(VarPtr(Value) + 4)
  If (High < 0) Then High = (High + 4294967296)
  Low = Value.Number
  If (Low < 0) Then Low = (Low + 18446744073709551616)
  VariantDecimalBits = (((CLng128(High) * 4294967296) * 4294967296) + Low)
  If ((PeekByte(VarPtr(Value) + 3) And 128) <> 0) Then VariantDecimalBits = -VariantDecimalBits
End Function

'Returns a Variant that holds a Decimal (Number: its digits with their sign; Scale: 0 to 28), kept as
'VariantDecimalBits reads it. Digits beyond 96 bits are error 6. A 0 has no sign (VB6 keeps the sign of "-0",
'which it writes as 0 and Str as " 0").
Private Function VariantDecimal(ByVal Number As Long128, ByVal Scale As Long) As Variant
  Dim Result As Variant
  Dim Size As Long128

  On Error GoTo Failed
  If ((Number > 79228162514264337593543950335) Or (Number < -79228162514264337593543950335)) Then Err.Raise 6
  If (Number < 0) Then Size = -Number Else Size = Number
  'Size fits 96 bits: its low 8 bytes are the Number, the next 4 the high part (no division, which is slow).
  Result.Kind = 14
  PokeLongLong (VarPtr(Result) + 8), PeekLongLong(VarPtr(Size))
  PokeByte (VarPtr(Result) + 2), Scale
  If (Number < 0) Then PokeByte (VarPtr(Result) + 3), 128
  PokeLong (VarPtr(Result) + 4), PeekLong(VarPtr(Size) + 8)
  VariantDecimal = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a Decimal's digits with their sign, and sets Scale to its scale, as CDec makes it
'(VB6, measured 2026-12-19): whole numbers, Booleans (-1, 0) and Empty (0) as they are, a Currency with its four
'places, a Double or Date by the 15 significant digits CStr writes and a Single by its 7, text read as a number
'(StringToDecimal: rounded half to even to at most 28 places), a Decimal as it is. Null is error 94, text that is
'no number error 13, a Single or Double beyond a Decimal error 6 (VariantDecimal checks the rest).
Private Function VariantToDecimal(Value As Variant, ByRef Scale As Long) As Long128
  Dim S As Single
  Dim D As Double

  On Error GoTo Failed
  Scale = 0
  Select Case Value.Kind
    Case 0
      VariantToDecimal = 0
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToDecimal = Value.Number
    Case 128
      VariantToDecimal = VariantLong128Bits(Value)
    Case 14
      VariantToDecimal = VariantDecimalBits(Value, Scale)
    Case 4
      S = VariantBits(Value)
      If Not ((S > -1E+30) And (S < 1E+30)) Then Err.Raise 6
      VariantToDecimal = StringToDecimal(CStr(S), Scale)
    Case 5, 7
      D = VariantBits(Value)
      If Not ((D > -1E+30) And (D < 1E+30)) Then Err.Raise 6
      VariantToDecimal = StringToDecimal(CStr(D), Scale)
    Case 6
      VariantToDecimal = Value.Number
      Scale = 4
    Case 8
      VariantToDecimal = StringToDecimal(Value.Text, Scale)
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns + - * or / (Operation as for VariantArithmeticAll: 9, 10, 11, 75) with a Decimal, as VB6 works it out
'(measured 2026-12-19): a Decimal, whatever the other is (a number of any type, a Date, a Boolean, Empty or text
'that is a number, each made a Decimal as CDec makes it: a Double by its 15 digits); the digits exact, then
'rounded (DecimalSum, DecimalProduct, DecimalQuotient). Beyond a Decimal is error 6 (also a Long128 operand that
'does not fit one), division by 0 or Empty error 11, text that is no number 13. Other operations are error 13
'(VariantArithmeticAll works out \, Mod and ^ itself).
Private Function VariantDecimalArithmetic(ByVal Operation As Long, LeftValue As Variant, RightValue As Variant) As Variant
  Dim A As Long128
  Dim B As Long128
  Dim LeftScale As Long
  Dim RightScale As Long
  Dim Scale As Long
  Dim Number As Long128

  On Error GoTo Failed
  A = VariantToDecimal(LeftValue, LeftScale)
  B = VariantToDecimal(RightValue, RightScale)
  If ((A > 79228162514264337593543950335) Or (A < -79228162514264337593543950335)) Then Err.Raise 6
  If ((B > 79228162514264337593543950335) Or (B < -79228162514264337593543950335)) Then Err.Raise 6
  Select Case Operation
    Case 9
      Number = DecimalSum(A, LeftScale, B, RightScale, Scale)
    Case 10
      Number = DecimalSum(A, LeftScale, -B, RightScale, Scale)
    Case 11
      Number = DecimalProduct(A, LeftScale, B, RightScale, Scale)
    Case 75
      Number = DecimalQuotient(A, LeftScale, B, RightScale, Scale)
    Case Else
      Err.Raise 13
  End Select
  VariantDecimalArithmetic = VariantDecimal(Number, Scale)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the Decimal a Variant of Kind 14 holds rounded half to even to a whole number (as VB6 reads one as a
'Byte, Integer or Long; exactly, where VB6 goes through a Double: 2.5000000000000000000000000001 is 3).
Private Function VariantDecimalWhole(Value As Variant) As Long128
  Dim Scale As Long
  Dim Number As Long128

  On Error GoTo Failed
  Number = VariantDecimalBits(Value, Scale)
  VariantDecimalWhole = DecimalRound(Number, Scale, 0)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the Decimal a Variant of Kind 14 holds as CStr writes it (DecimalText).
Private Function VariantDecimalText(Value As Variant) As String
  Dim Scale As Long
  Dim Number As Long128

  On Error GoTo Failed
  Number = VariantDecimalBits(Value, Scale)
  VariantDecimalText = DecimalText(Number, Scale)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the Decimal a Variant of Kind 14 holds as a Currency: rounded half to even to four places (VB6:
'2.00005 is 2, 2.00015 is 2.0002); beyond a Currency's range error 6.
Private Function VariantDecimalCurrency(Value As Variant) As Currency
  Dim Scale As Long
  Dim Number As Long128
  Dim C As Currency

  On Error GoTo Failed
  Number = VariantDecimalBits(Value, Scale)
  Number = DecimalRound(Number, Scale, 4)
  If ((Number > 9223372036854775807) Or (Number < (-9223372036854775807 - 1))) Then Err.Raise 6
  PokeLongLong VarPtr(C), Number
  VariantDecimalCurrency = C
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a whole number (for a Byte, Integer, Long or LongLong; the store narrows it). A
'Long128 beyond a LongLong is error 6.
Private Function VariantToWhole(Value As Variant) As LongLong
  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToWhole = 0
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToWhole = Value.Number
    Case 128
      VariantToWhole = VariantLong128Bits(Value)
    Case 14
      VariantToWhole = VariantDecimalWhole(Value)
    Case 4, 5, 7
      VariantToWhole = VariantBits(Value)
    Case 6
      VariantToWhole = VariantCurrencyBits(Value)
    Case 8
      VariantToWhole = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a whole number for a Byte (the store narrows it): a Boolean's True is 255, as in
'VB6 (owner, 2026-12-13: "255, like VB6"); any other value as VariantToWhole gives it.
Private Function VariantToByte(Value As Variant) As LongLong
  On Error GoTo Failed
  If (Value.Kind = 11) Then
    If (Value.Number <> 0) Then VariantToByte = 255
  Else
    VariantToByte = VariantToWhole(Value)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a Boolean.
Private Function VariantToBoolean(Value As Variant) As Boolean
  Dim Scale As Long

  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToBoolean = False
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToBoolean = (Value.Number <> 0)
    Case 128
      VariantToBoolean = (VariantLong128Bits(Value) <> 0)
    Case 14
      VariantToBoolean = (VariantDecimalBits(Value, Scale) <> 0)
    Case 4, 5, 7
      VariantToBoolean = (VariantBits(Value) <> 0)
    Case 6
      VariantToBoolean = (Value.Number <> 0)
    Case 8
      VariantToBoolean = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Tells whether a Variant used as a condition (If, Do While and the like) is True: Null counts as False, as
'in VB6.
Private Function VariantIsTrue(Value As Variant) As Boolean
  On Error GoTo Failed
  If (Value.Kind = 1) Then Exit Function
  VariantIsTrue = VariantToBoolean(Value)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a Double.
Private Function VariantToDouble(Value As Variant) As Double
  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToDouble = 0
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToDouble = Value.Number
    Case 128
      VariantToDouble = VariantLong128Bits(Value)
    Case 14
      VariantToDouble = VariantDecimalText(Value)
    Case 4, 5, 7
      VariantToDouble = VariantBits(Value)
    Case 6
      VariantToDouble = VariantCurrencyBits(Value)
    Case 8
      VariantToDouble = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Makes a value given to a Declare's ParamArray what the DLL takes (0.0.277; modEmit: EmitDeclareParamArray): a
'Currency or a Decimal becomes a Double of its value, as C's functions with a variable number of arguments take a
'number with a fraction (printf's %f). Other kinds stay as they are. The compiler calls it for the call's own copy,
'so the program's variable keeps its Currency or Decimal.
Private Sub VariantForDeclare(Value As Variant)
  Dim D As Double

  On Error GoTo Failed
  If ((Value.Kind = 6) Or (Value.Kind = 14)) Then
    D = VariantToDouble(Value)
    'The kind's whole first 8 bytes: a Decimal's scale, sign and high bits are there.
    PokeLongLong VarPtr(Value), 5
    PokeLongLong (VarPtr(Value) + 8), PeekLongLong(VarPtr(D))
  End If
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'After a Declare that gives a Variant (0.0.277; modEmit: EmitDeclareVariantResult): a String the DLL gave in it
'(Kind 8, the address of an OLE BSTR in Number, 0 for none) becomes the Variant's own String, with all its
'characters, and the BSTR, the program's once the DLL gave it, is freed. Without memory: error 7, the Variant
'Empty and the BSTR freed all the same.
Private Sub VariantFromDeclare(Value As Variant)
  Dim Address As LongLong

  On Error GoTo Failed
  If (Value.Kind <> 8) Then Exit Sub
  Address = Value.Number
  If (Address = 0) Then Exit Sub
  Value.Number = 0
  Value.Text = PlatformTakeOleText(Address)
  Exit Sub
Failed:
  Value.Kind = 0
  Err.Raise Err.Number
End Sub

'Returns a Variant's value as a Single.
Private Function VariantToSingle(Value As Variant) As Single
  Dim S As Single

  On Error GoTo Failed
  If (Value.Kind = 8) Then
    S = Value.Text
  ElseIf (Value.Kind = 14) Then
    S = VariantDecimalText(Value)
  Else
    S = VariantToDouble(Value)
  End If
  VariantToSingle = S
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a Currency.
Private Function VariantToCurrency(Value As Variant) As Currency
  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToCurrency = 0
    Case 1
      Err.Raise 94
    Case 2, 3, 11, 17, 20
      VariantToCurrency = Value.Number
    Case 128
      VariantToCurrency = VariantLong128Bits(Value)
    Case 14
      VariantToCurrency = VariantDecimalCurrency(Value)
    Case 4, 5, 7
      VariantToCurrency = VariantBits(Value)
    Case 6
      VariantToCurrency = VariantCurrencyBits(Value)
    Case 8
      VariantToCurrency = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a Date.
Private Function VariantToDate(Value As Variant) As Date
  Dim T As Date

  On Error GoTo Failed
  Select Case Value.Kind
    Case 1
      Err.Raise 94
    Case 7
      PokeLongLong VarPtr(T), Value.Number
    Case 8
      T = Value.Text
    Case Else
      T = VariantToDouble(Value)
  End Select
  VariantToDate = T
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as a String.
Private Function VariantToString(Value As Variant) As String
  Dim S As Single
  Dim T As Date

  On Error GoTo Failed
  Select Case Value.Kind
    Case 0
      VariantToString = ""
    Case 1
      Err.Raise 94
    Case 2, 3, 17, 20
      VariantToString = Value.Number
    Case 128
      VariantToString = VariantLong128Bits(Value)
    Case 14
      VariantToString = VariantDecimalText(Value)
    Case 11
      VariantToString = (Value.Number <> 0)
    Case 4
      S = VariantBits(Value)
      VariantToString = S
    Case 5
      VariantToString = VariantBits(Value)
    Case 6
      VariantToString = VariantCurrencyBits(Value)
    Case 7
      PokeLongLong VarPtr(T), Value.Number
      VariantToString = T
    Case 8
      VariantToString = Value.Text
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Variant's value as text for &: as VariantToString, but Null gives "" (VB6: Null & "x" is "x").
Private Function VariantToText(Value As Variant) As String
  On Error GoTo Failed
  If (Value.Kind = 1) Then Exit Function
  VariantToText = VariantToString(Value)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Makes a Variant hold its value as text, for the Mid statement that changes its characters (VB6, measured
'2026-12-12): 12345 becomes "12345", True "True", Empty ""; Null is error 94 and stays Null. Returns the VarType
'it had. Without memory: error 7, and the Variant keeps its value.
Private Function VariantMakeText(Value As Variant) As Long
  Dim Text As String
  Dim Old As Variant
  Dim Changed As Boolean

  On Error GoTo Failed
  VariantMakeText = Value.Kind
  If (Value.Kind = 8) Then Exit Function
  Text = VariantToString(Value)
  'What it held is a number, a Boolean, a Date or Empty (VariantToString refuses the rest): kept without memory.
  Old = Value
  Changed = True
  'A Long128's high bits are where Text goes: no String to free. Storing a whole value leaves them unfreed and
  'puts 0 there (VarPtr would tell LLVM the Variant may change behind the caller's back).
  If (Value.Kind = 128) Then Value = 0
  Value.Kind = 8
  Value.Number = 0
  Value.Text = Text
  Exit Function
Failed:
  If Changed Then Value = Old
  Err.Raise Err.Number
End Function

'The routines below serve a variable of a type (a number, Boolean, String or object) passed to a ByRef Variant
'parameter: VB6 passes the variable itself (measured 2026-12-12). The call gets a Variant of its own that holds
'the variable's value with its VarType, and the procedure a link to the variable: the address of what the
'caller wrote (modEmit: EmitLinkedArgument), the variable's address, its VarType and, for an object, its class
'(the address its objects' first place holds; 0 for none).

'Puts the value of the variable a link (Link) points to into a Variant, with the variable's VarType: the call's
'own Variant before the call, the parameter again after a store. What the Variant held is let go of (Old takes
'it over and lets go of it as the routine ends); an object gets one more reference.
Private Sub VariantLoadLinked(Value As Variant, ByVal Link As LongPtr)
  Dim Old As Variant
  Dim Target As LongPtr
  Dim Kind As Long
  Dim Number As LongLong
  Dim S As Single
  Dim D As Double
  Dim Wide As Long128

  On Error GoTo Failed
  Target = PeekLongPtr(Link)
  Kind = PeekLongLong(Link + 8)
  Call PlatformCopy(VarPtr(Old), VarPtr(Value), 24)
  PokeLongLong VarPtr(Value), 0
  PokeLongLong VarPtr(Value) + 8, 0
  PokeLongLong VarPtr(Value) + 16, 0
  If ((Kind = 16396) Or (Kind = 16393)) Then
    'A Variant passed itself to a ParamArray (VariantLoadHeld).
    VariantLoadHeld Value, Target
    Exit Sub
  End If
  If (Kind >= 8192) Then
    'A caller's array passed itself: the Variant holds its place (VB6's VT_BYREF), owning nothing.
    PokeLongLong VarPtr(Value), (Kind + 16384)
    PokeLongLong VarPtr(Value) + 8, Target
    Exit Sub
  End If
  Select Case Kind
    Case 2, 11
      Number = PeekInteger(Target)
    Case 3
      Number = PeekLong(Target)
    Case 17
      Number = PeekByte(Target)
    Case 4
      'A Single's bits as a Double's.
      PokeLong VarPtr(S), PeekLong(Target)
      D = S
      Number = PeekLongLong(VarPtr(D))
    Case 8
      Value.Text = TextAt(PeekLongLong(Target))
    Case 9
      'The object's count of references is at 8 (modEmit: @ube.obj.addref).
      Number = PeekLongLong(Target)
      If (Number <> 0) Then PokeLongLong (Number + 8), (PeekLongLong(Number + 8) + 1)
    Case 128
      'A Long128's 16 bytes, put in after its kind.
      Call PlatformCopy(VarPtr(Wide), Target, 16)
    Case Else
      'LongLong, Double, Currency and Date: their 8 bytes.
      Number = PeekLongLong(Target)
  End Select
  Value.Kind = Kind
  Value.Number = Number
  If (Kind = 128) Then Call PlatformCopy((VarPtr(Value) + 8), VarPtr(Wide), 16)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Reads the variable a ByRef Variant parameter (Value) was given itself (Link) into it again, before the
'procedure reads the parameter: the procedure may have changed the variable by its own name meanwhile (VB6
'reads the variable). An object variable gets its new object only when the call returns, so its parameter
'keeps what it holds.
Private Sub VariantReadLinked(Value As Variant, ByVal Link As LongPtr)
  On Error GoTo Failed
  'An object variable keeps its object until the call returns; an array's place is read at every use.
  If (PeekLongLong(Link + 8) = 9) Then Exit Sub
  If (PeekLongLong(Link + 8) = 16393) Then Exit Sub
  If (PeekLongLong(Link + 8) = 16396) Then
    VariantLoadLinked Value, Link
    Exit Sub
  End If
  If (PeekLongLong(Link + 8) >= 8192) Then Exit Sub
  If (PeekLongLong(Link + 8) = 12) Then Exit Sub
  VariantLoadLinked Value, Link
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Stores the value just stored into a ByRef Variant parameter (Value) into the variable of a type passed to it
'itself (Link), converted as a store into that type converts it: Null is error 94, text that is no number
'error 13, a value too large error 6, an object or Nothing error 13. Then the Variant holds the variable's
'value with its VarType (7 from "7", 2 from 2.5; VB6). An object variable takes its new object only when the
'call returns (VB6: its old object ends then; modEmit: EmitLinkedObjectsBack), so here the object is only
'checked: it must be of the variable's class (else error 13: VB6 takes it, and fails later), and a value that is
'no object is error 438 (91 when the variable holds Nothing; VB6). When a value does not fit, the Variant gets
'the variable's value back before the error is raised: the variable keeps its value.
Private Sub VariantStoreLinked(Value As Variant, ByVal Link As LongPtr)
  Dim Target As LongPtr
  Dim Kind As Long
  Dim Failure As Long
  Dim Small As Integer
  Dim L As Long
  Dim B As Byte
  Dim S As Single
  Dim D As Double
  Dim C As Currency
  Dim T As Date
  Dim Text As String
  Dim Old As LongLong
  Dim Wide As Long128

  On Error GoTo Failed
  Target = PeekLongPtr(Link)
  Kind = PeekLongLong(Link + 8)
  'The element of a Variant array passed itself is the parameter itself (VariantItemLink).
  If (Kind = 12) Then Exit Sub
  If ((Kind = 16396) Or (Kind = 16393)) Then
    VariantStoreHeld Value, Target, Link
    Exit Sub
  End If
  If (Kind >= 8192) Then
    VariantStoreLinkedArray Value, Target, Kind
    Exit Sub
  End If
  If (Kind = 9) Then
    If (Value.Kind <> 9) Then
      If (PeekLongLong(Target) = 0) Then Err.Raise 91
      Err.Raise 438
    End If
    If ((Value.Number <> 0) And (PeekLongLong(Link + 16) <> 0)) Then
      If (PeekLongLong(Value.Number) <> PeekLongLong(Link + 16)) Then Err.Raise 13
    End If
    Exit Sub
  End If
  If (Value.Kind = 9) Then Err.Raise 13
  Select Case Kind
    Case 2
      Small = VariantToWhole(Value)
      PokeInteger Target, Small
    Case 3
      L = VariantToWhole(Value)
      PokeLong Target, L
    Case 17
      'True is 255 in a Byte (VB6).
      B = VariantToByte(Value)
      PokeByte Target, B
    Case 11
      If VariantToBoolean(Value) Then PokeInteger Target, -1 Else PokeInteger Target, 0
    Case 4
      S = VariantToSingle(Value)
      PokeLong Target, PeekLong(VarPtr(S))
    Case 5
      D = VariantToDouble(Value)
      PokeLongLong Target, PeekLongLong(VarPtr(D))
    Case 6
      C = VariantToCurrency(Value)
      PokeLongLong Target, PeekLongLong(VarPtr(C))
    Case 7
      T = VariantToDate(Value)
      PokeLongLong Target, PeekLongLong(VarPtr(T))
    Case 8
      'The variable takes Text's characters, and Text its old ones, freed as the routine ends.
      Text = VariantToString(Value)
      Old = PeekLongLong(Target)
      PokeLongLong Target, PeekLongLong(VarPtr(Text))
      PokeLongLong VarPtr(Text), Old
    Case 128
      Wide = VariantToLong128(Value)
      Call PlatformCopy(Target, VarPtr(Wide), 16)
    Case Else
      PokeLongLong Target, VariantToWhole(Value)
  End Select
  VariantLoadLinked Value, Link
  Exit Sub
Failed:
  Failure = Err.Number
  VariantLoadLinked Value, Link
  Err.Raise Failure
End Sub

'Stores the value just stored into a ByRef Variant parameter (Value) into the array variable of a type passed
'to it itself (Place: the array's place; Kind: its VarType, VARIANT_ARRAY plus its elements'), as VB6 does
'(measured 2026-12-14): an array of the same type takes the array's place (a copy, as the store made it), its
'old elements given back; a fixed array is error 10 and keeps its elements (owner, 2026-12-14; VB6 sets them to
'0), as is a locked one; an object or Nothing (Set) is error 13; any other value, an array of another type
'too, error 458. Then the Variant holds the array's place again (VB6's VT_BYREF), and what was stored and not
'taken is given back. A Variant that still holds the place (an element was stored) is left as it is.
Private Sub VariantStoreLinkedArray(Value As Variant, ByVal Place As LongPtr, ByVal Kind As Long)
  Dim Old As Variant
  Dim Block As LongLong
  Dim Failure As Long

  On Error GoTo Failed
  If (Value.Kind = (Kind + 16384)) Then Exit Sub
  If (Value.Kind = Kind) Then
    Block = PeekLongLong(Place)
    If (Block <> 0) Then
      If (PeekLongLong(Block - 40) <> 0) Then Failure = 10
      If (PeekLong(Block + 8) <> 0) Then Failure = 10
    End If
    If (Failure = 0) Then
      'The array takes the new block; Old takes the old one and gives it back as the routine ends.
      PokeLongLong VarPtr(Old), Kind
      PokeLongLong VarPtr(Old) + 8, Block
      PokeLongLong Place, Value.Number
      PokeLongLong VarPtr(Value) + 8, 0
    End If
  ElseIf (Value.Kind = 9) Then
    Failure = 13
  Else
    Failure = 458
  End If
  'What was stored and not taken goes with Old.
  If (Failure <> 0) Then Call PlatformCopy(VarPtr(Old), VarPtr(Value), 24)
  PokeLongLong VarPtr(Value), (Kind + 16384)
  PokeLongLong VarPtr(Value) + 8, Place
  PokeLongLong VarPtr(Value) + 16, 0
  If (Failure <> 0) Then Err.Raise Failure
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Passes an element of the array a Variant holds (Indexes, Count as VariantItem's) itself to a ByRef Variant
'parameter (VB6, measured 2026-12-15): the array is locked meanwhile (its block goes into Slot, and the caller
'unlocks it when the call returns: modEmit EmitLinkedObjectsBack), so it cannot be given back or changed while
'the element is passed. Returns the address the parameter gets: a Variant element's own (its link's VarType 12:
'nothing to read or store through it), or Copy holding a typed element's value, with Link pointing to the
'element (its address, its VarType; VariantLoadLinked), so a store into the parameter reaches the element,
'converted to its type. Errors 13 and 9 as VariantItem's.
Private Function VariantItemLink(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long, Copy As Variant, ByVal Link As LongPtr, ByVal Slot As LongPtr) As LongPtr
  Dim Address As LongPtr
  Dim Block As LongLong
  Dim Kind As Long

  On Error GoTo Failed
  Address = VariantElementAddress(Value, Indexes, Count)
  Block = HeldBlock(Value)
  PokeLongLong Slot, Block
  PokeLong (Block + 8), (PeekLong(Block + 8) + 1)
  Kind = (HeldKind(Value) - 8192)
  PokeLongLong Link, Address
  PokeLongLong Link + 8, Kind
  PokeLongLong Link + 16, 0
  If (Kind = 12) Then
    VariantItemLink = Address
  Else
    VariantLoadLinked Copy, Link
    VariantItemLink = VarPtr(Copy)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Makes a ByRef Variant parameter hold its value as text for the Mid statement, as VariantMakeText does. A
'variable passed to it itself (Link: its link, 0 for none) that is no String is error 13, and nothing changes
'(VB6, measured 2026-12-12: also for a Long whose text would still be a number). Returns the VarType it had.
Private Function VariantMidLinked(Value As Variant, ByVal Link As LongPtr) As Long
  On Error GoTo Failed
  If (Link <> 0) Then
    If ((PeekLongLong(Link + 8) <> 8) And (PeekLongLong(Link + 8) <> 12) And (PeekLongLong(Link + 8) <> 16396)) Then Err.Raise 13
  End If
  VariantMidLinked = VariantMakeText(Value)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'The routines below serve a ParamArray of the program's own: its elements are the variables its caller passes
'themselves (VB6, measured 2026-12-15). Each element is a Variant of the array the call makes, with a link in the
'array's table (modEmit: ParamArrayPlace, EmitLinkedArgument) as a ByRef Variant parameter has: to a variable of a
'type as above, or (VarType 16396, VB6's VT_BYREF + VT_VARIANT) to a Variant passed itself, or (16393) to the
'Variant that holds what an object variable passed itself gets when its call returns (VariantPassLink).

'Fills an element (Value, empty) from the Variant it is linked to (Target): an array the Variant holds is reached
'through the Variant's place (VB6's VT_BYREF, owning nothing; HeldBlock), so a store into an element of it changes
'the Variant's array; anything else is copied (a String's characters, an object's reference).
Private Sub VariantLoadHeld(Value As Variant, ByVal Target As LongPtr)
  Dim Kind As Long
  Dim Number As LongLong

  On Error GoTo Failed
  Kind = PeekInteger(Target)
  If (Kind >= 16384) Then
    'Already a place (a caller's array passed itself), which owns nothing.
    Call PlatformCopy(VarPtr(Value), Target, 24)
    Exit Sub
  End If
  If (Kind >= 8192) Then
    PokeLongLong VarPtr(Value), (Kind + 16384)
    PokeLongLong VarPtr(Value) + 8, (Target + 8)
    Exit Sub
  End If
  Number = PeekLongLong(Target + 8)
  PokeLongLong VarPtr(Value) + 8, Number
  If (Kind = 8) Then
    Value.Kind = 8
    Value.Text = TextAt(PeekLongLong(Target + 16))
    Exit Sub
  End If
  'A Long128's high 64 bits are where Text is.
  If (Kind = 128) Then PokeLongLong VarPtr(Value) + 16, PeekLongLong(Target + 16)
  'The object's count of references is at 8 (modEmit: @ube.obj.addref).
  If ((Kind = 9) And (Number <> 0)) Then PokeLongLong (Number + 8), (PeekLongLong(Number + 8) + 1)
  'A Decimal's scale, sign and high 32 bits are in the 6 bytes after Kind.
  If (Kind = 14) Then PokeLongLong VarPtr(Value), PeekLongLong(Target) Else PokeLongLong VarPtr(Value), Kind
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Stores the value just stored into an element (Value) into the Variant it is linked to (Target; Link: the link).
'An element that still reaches the Variant's array (VariantLoadHeld) changed it already. Otherwise the Variant
'takes the value, and the element gets it again as VariantLoadHeld gives it. A Variant whose array is locked
'(an element of it is passed itself) keeps it: error 10, as a store into it (modEmit: EmitVariantPut). For an
'object variable (16393) the value must be an object of its class, as VariantStoreLinked checks one (13, 91, 438).
Private Sub VariantStoreHeld(Value As Variant, ByVal Target As LongPtr, ByVal Link As LongPtr)
  Dim Old As Variant
  Dim Kind As Long
  Dim Block As LongLong

  On Error GoTo Failed
  If (PeekLongLong(Link + 8) = 16393) Then
    If (Value.Kind <> 9) Then
      If (PeekLongLong(Target + 8) = 0) Then Err.Raise 91
      Err.Raise 438
    End If
    If ((Value.Number <> 0) And (PeekLongLong(Link + 16) <> 0)) Then
      If (PeekLongLong(Value.Number) <> PeekLongLong(Link + 16)) Then Err.Raise 13
    End If
  End If
  Kind = PeekInteger(Target)
  If (Value.Kind >= 16384) Then
    If (Value.Number = (Target + 8)) Then Exit Sub
    If ((Value.Kind = Kind) And (Value.Number = PeekLongLong(Target + 8))) Then Exit Sub
    'No element holds another array's place (EmitRecordCopy copies such an array).
    Err.Raise 5
  End If
  If ((Kind >= 8192) And (Kind < 16384)) Then
    Block = PeekLongLong(Target + 8)
    If (Block <> 0) Then
      If (PeekLong(Block + 8) <> 0) Then Err.Raise 10
    End If
  End If
  'The Variant takes the value; Old takes what it held and lets go of it as the routine ends.
  Call PlatformCopy(VarPtr(Old), Target, 24)
  Call PlatformCopy(Target, VarPtr(Value), 24)
  PokeLongLong VarPtr(Value), 0
  PokeLongLong VarPtr(Value) + 8, 0
  PokeLongLong VarPtr(Value) + 16, 0
  VariantLoadHeld Value, Target
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns the link an element gets for a Variant passed to a ParamArray that may have a link of its own (Existing,
'0 for none: Own, the link to the Variant itself, its VarType 16396): a variable of a type, a Variant or an array is
'reached through Existing, so the store goes on into it. A Variant element of an array (12) is the Variant
'itself: Own. An object variable (9) gets its object when its call returns, from the Variant that holds it: Own,
'as 16393 with the variable's class; one reached so already (16393) through Existing.
Private Function VariantPassLink(ByVal Existing As LongPtr, ByVal Own As LongPtr) As LongPtr
  Dim Kind As Long

  On Error GoTo Failed
  VariantPassLink = Own
  If (Existing = 0) Then Exit Function
  Kind = PeekLongLong(Existing + 8)
  VariantPassLink = Existing
  If (Kind = 12) Then
    VariantPassLink = Own
  ElseIf (Kind = 9) Then
    PokeLongLong Own + 8, 16393
    PokeLongLong Own + 16, PeekLongLong(Existing + 16)
    VariantPassLink = Own
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Passes an element of the array a Variant holds to a ParamArray, as VariantItemLink passes it to a ByRef Variant
'parameter: Copy (the element of the array the call makes) holds its value, linked to it. A Variant element is
'linked as a Variant passed itself (16396). Returns Copy's address.
Private Function VariantItemHeld(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long, Copy As Variant, ByVal Link As LongPtr, ByVal Slot As LongPtr) As LongPtr
  On Error GoTo Failed
  Call VariantItemLink(Value, Indexes, Count, Copy, Link, Slot)
  If (PeekLongLong(Link + 8) = 12) Then
    PokeLongLong Link + 8, 16396
    VariantLoadLinked Copy, Link
  End If
  VariantItemHeld = VarPtr(Copy)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Makes an element of a ParamArray (Value; Link: its link, 0 for none) hold its value as text for the Mid
'statement, as VariantMakeText does, whatever its variable is (VB6, measured 2026-12-15: no error for a Long).
'Returns the VarType it had.
Private Function VariantMidHeld(Value As Variant, ByVal Link As LongPtr) As Long
  On Error GoTo Failed
  VariantMidHeld = VariantMakeText(Value)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Ends the Mid statement on an element of a ParamArray (Value; Link: its link): a String or Variant variable gets
'the changed text (VariantStoreLinked); any other keeps its value, and the element holds it again (VB6, measured
'2026-12-15).
Private Sub VariantMidDone(Value As Variant, ByVal Link As LongPtr)
  On Error GoTo Failed
  If ((PeekLongLong(Link + 8) = 8) Or (PeekLongLong(Link + 8) = 16396)) Then
    VariantStoreLinked Value, Link
  Else
    VariantLoadLinked Value, Link
  End If
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns the elements of a Variant array joined, Separator between every two (VB6: Join of a Variant array,
'measured 2026-12-12): each as its text (VariantToString: Empty "", True "True"; Null is error 94). Place holds
'the address of the array's block (0: never dimensioned, which gives ""); Separator is a String's address, as
'Strings' StringJoinArray takes it. More than one dimension is error 5, as for a String array.
Private Function VariantJoinArray(ByVal Place As LongPtr, ByVal Separator As LongPtr) As String
  On Error GoTo Failed
  VariantJoinArray = VariantJoinWith(Place, TextAt(Separator))
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the elements of a Variant array joined with a space between every two (VB6: Join without its
'separator), as VariantJoinArray does.
Private Function VariantJoinSpaced(ByVal Place As LongPtr) As String
  On Error GoTo Failed
  VariantJoinSpaced = VariantJoinWith(Place, " ")
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Does the work of VariantJoinArray: every element's text into a String array, joined by Join of Strings. An
'element is read through Item, which borrows its bytes (its Text too) only until its text is made; the borrowed
'bytes are taken out of Item again before anything else can happen, also when making the text fails (an object
'or array in it is the element's, never given back through Item).
Private Function VariantJoinWith(ByVal Place As LongPtr, ByVal Separator As String) As String
  Dim Block As LongPtr
  Dim Dimensions As LongLong
  Dim Count As LongLong
  Dim Elements As LongPtr
  Dim Index As LongLong
  Dim Item As Variant
  Dim Texts() As String

  On Error GoTo Failed
  Block = PeekLongPtr(Place)
  If (Block = 0) Then Exit Function
  Dimensions = PeekInteger(Block)
  If (Dimensions <> 1) Then Err.Raise 5
  Count = PeekLongLong(Block - 24)
  If (Count = 0) Then Exit Function
  Elements = PeekLongPtr(Block + 16)
  ReDim Texts(0 To (Count - 1)) As String
  For Index = 0 To (Count - 1)
    Call PlatformCopy(VarPtr(Item), (Elements + (Index * 24)), 24)
    Texts(Index) = VariantToString(Item)
    PokeLongLong VarPtr(Item), 0
    PokeLongLong VarPtr(Item) + 8, 0
    PokeLongLong VarPtr(Item) + 16, 0
  Next Index
  VariantJoinWith = Join(Texts, Separator)
  Exit Function
Failed:
  PokeLongLong VarPtr(Item), 0
  PokeLongLong VarPtr(Item) + 8, 0
  PokeLongLong VarPtr(Item) + 16, 0
  Err.Raise Err.Number
End Function

'Returns the elements of the array a Variant holds joined, Separator between every two (VB6: Join(V), measured
'2026-12-14): an array of Strings or of Variants (each as its text, VariantJoinWith); an array of anything else
'is error 5, a Variant without an array error 13. An array without elements gives "", also one of another type
'(never dimensioned or erased: VB6, measured 2026-12-15; error 5 before 0.0.189).
Private Function VariantJoinHeld(Value As Variant, ByVal Separator As String) As String
  Dim Block As LongPtr
  Dim Dimensions As LongLong
  Dim Count As LongLong
  Dim Elements As LongPtr
  Dim Index As LongLong
  Dim Texts() As String

  On Error GoTo Failed
  If (Value.Kind < 8192) Then Err.Raise 13
  Block = HeldBlock(Value)
  If (Block = 0) Then Exit Function
  If (HeldKind(Value) = 8204) Then
    VariantJoinHeld = VariantJoinWith(VarPtr(Block), Separator)
    Exit Function
  End If
  If (HeldKind(Value) <> 8200) Then Err.Raise 5
  Dimensions = PeekInteger(Block)
  If (Dimensions <> 1) Then Err.Raise 5
  Count = PeekLongLong(Block - 24)
  If (Count = 0) Then Exit Function
  Elements = PeekLongPtr(Block + 16)
  ReDim Texts(0 To (Count - 1)) As String
  For Index = 0 To (Count - 1)
    Texts(Index) = TextAt(PeekLongPtr(Elements + (Index * 8)))
  Next Index
  VariantJoinHeld = Join(Texts, Separator)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a copy of the String whose characters are at Address (0 for ""), read through a Variant that borrows it
'only for the copy (as VariantJoinWith borrows an element).
Private Function TextAt(ByVal Address As LongPtr) As String
  Dim Borrowed As Variant

  On Error GoTo Failed
  Borrowed.Kind = 8
  PokeLongLong VarPtr(Borrowed) + 16, Address
  TextAt = Borrowed.Text
  PokeLongLong VarPtr(Borrowed) + 16, 0
  Exit Function
Failed:
  PokeLongLong VarPtr(Borrowed) + 16, 0
  Err.Raise Err.Number
End Function

'Returns the type a Variant's value counts as in arithmetic (VB6, measured 2026-12-11): Empty and a Boolean
'as an Integer, a String as a Double (read as a number), any other as its own kind.
Private Function VariantClass(ByVal Kind As Long) As Long
  Select Case Kind
    Case 0, 11
      VariantClass = 2
    Case 8
      VariantClass = 5
    Case Else
      VariantClass = Kind
  End Select
End Function

'Tells whether a kind (a VariantClass) is a whole number: Byte, Integer, Long, LongLong or Long128.
Private Function IsWholeClass(ByVal Kind As Long) As Boolean
  IsWholeClass = ((Kind = 17) Or (Kind = 2) Or (Kind = 3) Or (Kind = 20) Or (Kind = 128))
End Function

'Returns the larger of two whole-number kinds (Byte, Integer, Long, LongLong, Long128).
Private Function LargerWhole(ByVal First As Long, ByVal Other As Long) As Long
  If ((First = 128) Or (Other = 128)) Then
    LargerWhole = 128
  ElseIf ((First = 20) Or (Other = 20)) Then
    LargerWhole = 20
  ElseIf ((First = 3) Or (Other = 3)) Then
    LargerWhole = 3
  ElseIf ((First = 2) Or (Other = 2)) Then
    LargerWhole = 2
  Else
    LargerWhole = 17
  End If
End Function

'Returns the result of an operator with a Variant operand (the compiler calls it for each; Operation: the
'compiler's node kind, 8 negation, 9 +, 10 -, 11 *, 34 \, 35 Mod, 75 /, 76 ^), as VB6 works it out (measured
'2026-12-11): Null with anything is Null; + of two Strings (or a String and Empty) joins them; a String is read
'as a Double (error 13 when it is no number); Empty and Booleans count as Integers. The result takes the
'larger type of the two: Byte, Integer, Long, LongLong, Single, Double, Currency (a Double for * or / with a
'Single or Double), Date for + and - (Date - Date is a Double). A whole result that does not fit its type
'takes the next larger one (Byte, Integer, Long, LongLong, then a Double; VB6 goes from Long to Double), a
'Single one a Double; a Double or Currency that does not fit is error 6. / is a Double (a Single of Singles,
'Bytes, Integers), and division by 0 error 6 (VB6 with Variants); \ and Mod are whole numbers (Long but for
'Bytes and Integers, error 11 for 0); ^ is a Double.
'The common cases are worked out here, without the many Variants of VariantArithmeticAll (which gives the
'same results): + - * And Or Xor of two Longs whose result fits a Long, and Len of a String (0.0.162; measured
'2026-12-14: 3,000,000 rounds of + - * And Or Xor Len took 1.7 s, VB6 0.28 s); since 0.0.242 (T41) also
'+ - * / and the six comparisons of any two Bytes, Integers, Longs and Doubles, and Not, And, Or, Xor, Eqv and
'Imp of the whole ones (VariantLogic's rule): a whole result takes FitWhole's kind, a Double one stays a Double
'(/ always gives one, by 0 error 6), and the numbers compare as Doubles, which hold every Long exactly, as
'NumberOrder does (measured 2026-12-17: 5,000,000 Integer + took 0.31 s through VariantArithmeticAll, 0.06 s
'here; VB6 0.05 s).
Private Function VariantArithmetic(ByVal Operation As Long, LeftValue As Variant, RightValue As Variant) As Variant
  Dim W As LongLong
  Dim L As Long
  Dim I As Integer
  Dim By As Byte
  Dim Text As LongLong
  Dim LeftKind As Long
  Dim RightKind As Long
  Dim Order As Long
  Dim DA As Double
  Dim DB As Double
  Dim D As Double

  On Error GoTo Failed
  LeftKind = LeftValue.Kind
  RightKind = RightValue.Kind
  'Two Longs first, as before 0.0.242 (the checks of the wider path below cost them 15%, measured 2026-12-17).
  If ((LeftKind = 3) And (RightKind = 3)) Then
    Select Case Operation
      Case 9
        W = (LeftValue.Number + RightValue.Number)
      Case 10
        W = (LeftValue.Number - RightValue.Number)
      Case 11
        W = (LeftValue.Number * RightValue.Number)
      Case 16
        W = (LeftValue.Number And RightValue.Number)
      Case 17
        W = (LeftValue.Number Or RightValue.Number)
      Case 18
        W = (LeftValue.Number Xor RightValue.Number)
      Case Else
        W = 2147483648#
    End Select
    If ((W >= (-2147483647 - 1)) And (W <= 2147483647)) Then
      L = W
      VariantArithmetic = L
      Exit Function
    End If
  End If
  If (((LeftKind = 2) Or (LeftKind = 3) Or (LeftKind = 5) Or (LeftKind = 17)) And ((RightKind = 2) Or (RightKind = 3) Or (RightKind = 5) Or (RightKind = 17))) Then
    If ((LeftKind = 5) Or (RightKind = 5) Or (Operation = 75) Or (Operation >= 100)) Then
      If (LeftKind = 5) Then DA = VariantBits(LeftValue) Else DA = LeftValue.Number
      If (RightKind = 5) Then DB = VariantBits(RightValue) Else DB = RightValue.Number
      If (Operation >= 100) Then
        If (DA < DB) Then
          Order = -1
        ElseIf (DA > DB) Then
          Order = 1
        End If
        Select Case (Operation Mod 10)
          Case 1
            VariantArithmetic = (Order = 0)
          Case 2
            VariantArithmetic = (Order <> 0)
          Case 3
            VariantArithmetic = (Order < 0)
          Case 4
            VariantArithmetic = (Order > 0)
          Case 5
            VariantArithmetic = (Order <= 0)
          Case Else
            VariantArithmetic = (Order >= 0)
        End Select
        Exit Function
      End If
      Select Case Operation
        Case 9
          D = (DA + DB)
        Case 10
          D = (DA - DB)
        Case 11
          D = (DA * DB)
        Case 75
          If (DB = 0) Then Err.Raise 6
          D = (DA / DB)
        Case Else
          GoTo Other
      End Select
      VariantArithmetic = D
      Exit Function
    End If
    Select Case Operation
      Case 9
        W = (LeftValue.Number + RightValue.Number)
      Case 10
        W = (LeftValue.Number - RightValue.Number)
      Case 11
        W = (LeftValue.Number * RightValue.Number)
      Case 15
        W = (Not LeftValue.Number)
      Case 16
        W = (LeftValue.Number And RightValue.Number)
      Case 17
        W = (LeftValue.Number Or RightValue.Number)
      Case 18
        W = (LeftValue.Number Xor RightValue.Number)
      Case 19
        W = (LeftValue.Number Eqv RightValue.Number)
      Case 20
        W = (LeftValue.Number Imp RightValue.Number)
      Case Else
        GoTo Other
    End Select
    'VariantLogic's rule: the bits of two Bytes stay a Byte (Not 5 is 250).
    If ((LeftKind = 17) And (RightKind = 17) And (Operation >= 15) And (Operation <= 20)) Then W = (W And 255)
    'FitWhole's rule for the larger kind of the two: a Byte while it fits, then an Integer, a Long, a LongLong.
    If ((LeftKind = 17) And (RightKind = 17) And (W >= 0) And (W <= 255)) Then
      By = W
      VariantArithmetic = By
    ElseIf ((LeftKind <> 3) And (RightKind <> 3) And (W >= -32768) And (W <= 32767)) Then
      I = W
      VariantArithmetic = I
    ElseIf ((W >= (-2147483647 - 1)) And (W <= 2147483647)) Then
      L = W
      VariantArithmetic = L
    Else
      VariantArithmetic = W
    End If
    Exit Function
  ElseIf (LeftKind = 8) Then
    If (Operation = 54) Then
      Text = PeekLongLong(VarPtr(LeftValue) + 16)
      If (Text <> 0) Then L = PeekLongLong(Text - 8)
      VariantArithmetic = L
      Exit Function
    End If
  End If
  'A Decimal and a number, + - * / (0.0.272): straight to its routine, past VariantArithmeticAll's checks, which give
  'the same for operands that are no Null, object or array (measured 2026-12-19: 1,000,000 Decimal + took 115 ms
  'through VariantArithmeticAll, 50 ms straight).
  If ((LeftKind = 14) Or (RightKind = 14)) Then
    If ((Operation = 9) Or (Operation = 10) Or (Operation = 11) Or (Operation = 75)) Then
      If ((LeftKind <> 1) And (LeftKind <> 9) And (LeftKind < 8192) And (RightKind <> 1) And (RightKind <> 9) And (RightKind < 8192)) Then
        VariantArithmetic = VariantDecimalArithmetic(Operation, LeftValue, RightValue)
        Exit Function
      End If
    End If
  End If
Other:
  VariantArithmetic = VariantArithmeticAll(Operation, LeftValue, RightValue)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Does the work of VariantArithmetic for every case.
Private Function VariantArithmeticAll(ByVal Operation As Long, LeftValue As Variant, RightValue As Variant) As Variant
  Dim Zero As Variant
  Dim LeftClass As Long
  Dim RightClass As Long
  Dim Result As Long
  Dim A As LongLong
  Dim B As LongLong
  Dim W As LongLong
  Dim D As Double
  Dim DA As Double
  Dim DB As Double
  Dim C As Currency
  Dim S As Single
  Dim T As Date
  Dim L As Long
  Dim WA As Long128
  Dim WB As Long128
  Dim Wide As Long128
  Dim Overflow As Boolean

  On Error GoTo Failed
  RefuseNoValue LeftValue
  RefuseNoValue RightValue
  If (Operation >= 100) Then
    VariantArithmeticAll = VariantCompare(Operation, LeftValue, RightValue)
    Exit Function
  End If
  If ((Operation = 54) Or (Operation = 55)) Then
    'Len (54) and LenB (55): of the value as text, a Long; Null for Null (VB6).
    If (LeftValue.Kind = 1) Then
      VariantArithmeticAll = Null
    Else
      L = Len(VariantToText(LeftValue))
      If (Operation = 55) Then L = (L * 2)
      VariantArithmeticAll = L
    End If
    Exit Function
  End If
  If ((Operation >= 15) And (Operation <= 20)) Then
    VariantArithmeticAll = VariantLogic(Operation, LeftValue, RightValue)
    Exit Function
  End If
  If (Operation = 64) Then
    '&: Null & Null is Null, else the two as text (Null as "").
    If ((LeftValue.Kind = 1) And (RightValue.Kind = 1)) Then
      VariantArithmeticAll = Null
    Else
      VariantArithmeticAll = VariantToText(LeftValue) & VariantToText(RightValue)
    End If
    Exit Function
  End If
  If (Operation = 8) Then
    'Negation: 0 - the value, with 0 an Integer (VB6: -True is 1, -Byte an Integer, -"5" a Double).
    Zero = 0
    VariantArithmeticAll = VariantArithmetic(10, Zero, LeftValue)
    Exit Function
  End If
  If ((LeftValue.Kind = 1) Or (RightValue.Kind = 1)) Then
    VariantArithmeticAll = Null
    Exit Function
  End If
  'A Decimal: + - * / exact (VariantDecimalArithmetic); \ and Mod (whole numbers) and ^ (a Double) below, as for a
  'Double (VB6, measured 2026-12-19).
  If (((LeftValue.Kind = 14) Or (RightValue.Kind = 14)) And ((Operation = 9) Or (Operation = 10) Or (Operation = 11) Or (Operation = 75))) Then
    VariantArithmeticAll = VariantDecimalArithmetic(Operation, LeftValue, RightValue)
    Exit Function
  End If
  If (Operation = 9) Then
    If (((LeftValue.Kind = 8) Or (LeftValue.Kind = 0)) And ((RightValue.Kind = 8) Or (RightValue.Kind = 0)) And ((LeftValue.Kind = 8) Or (RightValue.Kind = 8))) Then
      VariantArithmeticAll = VariantToString(LeftValue) & VariantToString(RightValue)
      Exit Function
    End If
  End If
  LeftClass = VariantClass(LeftValue.Kind)
  RightClass = VariantClass(RightValue.Kind)
  If ((Operation = 34) Or (Operation = 35)) Then
    'Whole numbers, rounded half to even.
    If (IsWholeClass(LeftClass) And IsWholeClass(RightClass)) Then Result = LargerWhole(LeftClass, RightClass) Else Result = 3
    If ((LeftClass = 128) Or (RightClass = 128)) Then
      'With a Long128: a Long128 (the smallest \ -1, which does not fit one, a Double).
      WA = VariantToLong128(LeftValue)
      WB = VariantToLong128(RightValue)
      If (WB = 0) Then Err.Raise 11
      Wide = OperateLong128(Operation, WA, WB, Overflow)
      If Overflow Then
        D = WA
        VariantArithmeticAll = -D
      Else
        VariantArithmeticAll = Wide
      End If
      Exit Function
    End If
    A = VariantToWhole(LeftValue)
    B = VariantToWhole(RightValue)
    If (B = 0) Then Err.Raise 11
    If (Operation = 34) Then
      DA = A
      DB = B
      D = (DA / DB)
      If ((D >= 9.2E+18) Or (D <= -9.2E+18)) Then
        VariantArithmeticAll = D
        Exit Function
      End If
      W = (A \ B)
    Else
      W = (A Mod B)
    End If
    VariantArithmeticAll = FitWhole(W, Result)
    Exit Function
  End If
  DA = VariantToDouble(LeftValue)
  DB = VariantToDouble(RightValue)
  If (Operation = 76) Then
    D = (DA ^ DB)
    VariantArithmeticAll = D
    Exit Function
  End If
  If (Operation = 75) Then
    If (DB = 0) Then Err.Raise 6
    D = (DA / DB)
    If (((LeftClass = 4) Or IsSmallClass(LeftClass)) And ((RightClass = 4) Or IsSmallClass(RightClass)) And ((LeftClass = 4) Or (RightClass = 4))) Then
      S = D
      VariantArithmeticAll = S
    Else
      VariantArithmeticAll = D
    End If
    Exit Function
  End If
  '+, - and *.
  If ((LeftClass = 7) Or (RightClass = 7)) Then
    D = Operate(Operation, DA, DB)
    If ((Operation = 11) Or ((Operation = 10) And (LeftClass = 7) And (RightClass = 7))) Then
      VariantArithmeticAll = D
    Else
      T = D
      VariantArithmeticAll = T
    End If
  ElseIf ((LeftClass = 6) Or (RightClass = 6)) Then
    If ((Operation = 11) And ((LeftClass = 4) Or (LeftClass = 5) Or (RightClass = 4) Or (RightClass = 5))) Then
      D = (DA * DB)
      VariantArithmeticAll = D
    Else
      C = OperateCurrency(Operation, VariantToCurrency(LeftValue), VariantToCurrency(RightValue))
      VariantArithmeticAll = C
    End If
  ElseIf ((LeftClass = 5) Or (RightClass = 5)) Then
    D = Operate(Operation, DA, DB)
    VariantArithmeticAll = D
  ElseIf ((LeftClass = 4) Or (RightClass = 4)) Then
    D = Operate(Operation, DA, DB)
    If (((LeftClass = 4) Or IsSmallClass(LeftClass)) And ((RightClass = 4) Or IsSmallClass(RightClass)) And (D <= 3.40282346638529E+38) And (D >= -3.40282346638529E+38)) Then
      S = D
      VariantArithmeticAll = S
    Else
      VariantArithmeticAll = D
    End If
  ElseIf (IsWholeClass(LeftClass) And IsWholeClass(RightClass)) Then
    If ((LeftClass = 128) Or (RightClass = 128)) Then
      'With a Long128: a Long128, or a Double when the result does not fit one.
      Wide = OperateLong128(Operation, VariantToLong128(LeftValue), VariantToLong128(RightValue), Overflow)
      If Overflow Then
        D = Operate(Operation, DA, DB)
        VariantArithmeticAll = D
      Else
        VariantArithmeticAll = Wide
      End If
      Exit Function
    End If
    D = Operate(Operation, DA, DB)
    If ((D >= 9.2E+18) Or (D <= -9.2E+18)) Then
      VariantArithmeticAll = D
      Exit Function
    End If
    A = VariantToWhole(LeftValue)
    B = VariantToWhole(RightValue)
    Select Case Operation
      Case 9
        W = (A + B)
      Case 10
        W = (A - B)
      Case Else
        W = (A * B)
    End Select
    VariantArithmeticAll = FitWhole(W, LargerWhole(LeftClass, RightClass))
  Else
    Err.Raise 13
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the result of a comparison with a Variant (VariantArithmetic; Operation: 100 + the comparison, 1 =,
'2 <>, 3 <, 4 >, 5 <=, 6 >=, plus 10 when LeftValue is a typed value and 20 when RightValue is one), as VB6 compares
'(measured 2026-12-11): Null with anything is Null; Empty is "" against a String, else 0; two Strings compare
'by their characters' codes; two numbers (Booleans and Dates too) by value; a String and a number compare as
'text when the String is a typed value, as numbers when the number is a typed value and the String reads as
'one, and otherwise the number is the smaller. A Boolean (True or False) or Null.
Private Function VariantCompare(ByVal Operation As Long, LeftValue As Variant, RightValue As Variant) As Variant
  Dim Which As Long
  Dim LeftKind As Long
  Dim RightKind As Long
  Dim Order As Long
  Dim LeftText As String
  Dim RightText As String
  Dim DA As Double
  Dim DB As Double

  On Error GoTo Failed
  RefuseNoValue LeftValue
  RefuseNoValue RightValue
  Which = (Operation Mod 10)
  If ((LeftValue.Kind = 1) Or (RightValue.Kind = 1)) Then
    VariantCompare = Null
    Exit Function
  End If
  LeftKind = LeftValue.Kind
  RightKind = RightValue.Kind
  'Empty: "" against a String, else 0 (an Integer).
  If (LeftKind = 0) Then
    If (RightKind = 8) Then LeftKind = 8 Else LeftKind = 2
  End If
  If (RightKind = 0) Then
    If (LeftKind = 8) Then RightKind = 8 Else RightKind = 2
  End If
  If ((LeftKind = 8) And (RightKind = 8)) Then
    Order = TextOrder(VariantToText(LeftValue), VariantToText(RightValue))
  ElseIf ((LeftKind <> 8) And (RightKind <> 8)) Then
    Order = NumberOrder(LeftValue, RightValue)
  ElseIf ((((Operation \ 10) Mod 10) = 1) And (LeftKind = 8)) Or ((((Operation \ 10) Mod 10) = 2) And (RightKind = 8)) Then
    'The String is a typed value: the number is compared as text.
    Order = TextOrder(VariantToString(LeftValue), VariantToString(RightValue))
  ElseIf ((((Operation \ 10) Mod 10) = 1) And IsNumberText(VariantToText(RightValue))) Or ((((Operation \ 10) Mod 10) = 2) And IsNumberText(VariantToText(LeftValue))) Then
    'The number is a typed value and the String reads as one: as Doubles, with a Currency as Currencies, the text made
    'one itself (CurrencyTextOrder).
    If ((LeftKind = 6) Or (RightKind = 6)) Then
      Order = CurrencyTextOrder(LeftValue, RightValue, (LeftKind = 6))
    Else
      DA = VariantToDouble(LeftValue)
      DB = VariantToDouble(RightValue)
      If (DA < DB) Then
        Order = -1
      ElseIf (DA > DB) Then
        Order = 1
      End If
    End If
  ElseIf (LeftKind = 8) Then
    Order = 1
  Else
    Order = -1
  End If
  Select Case Which
    Case 1
      VariantCompare = (Order = 0)
    Case 2
      VariantCompare = (Order <> 0)
    Case 3
      VariantCompare = (Order < 0)
    Case 4
      VariantCompare = (Order > 0)
    Case 5
      VariantCompare = (Order <= 0)
    Case Else
      VariantCompare = (Order >= 0)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns -1, 0 or 1 as First is before, the same as or after Other, by their characters' codes.
Private Function TextOrder(ByVal First As String, ByVal Other As String) As Long
  If (First < Other) Then
    TextOrder = -1
  ElseIf (First > Other) Then
    TextOrder = 1
  End If
End Function

'Tells whether two numbers (their VariantClass and their values as Doubles) are compared as Singles: a Single
'with a Single or Double, both within a Single's range (VB6; beyond it they compare as Doubles).
Private Function IsSingleOrder(ByVal FirstClass As Long, ByVal SecondClass As Long, ByVal DA As Double, ByVal DB As Double) As Boolean
  If Not ((FirstClass = 4) Or (SecondClass = 4)) Then Exit Function
  If Not (((FirstClass = 4) Or (FirstClass = 5)) And ((SecondClass = 4) Or (SecondClass = 5))) Then Exit Function
  If ((DA > 3.40282346638529E+38) Or (DA < -3.40282346638529E+38)) Then Exit Function
  If ((DB > 3.40282346638529E+38) Or (DB < -3.40282346638529E+38)) Then Exit Function
  IsSingleOrder = True
End Function

'Returns -1, 0 or 1 as the number in First is smaller than, equal to or larger than the one in Other: whole
'numbers (and Booleans) exactly, a Currency with a whole number or a Currency exactly as ten-thousandths (also a
'LongLong beyond a Currency's range; with a Long128 as Doubles, which a Long128 always fits), a Currency with a
'Single or Double as Currencies (CurrencyFloatOrder), a Single with a Single or Double as Singles when both
'fit one (VB6, measured 2026-12-11: Single 5.4 = Double 5.4), else as Doubles.
Private Function NumberOrder(First As Variant, Other As Variant) As Long
  Dim A As LongLong
  Dim B As LongLong
  Dim DA As Double
  Dim DB As Double
  Dim SA As Single
  Dim SB As Single
  Dim FirstClass As Long
  Dim SecondClass As Long
  Dim WA As Long128
  Dim WB As Long128

  On Error GoTo Failed
  FirstClass = VariantClass(First.Kind)
  SecondClass = VariantClass(Other.Kind)
  If ((FirstClass = 14) Or (SecondClass = 14)) Then
    NumberOrder = DecimalNumberOrder(First, Other)
    Exit Function
  End If
  If (IsWholeClass(FirstClass) And IsWholeClass(SecondClass) And ((FirstClass = 128) Or (SecondClass = 128))) Then
    'With a Long128: exactly, in 128 bits.
    WA = VariantToLong128(First)
    WB = VariantToLong128(Other)
    If (WA < WB) Then
      NumberOrder = -1
    ElseIf (WA > WB) Then
      NumberOrder = 1
    End If
  ElseIf (IsWholeClass(FirstClass) And IsWholeClass(SecondClass)) Then
    A = VariantToWhole(First)
    B = VariantToWhole(Other)
    If (A < B) Then
      NumberOrder = -1
    ElseIf (A > B) Then
      NumberOrder = 1
    End If
  ElseIf (((FirstClass = 6) Or IsWholeClass(FirstClass)) And ((SecondClass = 6) Or IsWholeClass(SecondClass)) And (FirstClass <> 128) And (SecondClass <> 128)) Then
    WA = ScaledNumber(First, FirstClass)
    WB = ScaledNumber(Other, SecondClass)
    If (WA < WB) Then
      NumberOrder = -1
    ElseIf (WA > WB) Then
      NumberOrder = 1
    End If
  ElseIf (((FirstClass = 6) And ((SecondClass = 4) Or (SecondClass = 5))) Or ((SecondClass = 6) And ((FirstClass = 4) Or (FirstClass = 5)))) Then
    NumberOrder = CurrencyFloatOrder(First, Other, (FirstClass = 6))
  Else
    DA = VariantToDouble(First)
    DB = VariantToDouble(Other)
    If IsSingleOrder(FirstClass, SecondClass, DA, DB) Then
      SA = DA
      SB = DB
      DA = SA
      DB = SB
    End If
    If (DA < DB) Then
      NumberOrder = -1
    ElseIf (DA > DB) Then
      NumberOrder = 1
    End If
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns -1, 0 or 1 as First is below, equal to or above Other when one is a Currency and the other a Single or Double
'(IsFirstCurrency: which one is the Currency), as VB6 compares them (measured 2026-12-24, scratchpad
't301\fix2\vb6\q2: Variants 0@ and 0.00001 are equal, and
'1@ < 1E+20 is True with no error): the float made a Currency as a store makes it, rounded half to even, and beyond
'the Currency's range (its half past 922337203685477.5 on either side) larger or smaller by its sign.
Private Function CurrencyFloatOrder(First As Variant, Other As Variant, ByVal IsFirstCurrency As Boolean) As Long
  Dim Fixed As Currency
  Dim Made As Currency
  Dim Number As Double
  Dim Order As Long

  On Error GoTo Failed
  If IsFirstCurrency Then
    Fixed = VariantToCurrency(First)
    Number = VariantToDouble(Other)
  Else
    Fixed = VariantToCurrency(Other)
    Number = VariantToDouble(First)
  End If
  If (Number > 922337203685477.5) Then
    Order = -1
  ElseIf (Number < -922337203685477.5) Then
    Order = 1
  Else
    Made = Number
    If (Fixed < Made) Then
      Order = -1
    ElseIf (Fixed > Made) Then
      Order = 1
    End If
  End If
  If IsFirstCurrency Then CurrencyFloatOrder = Order Else CurrencyFloatOrder = -Order
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns -1, 0 or 1 as First is below, equal to or above Other when one is a Currency and the other a String that
'reads as a number (IsFirstCurrency: which one is the Currency), as VB6 compares them (measured 2026-12-24, scratchpad
't301\fix3\vb6\v1, v2 and v3): the text itself made a Currency as CCur makes it, rounded half to even at the fourth
'place ("0,00005" equals 0@ on that PC, "0,000050000000000000001" equals 0.0001@, "922337203685477,5806" equals that
'Currency), and beyond the Currency's range larger or smaller by its sign, with no error ("1E20" is larger than 0@).
Private Function CurrencyTextOrder(First As Variant, Other As Variant, ByVal IsFirstCurrency As Boolean) As Long
  Dim Fixed As Long128
  Dim Units As Long128
  Dim Fault As Long
  Dim Order As Long

  On Error GoTo Failed
  If IsFirstCurrency Then
    Fixed = ScaledNumber(First, 6)
    Units = StringCurrencyUnits(VariantToText(Other), Fault)
  Else
    Fixed = ScaledNumber(Other, 6)
    Units = StringCurrencyUnits(VariantToText(First), Fault)
  End If
  If (Fault = 6) Then
    'Beyond 128 bits: by the sign of the number the text reads as (VariantCompare checked that it reads as a Double).
    If IsFirstCurrency Then
      If (VariantToDouble(Other) < 0) Then Order = 1 Else Order = -1
    ElseIf (VariantToDouble(First) < 0) Then
      Order = 1
    Else
      Order = -1
    End If
  ElseIf (Fault <> 0) Then
    Err.Raise Fault
  ElseIf (Fixed < Units) Then
    Order = -1
  ElseIf (Fixed > Units) Then
    Order = 1
  End If
  If IsFirstCurrency Then CurrencyTextOrder = Order Else CurrencyTextOrder = -Order
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns -1, 0 or 1 as First is below, equal to or above Other when either holds a Decimal (NumberOrder), as VB6
'compares them (measured 2026-12-19): exactly, the other value made a Decimal as CDec makes it (a Double by its 15
'digits, so CDec(0.1) = 0.1 is True), a Long128 as it is; a Single, Double or Date beyond a Decimal's range is
'larger or smaller by its sign.
Private Function DecimalNumberOrder(First As Variant, Other As Variant) As Long
  Dim A As Long128
  Dim B As Long128
  Dim ScaleA As Long
  Dim ScaleB As Long
  Dim Beyond As Long

  On Error GoTo Failed
  A = OrderDigits(First, ScaleA, Beyond)
  If (Beyond <> 0) Then
    DecimalNumberOrder = Beyond
    Exit Function
  End If
  B = OrderDigits(Other, ScaleB, Beyond)
  If (Beyond <> 0) Then
    DecimalNumberOrder = -Beyond
    Exit Function
  End If
  DecimalNumberOrder = DecimalOrder(A, ScaleA, B, ScaleB)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a number in a Variant as digits and a scale for DecimalNumberOrder: a Long128 as it is, a Single, Double
'or Date by the 15 digits of its Double (VB6 compares a Single so too), any other as CDec makes it. A Single, Double
'or Date beyond a Decimal sets Beyond to its sign (1 or -1) instead.
Private Function OrderDigits(Value As Variant, ByRef Scale As Long, ByRef Beyond As Long) As Long128
  Dim D As Double

  On Error GoTo Failed
  Scale = 0
  Beyond = 0
  Select Case Value.Kind
    Case 128
      OrderDigits = VariantLong128Bits(Value)
    Case 4, 5, 7
      D = VariantBits(Value)
      OrderDigits = DoubleDigits(D, Scale, Beyond)
    Case Else
      OrderDigits = VariantToDecimal(Value, Scale)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Double as a Decimal's digits by its 15 significant digits (OrderDigits), and sets Scale; one beyond a
'Decimal (error 6 from StringToDecimal) sets Beyond to its sign instead. Any other error goes on to the caller.
Private Function DoubleDigits(ByVal D As Double, ByRef Scale As Long, ByRef Beyond As Long) As Long128
  On Error GoTo Outside
  If Not ((D > -1E+30) And (D < 1E+30)) Then GoTo Outside
  DoubleDigits = StringToDecimal(CStr(D), Scale)
  Exit Function
Outside:
  If ((Err.Number <> 0) And (Err.Number <> 6)) Then Err.Raise Err.Number
  If (D > 0) Then Beyond = 1 Else Beyond = -1
End Function

'Returns a Currency or a whole number (not a Long128) in a Variant as ten-thousandths in a Long128 (Class: its
'VariantClass), so the two compare exactly, also a LongLong beyond a Currency's range (NumberOrder).
Private Function ScaledNumber(Value As Variant, ByVal Class As Long) As Long128
  If (Class = 6) Then
    ScaledNumber = Value.Number
  Else
    ScaledNumber = (CLng128(VariantToWhole(Value)) * 10000)
  End If
End Function

'Tells whether a String reads as a number (as a store into a Double reads it).
Private Function IsNumberText(ByVal Text As String) As Boolean
  Dim D As Double

  On Error GoTo NoNumber
  D = Text
  IsNumberText = True
  Exit Function
NoNumber:
End Function

'Returns the result of Not, And, Or, Xor, Eqv or Imp with a Variant (VariantArithmetic; Operation: the
'compiler's node kind, 15 to 20; Not gets its operand twice), as VB6 works it out (measured 2026-12-11): two
'Booleans give a Boolean; otherwise the bits of whole numbers, of the larger type of the two (Empty and a
'Boolean count as Integers, a Byte stays a Byte: Not 5 is 250; any other type as a Long, or a LongLong when
'it does not fit one). With Null: Not Null, Xor and Eqv are Null; Null And 0 is 0 (False), Null Or -1 is -1
'(True), Null Imp -1 is -1 and 0 Imp Null is -1; any other is Null.
Private Function VariantLogic(ByVal Operation As Long, LeftValue As Variant, RightValue As Variant) As Variant
  Dim LeftClass As Long
  Dim RightClass As Long
  Dim Result As Long
  Dim A As LongLong
  Dim B As LongLong
  Dim W As LongLong
  Dim Truth As Boolean
  Dim WA As Long128
  Dim WB As Long128
  Dim Wide As Long128

  On Error GoTo Failed
  RefuseNoValue LeftValue
  RefuseNoValue RightValue
  If ((LeftValue.Kind = 1) Or (RightValue.Kind = 1)) Then
    VariantLogic = Null
    If ((Operation = 15) Or (Operation = 18) Or (Operation = 19)) Then Exit Function
    If ((LeftValue.Kind = 1) And (RightValue.Kind = 1)) Then Exit Function
    'The other value in 128 bits, so a Long128 is read in full.
    If (LeftValue.Kind = 1) Then
      WB = VariantToLong128(RightValue)
      If (((Operation = 16) And (WB = 0)) Or ((Operation = 17) And (WB = -1)) Or ((Operation = 20) And (WB = -1))) Then VariantLogic = RightValue
    Else
      WA = VariantToLong128(LeftValue)
      If (((Operation = 16) And (WA = 0)) Or ((Operation = 17) And (WA = -1))) Then VariantLogic = LeftValue
      If ((Operation = 20) And (WA = 0)) Then
        If (LeftValue.Kind = 11) Then
          Truth = True
          VariantLogic = Truth
        Else
          VariantLogic = FitWhole(-1, VariantLogicClass(VariantClass(LeftValue.Kind)))
        End If
      End If
    End If
    Exit Function
  End If
  If ((LeftValue.Kind = 11) And (RightValue.Kind = 11)) Then
    Truth = LogicOf(Operation, (LeftValue.Number <> 0), (RightValue.Number <> 0))
    VariantLogic = Truth
    Exit Function
  End If
  LeftClass = VariantLogicClass(VariantClass(LeftValue.Kind))
  RightClass = VariantLogicClass(VariantClass(RightValue.Kind))
  Result = LargerWhole(LeftClass, RightClass)
  If (Result = 128) Then
    'With a Long128: its 128 bits.
    WA = VariantToLong128(LeftValue)
    WB = VariantToLong128(RightValue)
    Select Case Operation
      Case 15
        Wide = (Not WA)
      Case 16
        Wide = (WA And WB)
      Case 17
        Wide = (WA Or WB)
      Case 18
        Wide = (WA Xor WB)
      Case 19
        Wide = (WA Eqv WB)
      Case Else
        Wide = (WA Imp WB)
    End Select
    VariantLogic = Wide
    Exit Function
  End If
  A = VariantToWhole(LeftValue)
  B = VariantToWhole(RightValue)
  Select Case Operation
    Case 15
      W = (Not A)
    Case 16
      W = (A And B)
    Case 17
      W = (A Or B)
    Case 18
      W = (A Xor B)
    Case 19
      W = (A Eqv B)
    Case Else
      W = (A Imp B)
  End Select
  If (Result = 17) Then W = (W And 255)
  VariantLogic = FitWhole(W, Result)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the type a kind (a VariantClass) counts as in Not, And, Or and the like: a whole number as it is, any
'other as a Long.
Private Function VariantLogicClass(ByVal Kind As Long) As Long
  If IsWholeClass(Kind) Then VariantLogicClass = Kind Else VariantLogicClass = 3
End Function

'Returns Not, And, Or, Xor, Eqv or Imp (Operation 15 to 20; Not of First) of two truth values.
Private Function LogicOf(ByVal Operation As Long, ByVal First As Boolean, ByVal Other As Boolean) As Boolean
  Select Case Operation
    Case 15
      LogicOf = Not First
    Case 16
      LogicOf = (First And Other)
    Case 17
      LogicOf = (First Or Other)
    Case 18
      LogicOf = (First Xor Other)
    Case 19
      LogicOf = (First Eqv Other)
    Case Else
      LogicOf = (First Imp Other)
  End Select
End Function

'Tells whether a kind (a VariantClass) is a Byte or an Integer: a Single with one stays a Single (VB6).
Private Function IsSmallClass(ByVal Kind As Long) As Boolean
  IsSmallClass = ((Kind = 17) Or (Kind = 2))
End Function

'Returns First + Other, First - Other or First * Other (Operation 9, 10 or 11) as Doubles (error 6 when it
'does not fit).
Private Function Operate(ByVal Operation As Long, ByVal First As Double, ByVal Other As Double) As Double
  On Error GoTo Failed
  Select Case Operation
    Case 9
      Operate = (First + Other)
    Case 10
      Operate = (First - Other)
    Case Else
      Operate = (First * Other)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns First + Other, First - Other or First * Other (Operation 9, 10 or 11) as Currencies (error 6 when
'it does not fit).
Private Function OperateCurrency(ByVal Operation As Long, ByVal First As Currency, ByVal Other As Currency) As Currency
  On Error GoTo Failed
  Select Case Operation
    Case 9
      OperateCurrency = (First + Other)
    Case 10
      OperateCurrency = (First - Other)
    Case Else
      OperateCurrency = (First * Other)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns First + Other, First - Other, First * Other, First \ Other or First Mod Other (Operation 9, 10,
'11, 34 or 35; Other is not 0 for the last two) as Long128s; Overflow is set, and 0 returned, when the result
'does not fit one.
Private Function OperateLong128(ByVal Operation As Long, ByVal First As Long128, ByVal Other As Long128, ByRef Overflow As Boolean) As Long128
  On Error GoTo TooLarge
  Select Case Operation
    Case 9
      OperateLong128 = (First + Other)
    Case 10
      OperateLong128 = (First - Other)
    Case 34
      OperateLong128 = (First \ Other)
    Case 35
      OperateLong128 = (First Mod Other)
    Case Else
      OperateLong128 = (First * Other)
  End Select
  Exit Function
TooLarge:
  Overflow = True
  Err.Clear
End Function

'Returns a whole number as a Variant of the kind Wanted (Byte 17, Integer 2, Long 3, LongLong 20 or Long128
'128), or of the next larger kind that holds it.
Private Function FitWhole(ByVal Number As LongLong, ByVal Wanted As Long) As Variant
  Dim By As Byte
  Dim I As Integer
  Dim L As Long
  Dim Wide As Long128

  If (Wanted = 128) Then
    Wide = Number
    FitWhole = Wide
  ElseIf ((Wanted = 17) And (Number >= 0) And (Number <= 255)) Then
    By = Number
    FitWhole = By
  ElseIf (((Wanted = 17) Or (Wanted = 2)) And (Number >= -32768) And (Number <= 32767)) Then
    I = Number
    FitWhole = I
  ElseIf ((Wanted <> 20) And (Number >= (-2147483647 - 1)) And (Number <= 2147483647)) Then
    L = Number
    FitWhole = L
  Else
    FitWhole = Number
  End If
End Function

'Fix, Int, Abs, Sgn, Round and Str of a Variant (the compiler calls these instead of Math's and Strings' when
'the argument is a Variant: modCheck's FloatVersion), as VB6 (measured 2026-12-12): the result keeps the
'Variant's type (a Byte stays a Byte, a Single a Single, a Date a Date), a Boolean or Empty gives an Integer, a
'String is read as a Double, a Decimal stays one (0.0.273); Null gives Null (Sgn: error 94); an error value is error
'13. They use On Error;
'the compiler keeps the program's Err around the call (modEmit's EmitCall).

'Returns Fix of a Variant (VariantMath).
Private Function VariantFix(Value As Variant) As Variant
  On Error GoTo Failed
  VariantFix = VariantMath(Value, 1, 0)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Int of a Variant (VariantMath).
Private Function VariantInt(Value As Variant) As Variant
  On Error GoTo Failed
  VariantInt = VariantMath(Value, 2, 0)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Abs of a Variant (VariantMath): Integer -32768 gives the Long 32768 (VB6); the Long -2147483648 gives
'a LongLong (VB6: a Double; UBE keeps a whole number whole in 64 bits); the smallest LongLong or Long128 gives a
'Double, as -V does.
Private Function VariantAbs(Value As Variant) As Variant
  On Error GoTo Failed
  VariantAbs = VariantMath(Value, 3, 0)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Round of a Variant to Decimals places (VariantMath; the places' rules are the typed Round's).
Private Function VariantRound(Value As Variant, Optional ByVal Decimals As Long = 0) As Variant
  On Error GoTo Failed
  VariantRound = VariantMath(Value, 4, Decimals)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Fix (Which 1), Int (2), Abs (3) or Round to Decimals places (4) of a Variant, in the type VB6 gives
'(above). Each typed value goes to the typed function, so the rules are the same.
Private Function VariantMath(Value As Variant, ByVal Which As Long, ByVal Decimals As Long) As Variant
  Dim I As Integer
  Dim B As Byte
  Dim L As Long
  Dim W As LongLong
  Dim S As Single
  Dim D As Double
  Dim C As Currency
  Dim T As Date
  Dim Wide As Long128
  Dim Number As Long128
  Dim Scale As Long

  On Error GoTo Failed
  Select Case Value.Kind
    Case 1
      VariantMath = Null
    Case 128
      'A Long128 stays one: only Abs changes it; Round checks its places.
      Wide = VariantLong128Bits(Value)
      If ((Which = 3) And (Wide < -170141183460469231731687303715884105727)) Then
        'Abs of the smallest Long128 is past a Long128: a Double, as -V gives (LANGUAGE.md: a result beyond a
        'Long128 becomes a Double). A typed Long128's Abs gives Overflow there, as VB6's of the smallest Long.
        VariantMath = -CDbl(Wide)
        Exit Function
      End If
      If (Which = 3) Then Wide = Abs(Wide)
      If (Which = 4) Then Wide = Round(Wide, Decimals)
      VariantMath = Wide
    Case 14
      'A Decimal stays one (VB6, measured 2026-12-19): Fix and Int at scale 0, Abs keeps the scale, Round half to
      'even to Decimals places when it has more (0 to any number; below 0 error 5).
      Number = VariantDecimalBits(Value, Scale)
      Select Case Which
        Case 1
          Number = (Number \ DecimalPower(Scale))
          Scale = 0
        Case 2
          If (Number < 0) Then
            If ((Number Mod DecimalPower(Scale)) <> 0) Then Number = ((Number \ DecimalPower(Scale)) - 1) Else Number = (Number \ DecimalPower(Scale))
          Else
            Number = (Number \ DecimalPower(Scale))
          End If
          Scale = 0
        Case 3
          If (Number < 0) Then Number = -Number
        Case Else
          If (Decimals < 0) Then Err.Raise 5
          If (Decimals < Scale) Then
            Number = DecimalRound(Number, Scale, Decimals)
            Scale = Decimals
          End If
      End Select
      VariantMath = VariantDecimal(Number, Scale)
    Case 0, 2, 11, 17, 3, 20
      'Whole numbers: only Abs changes them; Round checks its places.
      W = VariantToWhole(Value)
      If ((Which = 3) And (W < -9223372036854775807)) Then
        'Abs of the smallest LongLong is past a LongLong: a Double, as -V gives.
        VariantMath = -CDbl(W)
        Exit Function
      End If
      If (Which = 3) Then W = Abs(W)
      If (Which = 4) Then W = Round(W, Decimals)
      Select Case Value.Kind
        Case 17
          B = W
          VariantMath = B
        Case 3
          If (W > 2147483647) Then
            VariantMath = W
          Else
            L = W
            VariantMath = L
          End If
        Case 20
          VariantMath = W
        Case Else
          If (W > 32767) Then
            L = W
            VariantMath = L
          Else
            I = W
            VariantMath = I
          End If
      End Select
    Case 4
      S = VariantToSingle(Value)
      Select Case Which
        Case 1
          S = Fix(S)
        Case 2
          S = Int(S)
        Case 3
          S = Abs(S)
        Case Else
          S = Round(S, Decimals)
      End Select
      VariantMath = S
    Case 5, 8
      D = VariantToDouble(Value)
      Select Case Which
        Case 1
          D = Fix(D)
        Case 2
          D = Int(D)
        Case 3
          D = Abs(D)
        Case Else
          D = Round(D, Decimals)
      End Select
      VariantMath = D
    Case 6
      C = VariantToCurrency(Value)
      Select Case Which
        Case 1
          C = Fix(C)
        Case 2
          C = Int(C)
        Case 3
          C = Abs(C)
        Case Else
          C = Round(C, Decimals)
      End Select
      VariantMath = C
    Case 7
      T = VariantToDate(Value)
      Select Case Which
        Case 1
          T = Fix(T)
        Case 2
          T = Int(T)
        Case 3
          T = Abs(T)
        Case Else
          T = Round(T, Decimals)
      End Select
      VariantMath = T
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the sign of a Variant: -1, 0 or 1, an Integer (VB6: Sgn; Null is error 94, Empty 0).
Private Function VariantSgn(Value As Variant) As Integer
  Dim Scale As Long

  On Error GoTo Failed
  Select Case Value.Kind
    Case 1
      Err.Raise 94
    Case 0, 2, 3, 11, 17, 20
      VariantSgn = Sgn(VariantToWhole(Value))
    Case 128
      VariantSgn = Sgn(VariantLong128Bits(Value))
    Case 14
      VariantSgn = Sgn(VariantDecimalBits(Value, Scale))
    Case 4, 5, 7, 8
      VariantSgn = Sgn(VariantToDouble(Value))
    Case 6
      VariantSgn = Sgn(VariantToCurrency(Value))
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Str of a Variant: a number as Str writes it (" 2", "-2.75"), a Boolean "True" or "False", Empty " 0",
'a Date its text (VB6: Str of a Variant Date is its date text); Null gives Null.
Private Function VariantStr(Value As Variant) As Variant
  Dim S As Single
  Dim Text As String
  Dim C As Currency
  Dim B As Boolean

  On Error GoTo Failed
  Select Case Value.Kind
    Case 1
      VariantStr = Null
    Case 11
      B = VariantToBoolean(Value)
      VariantStr = Str(B)
    Case 0, 2, 3, 17, 20
      VariantStr = Str(VariantToWhole(Value))
    Case 128
      VariantStr = Str(VariantLong128Bits(Value))
    Case 14
      'As Str writes a Double: a space before a number that is not below 0, no 0 before the point.
      Text = VariantDecimalText(Value)
      If (Left$(Text, 1) = "-") Then
        If (Left$(Text, 3) = "-0.") Then Text = ("-" & Mid$(Text, 3))
      ElseIf (Left$(Text, 2) = "0.") Then
        Text = (" " & Mid$(Text, 2))
      Else
        Text = (" " & Text)
      End If
      VariantStr = Text
    Case 4
      S = VariantToSingle(Value)
      VariantStr = Str(S)
    Case 5, 8
      VariantStr = Str(VariantToDouble(Value))
    Case 6
      C = VariantToCurrency(Value)
      VariantStr = Str(C)
    Case 7
      VariantStr = VariantToString(Value)
    Case 9
      RefuseNoValue Value
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Str$ of a Variant: VariantStr's text, a String as VB6's $ functions give; Null is error 94 (Invalid use of Null),
'as in VB6 (measured 2026-12-24, scratchpad t301\fix2\vb6\u1; until 0.0.301's fix round 2 Str$ gave Null).
Private Function VariantStrText(Value As Variant) As String
  On Error GoTo Failed
  If (Value.Kind = 1) Then Err.Raise 94
  VariantStrText = VariantStr(Value)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Year, Month, Day, Hour, Minute, Second and Weekday, and StrConv, of a Variant (since 0.0.109; the compiler
'calls these instead of the Dates and Strings functions when the argument is a Variant: modCheck's
'FloatVersion): Null gives Null (VB6, measured 2026-12-12); any other value is read as a Date (or a String)
'and goes to the typed function. They use On Error; the compiler keeps the program's Err (EmitCall).

'Returns Year of a Variant: Null for Null, else Year of it read as a Date (an Integer).
Private Function VariantYear(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantYear = Null
  Else
    VariantYear = Year(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Month of a Variant: Null for Null, else Month of it read as a Date (an Integer).
Private Function VariantMonth(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantMonth = Null
  Else
    VariantMonth = Month(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Day of a Variant: Null for Null, else Day of it read as a Date (an Integer).
Private Function VariantDay(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantDay = Null
  Else
    VariantDay = Day(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Hour of a Variant: Null for Null, else Hour of it read as a Date (an Integer).
Private Function VariantHour(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantHour = Null
  Else
    VariantHour = Hour(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Minute of a Variant: Null for Null, else Minute of it read as a Date (an Integer).
Private Function VariantMinute(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantMinute = Null
  Else
    VariantMinute = Minute(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Second of a Variant: Null for Null, else Second of it read as a Date (an Integer).
Private Function VariantSecond(Value As Variant) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantSecond = Null
  Else
    VariantSecond = Second(VariantToDate(Value))
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns Weekday of a Variant: Null for Null, else Weekday of it read as a Date (an Integer).
Private Function VariantWeekday(Value As Variant, Optional ByVal FirstDayOfWeek As Long = 1) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantWeekday = Null
  Else
    VariantWeekday = Weekday(VariantToDate(Value), FirstDayOfWeek)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns StrConv of a Variant: Null for Null, else StrConv of its text (a String).
Private Function VariantStrConv(Value As Variant, ByVal Conversion As Long, Optional ByVal LocaleID As Long = 0) As Variant
  On Error GoTo Failed
  If (Value.Kind = 1) Then
    VariantStrConv = Null
  Else
    VariantStrConv = StrConv(VariantToString(Value), Conversion, LocaleID)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the bound of a dimension (from 1) of the array a Variant holds (VB6: LBound and UBound, measured
'2026-12-14): the lower one, or with Upper the upper one. Error 13 when it holds no array; 9 when it has no
'elements (after Erase) or not that dimension. The block (modEmit: BLOCK_LOCKS): its number of dimensions at 0 (an
'Integer), each dimension's lower bound from 64 bytes before it down, 16 bytes each, its number of elements 8 after it.
Private Function VariantBound(Value As Variant, ByVal Dimension As LongLong, ByVal Upper As Boolean) As LongLong
  Dim Block As LongLong
  Dim Place As LongLong

  On Error GoTo Failed
  If (Value.Kind < 8192) Then Err.Raise 13
  Block = HeldBlock(Value)
  If (Block = 0) Then Err.Raise 9
  If ((Dimension < 1) Or (Dimension > PeekInteger(Block))) Then Err.Raise 9
  Place = ((Block - 64) - ((Dimension - 1) * 16))
  VariantBound = PeekLongLong(Place)
  If Upper Then VariantBound = ((VariantBound + PeekLongLong(Place + 8)) - 1)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the element of the array a Variant holds at Count indexes (Indexes: the address of Count LongLongs, the
'first dimension's first; VB6: V(1, 2), measured 2026-12-14) as a Variant of the element's type: a copy of its
'String, its object (another reference), a copy of a Variant element (its array copied too). Error 13 when the
'Variant holds no array; 9 when it has no elements, other dimensions than indexes, or an index outside its
'dimension. The compiler calls it for an element read (modEmit: EmitVariantItem). An element is read from the
'array's block (modEmit: EmitArrayRoutines), the first index fastest; an object or Variant element is borrowed
'into Item for the copy only.
Private Function VariantItem(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long) As Variant
  Dim Address As LongPtr
  Dim Item As Variant
  Dim By As Byte
  Dim I As Integer
  Dim L As Long
  Dim W As LongLong
  Dim Wide As Long128
  Dim Sg As Single
  Dim D As Double
  Dim C As Currency
  Dim T As Date
  Dim B As Boolean

  On Error GoTo Failed
  Address = VariantElementAddress(Value, Indexes, Count)
  Select Case (HeldKind(Value) - 8192)
    Case 2
      I = PeekInteger(Address)
      VariantItem = I
    Case 3
      L = PeekLong(Address)
      VariantItem = L
    Case 4
      Call PlatformCopy(VarPtr(Sg), Address, 4)
      VariantItem = Sg
    Case 5
      Call PlatformCopy(VarPtr(D), Address, 8)
      VariantItem = D
    Case 6
      Call PlatformCopy(VarPtr(C), Address, 8)
      VariantItem = C
    Case 7
      Call PlatformCopy(VarPtr(T), Address, 8)
      VariantItem = T
    Case 8
      VariantItem = TextAt(PeekLongPtr(Address))
    Case 9
      Item.Kind = 9
      PokeLongLong VarPtr(Item) + 8, PeekLongLong(Address)
      Set VariantItem = Item
      PokeLongLong VarPtr(Item), 0
      PokeLongLong VarPtr(Item) + 8, 0
    Case 11
      B = (PeekInteger(Address) <> 0)
      VariantItem = B
    Case 12
      Call PlatformCopy(VarPtr(Item), Address, 24)
      If (Item.Kind = 9) Then
        Set VariantItem = Item
      Else
        VariantItem = Item
      End If
      PokeLongLong VarPtr(Item), 0
      PokeLongLong VarPtr(Item) + 8, 0
      PokeLongLong VarPtr(Item) + 16, 0
    Case 17
      By = PeekByte(Address)
      VariantItem = By
    Case 20
      W = PeekLongLong(Address)
      VariantItem = W
    Case 128
      Call PlatformCopy(VarPtr(Wide), Address, 16)
      VariantItem = Wide
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  PokeLongLong VarPtr(Item), 0
  PokeLongLong VarPtr(Item) + 8, 0
  PokeLongLong VarPtr(Item) + 16, 0
  Err.Raise Err.Number
End Function

'Returns the address of the element of the array a Variant holds at Count indexes (Indexes: the address of Count
'LongLongs, the first dimension's first), as VariantItem finds it: error 13 when the Variant holds no array; 9
'when it has no elements, other dimensions than indexes, or an index outside its dimension (VB6, measured
'2026-12-14).
Private Function VariantElementAddress(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long) As LongPtr
  Dim Block As LongLong
  Dim Dimension As LongLong
  Dim Index As LongLong
  Dim Lower As LongLong
  Dim Number As LongLong
  Dim At As LongLong
  Dim Stride As LongLong

  On Error GoTo Failed
  If (Value.Kind < 8192) Then Err.Raise 13
  Block = HeldBlock(Value)
  If (Block = 0) Then Err.Raise 9
  If (PeekInteger(Block) <> Count) Then Err.Raise 9
  Stride = 1
  For Dimension = 0 To (Count - 1)
    Index = PeekLongLong(Indexes + (Dimension * 8))
    Lower = PeekLongLong((Block - 64) - (Dimension * 16))
    Number = PeekLongLong((Block - 56) - (Dimension * 16))
    If (Index < Lower) Then Err.Raise 9
    If ((Index - Lower) >= Number) Then Err.Raise 9
    At = (At + ((Index - Lower) * Stride))
    Stride = (Stride * Number)
  Next Dimension
  VariantElementAddress = (PeekLongPtr(Block + 16) + (At * PeekLongLong(Block - 32)))
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the address of the Variant that is an element of the Variant array a Variant holds (Indexes, Count as
'VariantItem's), for a store into the array that element holds in turn (V(1)(2) = 5 changes V's element itself;
'VB6, measured 2026-12-14). Error 13 when the Variant holds no array of Variants, 9 as VariantElementAddress.
Private Function VariantItemPlace(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long) As LongPtr
  On Error GoTo Failed
  If (HeldKind(Value) <> 8204) Then Err.Raise 13
  VariantItemPlace = VariantElementAddress(Value, Indexes, Count)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the address of the String that the Mid statement changes in the element of the array a Variant holds
'(Indexes, Count as VariantItem's), as VB6 does (measured 2026-12-15): of a String array the element itself; of
'a Variant array the element, made text first (VariantMakeText: 5 becomes "5", Null is error 94 and stays);
'of any other array error 13. Errors 13 and 9 as VariantElementAddress. A Variant element is worked on in
'Element, which borrows its bytes and always puts them back (GiveBack).
Private Function VariantItemText(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long) As LongPtr
  Dim Address As LongPtr
  Dim Element As Variant
  Dim Borrowed As Long
  Dim Failure As Long

  On Error GoTo Failed
  Address = VariantElementAddress(Value, Indexes, Count)
  Select Case (HeldKind(Value) - 8192)
    Case 8
      VariantItemText = Address
    Case 12
      Call PlatformCopy(VarPtr(Element), Address, 24)
      Borrowed = 12
      Call VariantMakeText(Element)
      GiveBack Element, Address, Borrowed
      'A Variant's Text is at 16.
      VariantItemText = (Address + 16)
    Case Else
      Err.Raise 13
  End Select
  Exit Function
Failed:
  Failure = Err.Number
  GiveBack Element, Address, Borrowed
  Err.Raise Failure
End Function

'Stores a value (Item) into the element of the array a Variant holds (Indexes, Count as VariantItem's), as VB6
'does (measured 2026-12-14): converted to the element's type as a store into a variable of that type converts it
'(into a Long "8" is 8, "x" error 13, 3E9 error 6, 2.5 is 2; into a String 12 is "12"; Null error 94 but into a
'Variant), a Variant element takes the value with its own type (an array too, copied). Bounds are checked
'first, so the program's value was worked out before (V(9) = F() calls F, then error 9). IsSet (Set V(0) = X):
'the value is an object, for an element of an Object or Variant array (another is error 13). Without Set, an
'object element is error 91 (Nothing) or 438, and an object value too. On an error the element keeps its value,
'but for a copy that ran out of memory: then it holds what was copied (as any Variant store, error 7 after it).
'An object or Variant element is worked on in Element, which borrows its bytes (Borrowed: 9 the object, 12 the
'whole Variant) and always puts them back, also on an error: they are the array's.
Private Sub VariantItemStore(Value As Variant, ByVal Indexes As LongPtr, ByVal Count As Long, Item As Variant, ByVal IsSet As Long)
  Dim Address As LongPtr
  Dim Element As Variant
  Dim Borrowed As Long
  Dim Failure As Long
  Dim Small As Integer
  Dim L As Long
  Dim B As Byte
  Dim S As Single
  Dim D As Double
  Dim C As Currency
  Dim T As Date
  Dim Text As String
  Dim Old As LongLong
  Dim Wide As Long128

  On Error GoTo Failed
  Address = VariantElementAddress(Value, Indexes, Count)
  If (IsSet <> 0) Then
    Select Case (HeldKind(Value) - 8192)
      Case 9
        'Element borrows the object the element holds; Set gives it back and takes the new one.
        Element.Kind = 9
        PokeLongLong VarPtr(Element) + 8, PeekLongLong(Address)
        Borrowed = 9
        Set Element = Item
      Case 12
        Call PlatformCopy(VarPtr(Element), Address, 24)
        Borrowed = 12
        Set Element = Item
      Case Else
        Err.Raise 13
    End Select
    GiveBack Element, Address, Borrowed
    Exit Sub
  End If
  If ((HeldKind(Value) - 8192) = 9) Then
    If (PeekLongLong(Address) = 0) Then Err.Raise 91
    Err.Raise 438
  End If
  If (Item.Kind = 9) Then RefuseNoValue Item
  Select Case (HeldKind(Value) - 8192)
    Case 2
      Small = VariantToWhole(Item)
      PokeInteger Address, Small
    Case 3
      L = VariantToWhole(Item)
      PokeLong Address, L
    Case 17
      B = VariantToByte(Item)
      PokeByte Address, B
    Case 11
      If VariantToBoolean(Item) Then PokeInteger Address, -1 Else PokeInteger Address, 0
    Case 4
      S = VariantToSingle(Item)
      PokeLong Address, PeekLong(VarPtr(S))
    Case 5
      D = VariantToDouble(Item)
      PokeLongLong Address, PeekLongLong(VarPtr(D))
    Case 6
      C = VariantToCurrency(Item)
      PokeLongLong Address, PeekLongLong(VarPtr(C))
    Case 7
      T = VariantToDate(Item)
      PokeLongLong Address, PeekLongLong(VarPtr(T))
    Case 8
      'The element takes Text's characters, and Text its old ones, freed as the routine ends.
      Text = VariantToString(Item)
      Old = PeekLongLong(Address)
      PokeLongLong Address, PeekLongLong(VarPtr(Text))
      PokeLongLong VarPtr(Text), Old
    Case 12
      'Element borrows the element's bytes; the copy gives back what it held.
      Call PlatformCopy(VarPtr(Element), Address, 24)
      Borrowed = 12
      Element = Item
      GiveBack Element, Address, Borrowed
    Case 20
      PokeLongLong Address, VariantToWhole(Item)
    Case 128
      Wide = VariantToLong128(Item)
      Call PlatformCopy(Address, VarPtr(Wide), 16)
    Case Else
      Err.Raise 13
  End Select
  Exit Sub
Failed:
  Failure = Err.Number
  GiveBack Element, Address, Borrowed
  Err.Raise Failure
End Sub

'Puts the bytes a Variant (Element) borrowed from an element back into it (Address; Borrowed: 9 an object
'element's object, 12 a whole Variant element, 0 nothing borrowed), and empties Element without freeing what
'it holds: that is the element's. Borrowed becomes 0, so the bytes go back once.
Private Sub GiveBack(Element As Variant, ByVal Address As LongPtr, Borrowed As Long)
  If (Borrowed = 9) Then
    PokeLongLong Address, PeekLongLong(VarPtr(Element) + 8)
  ElseIf (Borrowed = 12) Then
    Call PlatformCopy(Address, VarPtr(Element), 24)
  End If
  Borrowed = 0
  PokeLongLong VarPtr(Element), 0
  PokeLongLong VarPtr(Element) + 8, 0
  PokeLongLong VarPtr(Element) + 16, 0
End Sub

'Returns the result of a string function given a Variant (the compiler calls it for each; Operation: the
'function, 1 Mid, 2 Left, 3 Right, 4 InStr, 5 StrComp, 6 String, 7 Hex, 8 CStr, 9 CLng, 10 UCase, 11 LCase,
'12 Trim, 13 LTrim, 14 RTrim, 15 Space, 16 Oct, 17 LBound, 18 UBound; plus 100 times how many arguments were given; plus 1000 when it was
'written with $). Every argument comes as a Variant (Third and Fourth are
'First again when there is none). As VB6 (measured 2026-12-11): Null where the function takes text gives
'Null (written with $, error 94: VB6's $ functions give a String); Null where it takes a number is error 94,
'and so is CStr or CLng of Null. Hex and Oct show as many digits as the Variant's type has (Byte 2, Integer 4, Long 8,
'LongLong 16); a Single, Double, Currency, Date or String as a Long, or a LongLong when it does not fit one. InStr's
'fourth argument and StrComp's third (how to compare, 0.0.296) are read as numbers first, so Null there is error 94
'even when a String is Null (VB6, measured 2026-12-22).
Private Function VariantFunction(ByVal Operation As Long, First As Variant, Other As Variant, Third As Variant, Fourth As Variant) As Variant
  Dim Code As Long
  Dim Given As Long
  Dim Text As String
  Dim Part As String
  Dim Start As LongLong
  Dim Count As LongLong
  Dim W As LongLong
  Dim By As Byte
  Dim I As Integer
  Dim L As Long
  Dim Wide As Long128

  On Error GoTo Failed
  Code = (Operation Mod 100)
  Given = ((Operation \ 100) Mod 10)
  Select Case Code
    Case 1, 2, 3
      If (First.Kind = 1) Then GoTo GivesNull
      Text = VariantToString(First)
      Start = VariantToWhole(Other)
      If (Code = 2) Then
        VariantFunction = Left$(Text, Start)
      ElseIf (Code = 3) Then
        VariantFunction = Right$(Text, Start)
      ElseIf (Given = 3) Then
        VariantFunction = Mid$(Text, Start, VariantToWhole(Third))
      Else
        VariantFunction = Mid$(Text, Start)
      End If
    Case 4
      If (Given = 4) Then
        Start = VariantToWhole(First)
        Count = VariantToWhole(Fourth)
        If ((Other.Kind = 1) Or (Third.Kind = 1)) Then GoTo GivesNull
        L = InStr(Start, VariantToString(Other), VariantToString(Third), Count)
      ElseIf (Given = 3) Then
        Start = VariantToWhole(First)
        If ((Other.Kind = 1) Or (Third.Kind = 1)) Then GoTo GivesNull
        L = InStr(Start, VariantToString(Other), VariantToString(Third))
      Else
        If ((First.Kind = 1) Or (Other.Kind = 1)) Then GoTo GivesNull
        L = InStr(VariantToString(First), VariantToString(Other))
      End If
      VariantFunction = L
    Case 5
      If (Given = 3) Then
        Count = VariantToWhole(Third)
        If ((First.Kind = 1) Or (Other.Kind = 1)) Then GoTo GivesNull
        I = StrComp(VariantToString(First), VariantToString(Other), Count)
      Else
        If ((First.Kind = 1) Or (Other.Kind = 1)) Then GoTo GivesNull
        I = StrComp(VariantToString(First), VariantToString(Other))
      End If
      VariantFunction = I
    Case 6
      Count = VariantToWhole(First)
      If (Other.Kind = 1) Then GoTo GivesNull
      If (Other.Kind = 8) Then
        VariantFunction = String$(Count, VariantToString(Other))
      Else
        VariantFunction = String$(Count, VariantToWhole(Other))
      End If
    Case 7, 16
      'Hex (7) and Oct (16): as many digits as the Variant's type has.
      If (First.Kind = 1) Then GoTo GivesNull
      If (First.Kind = 128) Then
        'A Long128: all its digits (a negative one shows 128 bits).
        Wide = VariantToLong128(First)
        If (Code = 7) Then VariantFunction = Hex$(Wide) Else VariantFunction = Oct$(Wide)
        Exit Function
      End If
      W = VariantToWhole(First)
      Select Case First.Kind
        Case 17
          By = W
          If (Code = 7) Then VariantFunction = Hex$(By) Else VariantFunction = Oct$(By)
        Case 0, 2, 11
          I = W
          If (Code = 7) Then VariantFunction = Hex$(I) Else VariantFunction = Oct$(I)
        Case 20
          If (Code = 7) Then VariantFunction = Hex$(W) Else VariantFunction = Oct$(W)
        Case Else
          If ((W >= (-2147483647 - 1)) And (W <= 2147483647)) Then
            L = W
            If (Code = 7) Then VariantFunction = Hex$(L) Else VariantFunction = Oct$(L)
          Else
            If (Code = 7) Then VariantFunction = Hex$(W) Else VariantFunction = Oct$(W)
          End If
      End Select
    Case 8
      If (First.Kind = 10) Then
        'An error value: "Error" and its number (VB6: CStr of a missing Optional is "Error 448").
        VariantFunction = "Error " & First.Number
      Else
        VariantFunction = VariantToString(First)
      End If
    Case 9
      L = VariantToWhole(First)
      VariantFunction = L
    Case 10 To 14
      'UCase, LCase, Trim, LTrim, RTrim: of the Variant's text (VB6: UCase(True) is "TRUE").
      If (First.Kind = 1) Then GoTo GivesNull
      Text = VariantToString(First)
      Select Case Code
        Case 10
          VariantFunction = UCase$(Text)
        Case 11
          VariantFunction = LCase$(Text)
        Case 12
          VariantFunction = Trim$(Text)
        Case 13
          VariantFunction = LTrim$(Text)
        Case Else
          VariantFunction = RTrim$(Text)
      End Select
    Case 17, 18
      'LBound (17) and UBound (18) of the array a Variant holds: a Long, a LongLong when it does not fit one.
      Start = 1
      If (Given = 2) Then Start = VariantToWhole(Other)
      W = VariantBound(First, Start, (Code = 18))
      If ((W >= (-2147483647 - 1)) And (W <= 2147483647)) Then
        L = W
        VariantFunction = L
      Else
        VariantFunction = W
      End If
    Case 19
      'Join of the array a Variant holds, its separator a space when left out.
      If (Given = 2) Then
        VariantFunction = VariantJoinHeld(First, VariantToString(Other))
      Else
        VariantFunction = VariantJoinHeld(First, " ")
      End If
    Case Else
      'Space: Null is error 94, also without $ (VB6).
      VariantFunction = Space$(VariantToWhole(First))
  End Select
  Exit Function
GivesNull:
  If (Operation >= 1000) Then Err.Raise 94
  VariantFunction = Null
  Exit Function
Failed:
  Err.Raise Err.Number
End Function
