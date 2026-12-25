Attribute VB_Name = "Decimals"
'VB6's Decimal (a Variant's subtype 14, vbDecimal; since 0.0.271): a whole number of at most 96 bits, its sign,
'and a scale from 0 to 28 that says how many of its digits come after the point. The routines here work on a
'Decimal as its digits with the sign in a Long128 (Number, at most 79228162514264337593543950335 in size) and its
'scale; Variants keeps it in a Variant (VariantDecimal, VariantDecimalBits) and makes one (CDec). Their rules were
'measured with VB6 (2026-12-19).
Option Explicit

'A number of up to 114 digits as six limbs of 19 digits (Limb(0) the lowest): the exact sum, product or
'remainder of Decimals before it is rounded to the 96 bits a Decimal holds.
Private Type DecimalWide
  Limb(5) As Long128
End Type

'Returns 10 to the power Places (0 to 38) as a Long128 (a table: it is used in every step of the arithmetic).
Public Function DecimalPower(ByVal Places As Long) As Long128
  Select Case Places
    Case 0
      DecimalPower = 1
    Case 1
      DecimalPower = 10
    Case 2
      DecimalPower = 100
    Case 3
      DecimalPower = 1000
    Case 4
      DecimalPower = 10000
    Case 5
      DecimalPower = 100000
    Case 6
      DecimalPower = 1000000
    Case 7
      DecimalPower = 10000000
    Case 8
      DecimalPower = 100000000
    Case 9
      DecimalPower = 1000000000
    Case 10
      DecimalPower = 10000000000
    Case 11
      DecimalPower = 100000000000
    Case 12
      DecimalPower = 1000000000000
    Case 13
      DecimalPower = 10000000000000
    Case 14
      DecimalPower = 100000000000000
    Case 15
      DecimalPower = 1000000000000000
    Case 16
      DecimalPower = 10000000000000000
    Case 17
      DecimalPower = 100000000000000000
    Case 18
      DecimalPower = 1000000000000000000
    Case 19
      DecimalPower = 10000000000000000000
    Case 20
      DecimalPower = 100000000000000000000
    Case 21
      DecimalPower = 1000000000000000000000
    Case 22
      DecimalPower = 10000000000000000000000
    Case 23
      DecimalPower = 100000000000000000000000
    Case 24
      DecimalPower = 1000000000000000000000000
    Case 25
      DecimalPower = 10000000000000000000000000
    Case 26
      DecimalPower = 100000000000000000000000000
    Case 27
      DecimalPower = 1000000000000000000000000000
    Case 28
      DecimalPower = 10000000000000000000000000000
    Case 29
      DecimalPower = 100000000000000000000000000000
    Case 30
      DecimalPower = 1000000000000000000000000000000
    Case 31
      DecimalPower = 10000000000000000000000000000000
    Case 32
      DecimalPower = 100000000000000000000000000000000
    Case 33
      DecimalPower = 1000000000000000000000000000000000
    Case 34
      DecimalPower = 10000000000000000000000000000000000
    Case 35
      DecimalPower = 100000000000000000000000000000000000
    Case 36
      DecimalPower = 1000000000000000000000000000000000000
    Case 37
      DecimalPower = 10000000000000000000000000000000000000
    Case 38
      DecimalPower = 100000000000000000000000000000000000000
  End Select
End Function

'Returns a Decimal (Number at Scale places) as CStr writes it: its digits with a point before the last Scale of
'them, the zeros at the end left out (and the point when nothing follows it), a 0 before the point when nothing
'else is there, and a minus sign when it is below 0 (VB6: CDec(CCur(2.5)) is "2.5"). Always "." as the point
'(owner, 2026-12-10). Without memory: error 7.
Public Function DecimalText(ByVal Number As Long128, ByVal Scale As Long) As String
  Dim Digits As String
  Dim Whole As String
  Dim Part As String
  Dim Cut As Long

  If (Number < 0) Then Digits = CStr(-Number) Else Digits = CStr(Number)
  If (Scale > 0) Then
    If (Len(Digits) <= Scale) Then Digits = (String$(((Scale - Len(Digits)) + 1), "0") & Digits)
    Whole = Left$(Digits, (Len(Digits) - Scale))
    Cut = Scale
    Do While (Cut > 0)
      If (Mid$(Digits, ((Len(Digits) - Scale) + Cut), 1) <> "0") Then Exit Do
      Cut = (Cut - 1)
    Loop
    If (Cut > 0) Then
      Part = Mid$(Digits, ((Len(Digits) - Scale) + 1), Cut)
      Digits = (Whole & "." & Part)
    Else
      Digits = Whole
    End If
  End If
  If (Number < 0) Then Digits = ("-" & Digits)
  DecimalText = Digits
End Function

'Returns a Decimal (Number at Scale places) at Places places: rounded half to even when Places is below Scale
'(VB6 rounds so: CLng(CDec(2.5)) is 2, CCur(CDec(2.00015)) is 2.0002), else with zeros added. A result beyond a
'Long128 is error 6.
Public Function DecimalRound(ByVal Number As Long128, ByVal Scale As Long, ByVal Places As Long) As Long128
  Dim Divisor As Long128
  Dim Rest As Long128

  If (Places >= Scale) Then
    DecimalRound = (Number * DecimalPower(Places - Scale))
    Exit Function
  End If
  Divisor = DecimalPower(Scale - Places)
  DecimalRound = (Number \ Divisor)
  Rest = (Number - (DecimalRound * Divisor))
  If (Rest < 0) Then Rest = -Rest
  Rest = (Rest * 2)
  If ((Rest > Divisor) Or ((Rest = Divisor) And ((DecimalRound And 1) <> 0))) Then
    If (Number < 0) Then DecimalRound = (DecimalRound - 1) Else DecimalRound = (DecimalRound + 1)
  End If
End Function

'Returns -1, 0 or 1 as the number First (at FirstScale places, 0 to 28) is below, equal to or above Other (at
'OtherScale places), exactly, for any digits a Long128 holds (so also a Long128 against a Decimal): first their
'whole parts, then what comes after the point, both at 28 places.
Public Function DecimalOrder(ByVal First As Long128, ByVal FirstScale As Long, ByVal Other As Long128, ByVal OtherScale As Long) As Long
  Dim FirstWhole As Long128
  Dim OtherWhole As Long128
  Dim FirstPart As Long128
  Dim OtherPart As Long128

  FirstWhole = (First \ DecimalPower(FirstScale))
  OtherWhole = (Other \ DecimalPower(OtherScale))
  If (FirstWhole < OtherWhole) Then
    DecimalOrder = -1
  ElseIf (FirstWhole > OtherWhole) Then
    DecimalOrder = 1
  Else
    FirstPart = ((First - (FirstWhole * DecimalPower(FirstScale))) * DecimalPower(28 - FirstScale))
    OtherPart = ((Other - (OtherWhole * DecimalPower(OtherScale))) * DecimalPower(28 - OtherScale))
    If (FirstPart < OtherPart) Then
      DecimalOrder = -1
    ElseIf (FirstPart > OtherPart) Then
      DecimalOrder = 1
    End If
  End If
End Function

'Returns the sum of two Decimals (First at FirstScale places, Other at OtherScale) and sets Scale to its scale, as
'VB6 adds them (measured 2026-12-19): exactly at the larger scale, cut back half to even only as far as the 96
'bits need (79228162514264337593543950335.5 is error 6, 7922816251426433759354395034.5 gives ...034). A sum
'beyond 96 bits at scale 0 is error 6. Other's sign is changed for a difference.
Public Function DecimalSum(ByVal First As Long128, ByVal FirstScale As Long, ByVal Other As Long128, ByVal OtherScale As Long, ByRef Scale As Long) As Long128
  Dim A As DecimalWide
  Dim B As DecimalWide
  Dim Places As Long
  Dim Negative As Boolean

  If (FirstScale > OtherScale) Then Places = FirstScale Else Places = OtherScale
  'Both at the larger scale below 10^37 (nearly always): in a Long128.
  If DecimalBelow(First, (37 - (Places - FirstScale))) Then
    If DecimalBelow(Other, (37 - (Places - OtherScale))) Then
      DecimalSum = DecimalFittedNumber(((First * DecimalPower(Places - FirstScale)) + (Other * DecimalPower(Places - OtherScale))), Places, 0, Scale)
      Exit Function
    End If
  End If
  WideSet A, First
  WideScale A, (Places - FirstScale)
  WideSet B, Other
  WideScale B, (Places - OtherScale)
  If ((First < 0) = (Other < 0)) Then
    WideAdd A, B
    Negative = (First < 0)
  ElseIf (WideOrder(A, B) >= 0) Then
    WideSubtract A, B
    Negative = (First < 0)
  Else
    WideSubtract B, A
    A = B
    Negative = (Other < 0)
  End If
  DecimalSum = DecimalFitted(A, Places, 0, Negative, Scale)
End Function

'Returns the product of two Decimals and sets Scale to its scale, as VB6 multiplies them (measured 2026-12-19):
'exactly at the sum of their scales, rounded half to even to 28 places and then as far as the 96 bits need
'(2.5E-28 * 1 is 2E-28); a product with a zero is 0 at scale 0; one beyond 96 bits at scale 0 is error 6.
Public Function DecimalProduct(ByVal First As Long128, ByVal FirstScale As Long, ByVal Other As Long128, ByVal OtherScale As Long, ByRef Scale As Long) As Long128
  Dim A As DecimalWide
  Dim B As DecimalWide
  Dim Product As DecimalWide
  Dim Places As Long
  Dim Start As Long

  Scale = 0
  If ((First = 0) Or (Other = 0)) Then Exit Function
  Places = (FirstScale + OtherScale)
  If (Places > 28) Then Start = (Places - 28)
  'A product below 10^38 (nearly always): in a Long128.
  If ((DecimalDigits(First) + DecimalDigits(Other)) <= 38) Then
    DecimalProduct = DecimalFittedNumber((First * Other), Places, Start, Scale)
    Exit Function
  End If
  WideSet A, First
  WideSet B, Other
  WideProduct A, B, Product
  DecimalProduct = DecimalFitted(Product, Places, Start, ((First < 0) <> (Other < 0)), Scale)
End Function

'Returns the quotient of two Decimals and sets Scale to its scale, as VB6 divides them (measured 2026-12-19): with
'the most places, up to 28, whose digits fit 96 bits, rounded half to even, then without the zeros at the end
'(6 / 2 is 3, 1 / 8 is 0.125, 1 / 3 is 0.3333333333333333333333333333). Division by 0 is error 11, a quotient
'beyond 96 bits error 6. Where VB6 stops a digit short (79228162514264337593543950335 / 10 is ...034 in VB6),
'UBE keeps it: ...033.5 (owner, 2026-12-17: math accurate).
Public Function DecimalQuotient(ByVal First As Long128, ByVal FirstScale As Long, ByVal Other As Long128, ByVal OtherScale As Long, ByRef Scale As Long) As Long128
  Dim Rest As DecimalWide
  Dim Divisor As DecimalWide
  Dim Size As Long128
  Dim Quotient As Long128
  Dim Numerator As Long128
  Dim Denominator As Long128
  Dim Remainder As Long128
  Dim Part As Long128
  Dim Piece As Long128
  Dim Count As Long
  Dim Index As Long
  Dim Digit As Long
  Dim Last As Long
  Dim Places As Long
  Dim Chunk As Long
  Dim Pending As Long
  Dim Sticky As Boolean
  Dim Up As Boolean

  Scale = 0
  If (Other = 0) Then Err.Raise 11
  If (First = 0) Then Exit Function
  If (First < 0) Then Size = -First Else Size = First
  Count = DecimalDigits(Size)
  If (((Count + OtherScale) <= 38) And ((DecimalDigits(Other) + FirstScale) <= 37)) Then
    'Numerator and divisor fit a Long128 (nearly always): the whole part in one division, the places after the
    'point in as few as the divisor's size allows, then the first digit left out.
    Numerator = (Size * DecimalPower(OtherScale))
    If (Other < 0) Then Denominator = -Other Else Denominator = Other
    Denominator = (Denominator * DecimalPower(FirstScale))
    Quotient = (Numerator \ Denominator)
    Remainder = (Numerator - (Quotient * Denominator))
    If (Quotient > 79228162514264337593543950335) Then Err.Raise 6
    'As many places as fit after the whole part: up to 28 digits in all surely, one more when it is small enough.
    If (Quotient = 0) Then
      Places = 28
    Else
      Places = (28 - DecimalDigits(Quotient))
      If ((Quotient * DecimalPower(Places + 1)) <= 79228162514264337593543950335) Then Places = (Places + 1)
    End If
    Chunk = (37 - DecimalDigits(Denominator))
    If (Chunk < 1) Then Chunk = 1
    Pending = Places
    Do While (Pending > 0)
      If (Pending < Chunk) Then Chunk = Pending
      Remainder = (Remainder * DecimalPower(Chunk))
      Piece = (Remainder \ Denominator)
      Part = ((Part * DecimalPower(Chunk)) + Piece)
      Remainder = (Remainder - (Piece * Denominator))
      Pending = (Pending - Chunk)
    Loop
    Quotient = ((Quotient * DecimalPower(Places)) + Part)
    If (Quotient > 79228162514264337593543950335) Then
      'One place too many after all: it becomes the first digit left out.
      Digit = CLng(Quotient - ((Quotient \ 10) * 10))
      Quotient = (Quotient \ 10)
      Places = (Places - 1)
    Else
      Remainder = (Remainder * 10)
      Digit = CLng(Remainder \ Denominator)
      Remainder = (Remainder - (Digit * Denominator))
    End If
    Sticky = (Remainder <> 0)
  Else
    'A numerator or divisor beyond a Long128: long division in limbs, one digit at a time.
    WideSet Divisor, Other
    WideScale Divisor, FirstScale
    For Index = 1 To (Count + OtherScale)
      If (Index <= Count) Then
        Digit = CLng((Size \ DecimalPower(Count - Index)) - ((Size \ DecimalPower((Count - Index) + 1)) * 10))
      Else
        Digit = 0
      End If
      Quotient = ((Quotient * 10) + WideNextDigit(Rest, Divisor, Digit))
      If (Quotient > 79228162514264337593543950335) Then Err.Raise 6
    Next Index
    Do
      Digit = WideNextDigit(Rest, Divisor, 0)
      If (Places = 28) Then Exit Do
      If (((Quotient * 10) + Digit) > 79228162514264337593543950335) Then Exit Do
      Quotient = ((Quotient * 10) + Digit)
      Places = (Places + 1)
    Loop
    Sticky = Not WideIsZero(Rest)
  End If
  Up = ((Digit > 5) Or ((Digit = 5) And (Sticky Or ((Quotient And 1) <> 0))))
  If Up Then
    If (Quotient < 79228162514264337593543950335) Then
      Quotient = (Quotient + 1)
    Else
      'Rounding up leaves 96 bits: one place less, rounded again from the exact digits.
      If (Places = 0) Then Err.Raise 6
      Last = CLng(Quotient - ((Quotient \ 10) * 10))
      Quotient = (Quotient \ 10)
      Places = (Places - 1)
      If ((Last > 5) Or ((Last = 5) And ((Digit <> 0) Or Sticky Or ((Quotient And 1) <> 0)))) Then Quotient = (Quotient + 1)
    End If
  End If
  'Without the zeros at the end: in steps of 8, 4, 2 and 1 places, each one division by
  'less than 2^32 (fast).
  If (Quotient = 0) Then
    Places = 0
  Else
    Chunk = 8
    Do While ((Chunk > 0) And (Places > 0))
      If (Chunk <= Places) Then
        Part = (Quotient \ DecimalPower(Chunk))
        If ((Part * DecimalPower(Chunk)) = Quotient) Then
          Quotient = Part
          Places = (Places - Chunk)
        Else
          Chunk = (Chunk \ 2)
        End If
      Else
        Chunk = (Chunk \ 2)
      End If
    Loop
  End If
  Scale = Places
  If ((First < 0) <> (Other < 0)) Then DecimalQuotient = -Quotient Else DecimalQuotient = Quotient
End Function

'Returns whether Number without its sign has at most Digits digits (0 to 38): one comparison, where
'DecimalDigits counts.
Private Function DecimalBelow(ByVal Number As Long128, ByVal Digits As Long) As Boolean
  If (Number < 0) Then Number = -Number
  DecimalBelow = (Number < DecimalPower(Digits))
End Function

'Returns how many digits Number has without its sign (1 for 0).
Private Function DecimalDigits(ByVal Number As Long128) As Long
  If (Number < 0) Then Number = -Number
  DecimalDigits = 1
  Do While (DecimalDigits < 39)
    If (Number < DecimalPower(DecimalDigits)) Then Exit Function
    DecimalDigits = (DecimalDigits + 1)
  Loop
End Function

'Returns Number (Places places) as a Decimal's digits with their sign, and sets Scale: with Start or more of its
'places cut off, half to even, as few as make it fit 96 bits; error 6 when even all of them do not. As
'DecimalFitted, for a Number a Long128 holds.
Private Function DecimalFittedNumber(ByVal Number As Long128, ByVal Places As Long, ByVal Start As Long, ByRef Scale As Long) As Long128
  Dim Cut As Long
  Dim Trial As Long128

  'Nothing to cut (nearly always): as it is.
  If (Start = 0) Then
    If ((Number <= 79228162514264337593543950335) And (Number >= -79228162514264337593543950335)) Then
      Scale = Places
      DecimalFittedNumber = Number
      Exit Function
    End If
  End If
  For Cut = Start To Places
    Trial = DecimalRound(Number, Places, (Places - Cut))
    If ((Trial <= 79228162514264337593543950335) And (Trial >= -79228162514264337593543950335)) Then
      Scale = (Places - Cut)
      DecimalFittedNumber = Trial
      Exit Function
    End If
  Next Cut
  Err.Raise 6
End Function

'Returns Number (Places places, Negative for its sign) as a Decimal's digits with their sign, and sets Scale: with
'Start or more of its places cut off, half to even, as few as make it fit 96 bits; error 6 when even all of them
'do not.
Private Function DecimalFitted(Number As DecimalWide, ByVal Places As Long, ByVal Start As Long, ByVal Negative As Boolean, ByRef Scale As Long) As Long128
  Dim Trial As DecimalWide
  Dim Cut As Long

  For Cut = Start To Places
    Trial = Number
    WideDrop Trial, Cut
    If WideFits(Trial) Then
      Scale = (Places - Cut)
      DecimalFitted = ((Trial.Limb(1) * 10000000000000000000) + Trial.Limb(0))
      If Negative Then DecimalFitted = -DecimalFitted
      Exit Function
    End If
  Next Cut
  Err.Raise 6
End Function

'Sets W to the size of Number (its sign left out), at most 38 digits.
Private Sub WideSet(W As DecimalWide, ByVal Number As Long128)
  Dim Index As Long

  For Index = 0 To 5
    W.Limb(Index) = 0
  Next Index
  If (Number < 0) Then Number = -Number
  W.Limb(1) = (Number \ 10000000000000000000)
  W.Limb(0) = (Number - (W.Limb(1) * 10000000000000000000))
End Sub

'Multiplies W by 10 to the power Places; what goes beyond six limbs is lost (the callers stay within them).
Private Sub WideScale(W As DecimalWide, ByVal Places As Long)
  Dim Shift As Long
  Dim Index As Long
  Dim Factor As Long128
  Dim Carry As Long128
  Dim Part As Long128

  Shift = (Places \ 19)
  If (Shift > 0) Then
    For Index = 5 To 0 Step -1
      If (Index >= Shift) Then W.Limb(Index) = W.Limb(Index - Shift) Else W.Limb(Index) = 0
    Next Index
  End If
  Factor = DecimalPower(Places - (Shift * 19))
  If (Factor = 1) Then Exit Sub
  For Index = 0 To 5
    Part = ((W.Limb(Index) * Factor) + Carry)
    Carry = (Part \ 10000000000000000000)
    W.Limb(Index) = (Part - (Carry * 10000000000000000000))
  Next Index
End Sub

'Returns -1, 0 or 1 as A is below, equal to or above B.
Private Function WideOrder(A As DecimalWide, B As DecimalWide) As Long
  Dim Index As Long

  For Index = 5 To 0 Step -1
    If (A.Limb(Index) < B.Limb(Index)) Then
      WideOrder = -1
      Exit Function
    ElseIf (A.Limb(Index) > B.Limb(Index)) Then
      WideOrder = 1
      Exit Function
    End If
  Next Index
End Function

'Adds B to A.
Private Sub WideAdd(A As DecimalWide, B As DecimalWide)
  Dim Index As Long
  Dim Carry As Long128
  Dim Part As Long128

  For Index = 0 To 5
    Part = ((A.Limb(Index) + B.Limb(Index)) + Carry)
    If (Part >= 10000000000000000000) Then
      A.Limb(Index) = (Part - 10000000000000000000)
      Carry = 1
    Else
      A.Limb(Index) = Part
      Carry = 0
    End If
  Next Index
End Sub

'Takes B from A (A is not below B).
Private Sub WideSubtract(A As DecimalWide, B As DecimalWide)
  Dim Index As Long
  Dim Borrow As Long128
  Dim Part As Long128

  For Index = 0 To 5
    Part = ((A.Limb(Index) - B.Limb(Index)) - Borrow)
    If (Part < 0) Then
      A.Limb(Index) = (Part + 10000000000000000000)
      Borrow = 1
    Else
      A.Limb(Index) = Part
      Borrow = 0
    End If
  Next Index
End Sub

'Sets Product to A times B (together within six limbs).
Private Sub WideProduct(A As DecimalWide, B As DecimalWide, Product As DecimalWide)
  Dim Outer As Long
  Dim Inner As Long
  Dim Carry As Long128
  Dim Part As Long128

  For Outer = 0 To 5
    Product.Limb(Outer) = 0
  Next Outer
  For Outer = 0 To 5
    If (A.Limb(Outer) <> 0) Then
      Carry = 0
      For Inner = 0 To (5 - Outer)
        Part = (((A.Limb(Outer) * B.Limb(Inner)) + Product.Limb(Outer + Inner)) + Carry)
        Carry = (Part \ 10000000000000000000)
        Product.Limb(Outer + Inner) = (Part - (Carry * 10000000000000000000))
      Next Inner
    End If
  Next Outer
End Sub

'Cuts the last Count digits off W, rounding half to even.
Private Sub WideDrop(W As DecimalWide, ByVal Count As Long)
  Dim Pass As Long
  Dim Index As Long
  Dim Last As Long128
  Dim Sticky As Boolean
  Dim Rest As Long128
  Dim Part As Long128

  If (Count = 0) Then Exit Sub
  For Pass = 1 To Count
    Rest = 0
    For Index = 5 To 0 Step -1
      Part = ((Rest * 10000000000000000000) + W.Limb(Index))
      W.Limb(Index) = (Part \ 10)
      Rest = (Part - (W.Limb(Index) * 10))
    Next Index
    If (Last <> 0) Then Sticky = True
    Last = Rest
  Next Pass
  If ((Last > 5) Or ((Last = 5) And (Sticky Or ((W.Limb(0) And 1) <> 0)))) Then
    For Index = 0 To 5
      W.Limb(Index) = (W.Limb(Index) + 1)
      If (W.Limb(Index) < 10000000000000000000) Then Exit For
      W.Limb(Index) = 0
    Next Index
  End If
End Sub

'Tells whether W fits a Decimal's 96 bits: at most 79228162514264337593543950335.
Private Function WideFits(W As DecimalWide) As Boolean
  If ((W.Limb(5) <> 0) Or (W.Limb(4) <> 0) Or (W.Limb(3) <> 0) Or (W.Limb(2) <> 0)) Then Exit Function
  If (W.Limb(1) < 7922816251) Then
    WideFits = True
  ElseIf (W.Limb(1) = 7922816251) Then
    WideFits = (W.Limb(0) <= 4264337593543950335)
  End If
End Function

'Tells whether W is 0.
Private Function WideIsZero(W As DecimalWide) As Boolean
  Dim Index As Long

  For Index = 0 To 5
    If (W.Limb(Index) <> 0) Then Exit Function
  Next Index
  WideIsZero = True
End Function

'Brings Digit down into a long division by Divisor: Rest becomes Rest * 10 + Digit; returns how often Divisor
'goes into it (0 to 9) and leaves the remainder in Rest.
Private Function WideNextDigit(Rest As DecimalWide, Divisor As DecimalWide, ByVal Digit As Long) As Long
  WideScale Rest, 1
  Rest.Limb(0) = (Rest.Limb(0) + Digit)
  Do While (WideOrder(Rest, Divisor) >= 0)
    WideSubtract Rest, Divisor
    WideNextDigit = (WideNextDigit + 1)
  Loop
End Function
