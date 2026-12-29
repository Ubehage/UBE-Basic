Attribute VB_Name = "Conversion"
' VB6's conversion functions for the types UBE has so far (11-numbers.md "Conversion functions"). Each
' takes its argument as the type it gives, so the compiler's own conversion does the work: text is read
' by Runtime.NumScan by the fixed en-US rules (error 13 for bad text), and a value out of range is error 6.
Option Explicit

Public Function CBool(ByVal Expression As Boolean) As Boolean
Attribute CBool.UBE_NamedArgs = False
    CBool = Expression
End Function

Public Function CByte(ByVal Expression As Byte) As Byte
Attribute CByte.UBE_NamedArgs = False
    CByte = Expression
End Function

Public Function CInt(ByVal Expression As Integer) As Integer
Attribute CInt.UBE_NamedArgs = False
    CInt = Expression
End Function

Public Function CLng(ByVal Expression As Long) As Long
Attribute CLng.UBE_NamedArgs = False
    CLng = Expression
End Function

Public Function CLngLng(ByVal Expression As LongLong) As LongLong
Attribute CLngLng.UBE_NamedArgs = False
    CLngLng = Expression
End Function

Public Function CLng128(ByVal Expression As Long128) As Long128
Attribute CLng128.UBE_NamedArgs = False
    CLng128 = Expression
End Function

Public Function CLngPtr(ByVal Expression As LongLong) As LongLong
Attribute CLngPtr.UBE_NamedArgs = False
    CLngPtr = Expression
End Function

Public Function CSng(ByVal Expression As Single) As Single
Attribute CSng.UBE_NamedArgs = False
    CSng = Expression
End Function

Public Function CCur(ByVal Expression As Currency) As Currency
Attribute CCur.UBE_NamedArgs = False
    CCur = Expression
End Function

Public Function CDec(ByVal Expression As Decimal) As Decimal
Attribute CDec.UBE_NamedArgs = False
    CDec = Expression
End Function

Public Function CDbl(ByVal Expression As Double) As Double
Attribute CDbl.UBE_NamedArgs = False
    CDbl = Expression
End Function

' Text is read as Dates.DateRead says, then as a number of days.
Public Function CDate(ByVal Expression As Date) As Date
Attribute CDate.UBE_NamedArgs = False
    CDate = Expression
End Function

' As CDate, but Null stays Null.
Public Function CVDate(ByVal Expression As Variant) As Variant
Attribute CVDate.UBE_NamedArgs = False
    If IsNull(Expression) Then CVDate = Null Else CVDate = CDate(Expression)
End Function

Public Function CVar(ByVal Expression As Variant) As Variant
Attribute CVar.UBE_NamedArgs = False
    CVar = Expression
End Function

' An Error value (an Integer number from 0 to 65535, else error 5).
Public Function CVErr(ByVal Expression As Long) As Variant
Attribute CVErr.UBE_NamedArgs = False
    Dim v As Variant
    VarError VarPtr(v), Expression
    CVErr = v
End Function

' The text of an error number; without one, that of the error Err has now.
Public Function Error(Optional ErrorNumber As Variant) As String
Attribute Error.UBE_NamedArgs = False
    Dim n As LongLong
    If IsMissing(ErrorNumber) Then n = ErrNumber() Else n = ErrorNumber
    If n > 65535 Or n < -2147483648^ Then RaiseNumber 6
    If n = 0 Then Exit Function
    If n = ErrNumber() Then
        Error = ErrDescription()
    ElseIf n < 0 Then
        Error = ErrorText(1000)                    ' (VB6 has another text for an error with such a number)
    Else
        Error = ErrorText(n)
    End If
End Function

' The compiler works Int and Fix out itself, keeping the type of the number (CodeGen.GenNumberFn).
Public Function Fix(ByVal Number As Double) As Double
Attribute Fix.UBE_NamedArgs = False
    Fix = Fix(Number)
End Function

Public Function Int(ByVal Number As Double) As Double
Attribute Int.UBE_NamedArgs = False
    Int = Int(Number)
End Function

' The number at the start of the text, always with "." (Runtime.StrVal).
Public Function Val(ByVal Text As String) As Double
Attribute Val.UBE_NamedArgs = False
    Dim d As Double
    MemLongLong(VarPtr(d)) = StrVal(StrPtr(Text))
    Val = d
End Function

' The compiler works Str out itself for a number of any type (CodeGen.GenStr).
Public Function Str(ByVal Number As Double) As String
    Str = Str(Number)
End Function

' The compiler works Hex and Oct out itself (CodeGen.GenHex): the width follows the number's type.
Public Function Hex(ByVal Number As Long) As String
    Hex = Hex(Number)
End Function

Public Function Oct(ByVal Number As Long) As String
    Oct = Oct(Number)
End Function

Public Function CStr(ByVal Expression As String) As String
Attribute CStr.UBE_NamedArgs = False
    CStr = Expression
End Function

' Four characters packed into a Long, the first one highest; missing ones are spaces. (For the Macintosh's file types.)
Public Function MacID(Constant As String) As Long
    Dim b(0 To 3) As Byte, t As LongLong, n As LongLong, k As Long
    t = StrPtr(Constant)
    If t = 0 Then Exit Function
    n = StrLenB(t) \ 2
    If n > 4 Then n = 4
    For k = 0 To 3
        b(k) = 32
        If k < n Then b(k) = AscA(ChrW$(MemInteger(t + k * 2) And &HFFFF&))
    Next
    MacID = (b(0) And 127) * 16777216 + b(1) * 65536 + b(2) * 256& + b(3)
    If b(0) > 127 Then MacID = MacID Or &H80000000
End Function
