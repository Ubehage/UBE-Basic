Attribute VB_Name = "Mod2"
' Long128 and LongLong defaults at their limits, called from Program.bas.
Option Explicit
Public Const MAX128 As Long128 = 170141183460469231731687303715884105727
Public Const MIN128 As Long128 = -170141183460469231731687303715884105727 - 1

Public Function Big(Optional A As Long128 = MAX128, Optional B As Variant = 170141183460469231731687303715884105727) As String
  Big = A & " " & VarType(B) & " " & B
End Function

Public Function Small(Optional A As Long128 = MIN128, Optional B As Variant = MIN128) As String
  Small = A & " " & VarType(B) & " " & B
End Function

' The largest Decimal of VB6 (96 bits) and the first number above LongLong's.
Public Function Decimals(Optional A As Long128 = 79228162514264337593543950335, Optional B = -79228162514264337593543950335, Optional C = 9223372036854775808) As String
  Decimals = A & " " & VarType(B) & " " & B & " " & VarType(C) & " " & C
End Function

' LongLong's limits, typed and in a Variant (VarType 20).
Public Function Kinds(Optional A As LongLong = 9223372036854775807, Optional B = -9223372036854775807 - 1, Optional C As Variant = 9223372036854775807) As String
  Kinds = A & " " & VarType(B) & " " & B & " " & VarType(C) & " " & C
End Function

' A small Long128 default, and ones worked out from constants.
Public Function Wide(Optional A As Long128 = 5, Optional B As Long128 = MAX128 \ 2 + 1, Optional C = MIN128 + 1) As String
  Wide = A & " " & B & " " & VarType(C) & " " & C
End Function
