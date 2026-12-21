Attribute VB_Name = "Mod2"
' The procedures with Optional parameters for Program.bas, which calls them from another module.
Option Explicit
Public Const TEXT_DEFAULT As String = "const"
Public Const NUMBER_DEFAULT As Long = 77
Private Const PRIVATE_DEFAULT As Double = 0.5

' Tells what a Variant holds: its TypeName, VarType, IsMissing and its value (numbers with a fraction times
' 100 and Dates as their number, so no decimal comma of VB6 on this PC shows).
Public Function Describe(V As Variant) As String
  Dim T As String
  On Error Resume Next
  Select Case VarType(V)
    Case vbDate
      T = "d" & CStr(CDbl(V))
    Case vbSingle, vbDouble, vbCurrency
      T = "x100=" & CStr(V * 100)
    Case Else
      T = CStr(V)
  End Select
  If (Err.Number <> 0) Then T = "err " & Err.Number
  Describe = TypeName(V) & " " & VarType(V) & " " & IsMissing(V) & " [" & T & "]"
End Function

Public Sub SubText(Optional V As Variant = "a")
  Console.WriteLine "SubText: " & Describe(V)
End Sub

Public Function FunText(Optional V As Variant = "b") As String
  FunText = "FunText: " & Describe(V)
End Function

Public Function FunInteger(Optional V As Variant = 5) As String
  FunInteger = "FunInteger: " & Describe(V)
End Function

Public Function FunLong(Optional V As Variant = 70000) As String
  FunLong = "FunLong: " & Describe(V)
End Function

Public Function FunDouble(Optional V As Variant = 2.5) As String
  FunDouble = "FunDouble: " & Describe(V)
End Function

Public Function FunSingle(Optional V As Variant = 0.75!) As String
  FunSingle = "FunSingle: " & Describe(V)
End Function

Public Function FunCurrency(Optional V As Variant = 1.5@) As String
  FunCurrency = "FunCurrency: " & Describe(V)
End Function

Public Function FunDate(Optional V As Variant = #1/2/2000#) As String
  FunDate = "FunDate: " & Describe(V)
End Function

Public Function FunBoolean(Optional V As Variant = True) As String
  FunBoolean = "FunBoolean: " & Describe(V)
End Function

Public Function FunNone(Optional V As Variant) As String
  FunNone = "FunNone: " & Describe(V)
End Function

Public Function FunUntyped(Optional V = "u") As String
  FunUntyped = "FunUntyped: " & Describe(V)
End Function

Public Function FunNullString(Optional V As Variant = vbNullString) As String
  FunNullString = "FunNullString: " & Describe(V)
End Function

Public Function FunConst(Optional V As Variant = TEXT_DEFAULT, Optional W As Variant = NUMBER_DEFAULT, Optional X As Variant = PRIVATE_DEFAULT) As String
  FunConst = "FunConst: " & Describe(V) & " / " & Describe(W) & " / " & Describe(X)
End Function

Public Function FunMixed(A As Long, Optional V As Variant = "m", Optional S As String = "s", Optional W As Variant) As String
  FunMixed = "FunMixed: " & A & " " & Describe(V) & " " & S & " " & Describe(W)
End Function

Public Function FunByVal(Optional ByVal V As Variant = 3) As String
  V = V + 1
  FunByVal = "FunByVal: " & Describe(V)
End Function

Public Function FunChanged(Optional V As Variant = "c") As String
  V = V & "+"
  FunChanged = "FunChanged: " & Describe(V)
End Function

Public Function PassOn(Optional V As Variant = "outer") As String
  PassOn = "PassOn: " & Describe(V) & " -> " & FunText(V) & " -> " & FunNone(V)
End Function

Public Function Items(ParamArray P() As Variant) As String
  Dim I As Long
  Items = "Items:"
  For I = LBound(P) To UBound(P)
    Items = Items & " (" & Describe(P(I)) & ")"
  Next I
End Function

Public Function Typed(Optional S As String = "ts", Optional L As Long = 9, Optional D As Double = 0.25, Optional C As Currency = 2.5@, Optional T As Date = #3/4/2001#, Optional B As Boolean = True, Optional Y As Byte = 200, Optional N As String = TEXT_DEFAULT) As String
  Typed = "Typed: " & S & " " & L & " " & (D * 100) & " " & (C * 100) & " " & CDbl(T) & " " & B & " " & Y & " " & N
End Function
