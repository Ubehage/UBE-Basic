Attribute VB_Name = "Program"
' Optional Variant parameters of another module's procedures (Mod2.bas) get their defaults when left out, as
' in VB6 and as in the module's own calls (Here). UBE 0.0.288 stopped at a clang internal error on this case's
' Double, Single and Date defaults; without those it gave them VarType 10 (Error).
Option Explicit
' A constant of the caller's with the name of Mod2's: Mod2's defaults still use Mod2's.
Private Const TEXT_DEFAULT As String = "caller"

Sub Main()
  Console.Show
  SubText
  SubText "given"
  Mod2.SubText
  Call SubText
  Call Mod2.SubText()
  Console.WriteLine FunText
  Console.WriteLine FunText()
  Console.WriteLine Mod2.FunText()
  Console.WriteLine FunText(42)
  Console.WriteLine FunInteger
  Console.WriteLine FunLong
  Console.WriteLine FunDouble
  Console.WriteLine FunSingle
  Console.WriteLine FunCurrency
  Console.WriteLine FunDate
  Console.WriteLine FunBoolean
  Console.WriteLine FunBoolean(False)
  Console.WriteLine FunNone
  Console.WriteLine FunNone(Empty)
  Console.WriteLine FunUntyped
  Console.WriteLine FunNullString
  Console.WriteLine FunConst
  Console.WriteLine FunConst(, , 1)
  Console.WriteLine FunConst(W:=8)
  Console.WriteLine FunConst(X:=TEXT_DEFAULT)
  Console.WriteLine FunMixed(1)
  Console.WriteLine FunMixed(2, , "t")
  Console.WriteLine FunMixed(A:=3, W:="w")
  Console.WriteLine FunMixed(4, V:=Null)
  Console.WriteLine FunByVal
  Console.WriteLine FunByVal(10)
  Console.WriteLine FunChanged
  Console.WriteLine PassOn
  Console.WriteLine PassOn("in")
  Console.WriteLine Items(1, , FunNone)
  Console.WriteLine Typed
  Console.WriteLine Typed("x", , , , , False)
  Console.WriteLine Typed(L:=1, Y:=2)
  Dim R As Variant
  R = FunText
  Console.WriteLine "R: " & Describe(R)
  Console.WriteLine Here
  Console.WriteLine Here(, "given")
End Sub

' The same kind of procedure in the calling module, for comparison.
Private Function Here(Optional V As Variant = "here", Optional W As Variant = TEXT_DEFAULT) As String
  Here = "Here: " & Describe(V) & " / " & Describe(W)
End Function
