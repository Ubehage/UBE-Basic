Attribute VB_Name = "Math"
' VB6's Math module (vb6-lang/11-numbers.md "Math functions"). The compiler works out Abs, Sgn, Round and Sqr
' itself, as Int and Fix (CodeGen.GenNumberFn): the type of the result follows the argument's. What is
' declared here gives their names and parameters.
Option Explicit

Public Function Abs(ByVal Number As Double) As Double
Attribute Abs.UBE_NamedArgs = False
    Abs = Abs(Number)
End Function

Public Function Sgn(ByVal Number As Double) As Integer
Attribute Sgn.UBE_NamedArgs = False
    Sgn = Sgn(Number)
End Function

Public Function Sqr(ByVal Number As Double) As Double
Attribute Sqr.UBE_NamedArgs = False
    Sqr = Sqr(Number)
End Function

Public Function Exp(ByVal Number As Double) As Double
    Exp = MathExp(Number)
End Function

Public Function Log(ByVal Number As Double) As Double
    Log = MathLog(Number)
End Function

Public Function Sin(ByVal Number As Double) As Double
    Sin = MathCircle(Number, 0)
End Function

Public Function Cos(ByVal Number As Double) As Double
    Cos = MathCircle(Number, 1)
End Function

Public Function Tan(ByVal Number As Double) As Double
    Tan = MathCircle(Number, 2)
End Function

Public Function Atn(ByVal Number As Double) As Double
    Atn = MathAtn(Number)
End Function

' (NaN counts as 0, as in VB6: the last number again.)
Public Function Rnd(Optional ByVal Number As Single = 1) As Single
    If Number <> Number Then Number = 0
    Rnd = RndNext(Number)
End Function

' Without a number the compiler calls Runtime.RndSeedTimer.
Public Sub Randomize(Optional ByVal Number As Double)
    RndSeed Number
End Sub

Public Function Round(ByVal Number As Double, Optional ByVal NumDigitsAfterDecimal As Long) As Double
    Round = Round(Number, NumDigitsAfterDecimal)
End Function
