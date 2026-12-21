VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class whose methods have Long128 defaults, called from Program.bas through a variable of the class and
' through Object (late).
Option Explicit
Private Const OWN As Long128 = -98765432109876543210987654321

Public Function Big(Optional A As Long128 = Mod2.MAX128, Optional B = -170141183460469231731687303715884105727) As String
  Big = A & " " & VarType(B) & " " & B
End Function

Public Function Mixed(Optional A As Long128 = 123456789012345678901234567, Optional B As Variant = 123456789012345678901234567 * 10) As String
  Mixed = A & " " & VarType(B) & " " & B
End Function

Public Property Get Show(Optional A As Long128 = OWN) As String
  Show = CStr(A)
End Property
