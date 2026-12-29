Attribute VB_Name = "NamedAttr"
Option Explicit
' UBE_ArgNames needs one name for each parameter.

Sub Main()
End Sub

Sub Two(ByVal A As Long, ByVal B As Long)
Attribute Two.UBE_ArgNames = "First"
End Sub

Sub NotFalse(ByVal A As Long)
Attribute NotFalse.UBE_NamedArgs = True
End Sub

Sub NotString(ByVal A As Long)
Attribute NotString.UBE_ArgNames = 5
End Sub
