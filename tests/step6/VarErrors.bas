Attribute VB_Name = "VarErrors"
' What stays wrong with a Variant: every procedure holds one error. The messages are in VarErrors.txt.
Sub ByL(v As Long)
End Sub

Sub SetNumber()
    Dim v As Variant, i As Long
    Set v = i
End Sub

Sub SetIntoNumber()
    Dim v As Variant, i As Long
    Set i = v
End Sub

Sub ByRefToLong()
    Dim v As Variant
    ByL v
End Sub

Sub NothingAsValue()
    Dim v As Variant
    v = Nothing
End Sub

Sub SubAsValue()
    Dim v As Variant
    v = SetNumber
End Sub

Sub Main()
End Sub
