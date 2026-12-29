Attribute VB_Name = "DefMembers"
' Default members with arguments and the ! of the program's own classes. VB6 and UBE compile this same file
' (vb6-lang/measure/m122-default-members holds VB6's output).
Option Explicit

Private Type Holder
    G As DefGrid
    R As DefRecord
End Type
Private mRec As DefRecord

Private Function Rec() As DefRecord
    If mRec Is Nothing Then Set mRec = New DefRecord
    Set Rec = mRec
End Function

Private Function Pick(ByVal i As Long) As DefFields
    If i = 1 Then Set Pick = Rec.Fields Else Set Pick = Rec.Other
End Function

Private Sub Add5(ByRef V As Double)
    V = V + 5
End Sub

Public Sub Main()
    Dim g As New DefGrid, f As New DefFields, x As Variant, h As Holder, a(1 To 2) As DefGrid, i As Long, fd As DefField
    On Error Resume Next
    OpenReport
    Note "A property with arguments"
    g(1, 2) = 5.5: R "g(1, 2)", g(1, 2)
    g(2) = 7: R "g(2)", g(2): R "g.Cell(2, 1)", g.Cell(2, 1)
    g(1, 2) = g(1, 2) + g(2): R "g(1, 2) + g(2)", g(1, 2)
    g(Y:=3, X:=0) = 9: R "g(Y:=3, X:=0)", g(0, 3)
    g(3, 3) = 4: g.Twice: R "Me(3, 3) * 2", g(3, 3)
    Add5 g(3, 3): R "ByRef g(3, 3)", g(3, 3)
    Err.Clear: x = Empty: x = g(9, 9): R "g(9, 9)", x
    Set h.G = g: R "h.G(3, 3)", h.G(3, 3)
    h.G(3, 3) = 1: R "h.G(3, 3) = 1", g(3, 3)
    Set a(2) = g: R "a(2)(1, 2)", a(2)(1, 2)
    a(2)(1, 2) = 33: R "a(2)(1, 2) = 33", g(1, 2)
    Err.Clear: x = Empty: x = a(1)(1, 2): R "a(1)(1, 2) of Nothing", x
    With g
        .Cell(0, 0) = 3: R "With .Cell(0, 0)", .Cell(0, 0)
    End With
    Note "Objects that give objects"
    R "f(2)", f(2).Value: R "f(2) & text", f(2) & "!"
    f(2) = 21: R "f(2) = 21", f(2).Value
    f!f1 = "one": R "f!f1", f!f1.Value: R "f(1)", f("f1") & ""
    f![f3].Value = 34: R "f![f3]", f![f3] + 1
    R "f.Self(1).Name", f.Self(1).Name: R "f.Self!f2", f.Self!f2.Name
    f.Self!f2 = 22: R "f.Self!f2 = 22", f(2) + 0
    Set fd = f(0): R "Set fd = f(0)", fd.Name
    Set fd = f!f3: R "Set fd = f!f3", fd.Name
    Err.Clear: x = Empty: x = f!F3: R "f!F3 (other case)", x
    Err.Clear: x = Empty: x = f(7).Name: R "f(7)", x
    Note "Chains of default members"
    Rec.Fields(1) = 11: R "Rec.Fields(1) = 11", Rec.Fields(1) + 0
    Rec.Fields!f2 = 12: R "Rec.Fields!f2 = 12", Rec.Fields!f2 + 0
#If UBE Then
    ' (VB6 follows such a chain only for the classes of type libraries, as ADO's rs!Name, and not for a Public variable)
    Rec!f3 = 13: Note "Rec!f3 = 13: " & Rec!f3: Note "Rec!f3.Name: " & Rec!f3.Name & " " & Rec("f3").Name
    Rec.Other(0) = 99: Note "Rec.Other(0): " & Rec.Other(0) & Rec.Other!f0
#End If
    Rec.Other.Item(0) = 99
    R "Pick(1)(1)", Pick(1)(1) + 0: R "Pick(2)!f0", Pick(2)!f0 + 0
    Set h.R = Rec: R "h.R.Fields!f3", h.R.Fields!f3.Name: h.R.Fields!f3 = 14: R "h.R.Fields!f3 = 14", Rec.Fields!f3 + 0
    With Rec.Fields
        !f1 = 15: R "With !f1 = 15", !f1 + 0
        R "With !f1.Name", !f1.Name
        For i = 0 To !f0 + 1: Next: R "For to !f0 + 1", i
        If !f1 = 15 And !f2 > 0 Then R "With If", !f1 & !f2
    End With
    i = 0
    Do: i = i + 1: Loop Until i > Rec.Fields!f0 + 3
    R "Loop Until", i
    Select Case Rec.Fields!f1 + 0
    Case Rec.Fields!f2: R "Case", "f2"
    Case Rec.Fields!f1: R "Case", "f1"
    End Select
    f.Calls = 0: x = f(1) & f!f2 & f(3).Name: R "Calls", f.Calls
    CloseReport
End Sub
