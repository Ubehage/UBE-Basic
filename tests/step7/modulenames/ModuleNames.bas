Attribute VB_Name = "ModuleNames"
Option Explicit
' What a module declares itself hides a module of that name, its own name too; what another module declares does not (VB6 gives the same).
Private Type Pair
    Count As Long
End Type
Private Enum MEnum
    Count = 9
End Enum
Private MVar As New Collection
Private MUdt As Pair
Private Const MCon As Long = 5
Public ModuleNames As New Collection

Sub Main()
    Dim s As String
    MVar.Add "one": s = "variable" & MVar.Count & MVar(1)
    MUdt.Count = 3: s = s & ", Type" & MUdt.Count
    s = s & ", constant" & (MCon + 1)
    s = s & ", Enum" & MEnum.Count
    s = s & ", function" & MFn.Count
    s = s & ", property" & MProp.Count
    ModuleNames.Add 1: ModuleNames.Add 2: s = s & ", own name" & ModuleNames.Count
    s = s & ", another module's function" & MOther.Count & MOther.Tell()
    Open App.Path & "\" & App.EXEName & ".txt" For Output As #1
    Print #1, s
    Print #1, Elsewhere()
    Close #1
End Sub

Private Function MFn() As Collection
    Set MFn = New Collection
End Function

Private Property Get MProp() As Collection
    Set MProp = New Collection
End Property
