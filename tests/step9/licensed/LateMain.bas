Attribute VB_Name = "LateMain"
Option Explicit
Private mN As Long

Private Sub Say(ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open App.Path & "/Late.txt" For Append As #f
    Print #f, Text
    Close #f
End Sub

Private Sub AddOne(ByVal Id As String)
    Dim c As Object
    mN = mN + 1
    On Error Resume Next
    Set c = LateForm.Controls.Add(Id, "c" & mN)
    If Err.Number <> 0 Then Say "Controls.Add " & Id & ": " & Err.Number & " " & Err.Description: Exit Sub
    c.Move 150 + 300 * mN, 100 + 200 * mN
    c.Visible = True
    Say "Controls.Add " & Id & ": made " & TypeName(c)
End Sub

Private Sub Lic(ByVal Id As String, Optional ByVal Key As Variant)
    Dim t As String, s As String, n As Long
    t = "Licenses.Add " & Id
    If Not IsMissing(Key) Then t = t & ", a key"
    On Error Resume Next
    If IsMissing(Key) Then s = Licenses.Add(Id) Else s = Licenses.Add(Id, Key)
    n = Err.Number
    If n <> 0 Then t = t & ": " & n & " " & Err.Description Else t = t & ": gives " & Len(s) & " letters, Count " & Licenses.Count
    Say t
End Sub

Private Sub Create(ByVal Id As String)
    Dim o As Object
    On Error Resume Next
    Set o = CreateObject(Id)
    If Err.Number <> 0 Then Say "CreateObject " & Id & ": " & Err.Number & " " & Err.Description Else Say "CreateObject " & Id & ": made"
End Sub

' Command: the control, and its key if that is to be given. Which PC has a license is told in README.md.
Public Sub Main()
    Dim id As String, key As String, t As Double, i As LicenseInfo
    id = Split(Command$ & " ")(0): key = Mid$(Command$, Len(id) + 2)
    Say "--- " & id & IIf(key = "", "", " and its key")
    LateForm.Show
    Create id
    AddOne id
    Lic id
    AddOne id
    If key <> "" Then
        Lic id, "wrong key"
        AddOne id
        Licenses.Remove id
        Lic id, key
        AddOne id
        AddOne UCase$(id)
    End If
    Lic id
    Lic "Scripting.Dictionary", "abc"
    Lic "No.Such"
    For Each i In Licenses
        Say "has " & i.ProgId
    Next
    On Error Resume Next
    Say "(0) " & Licenses(0).ProgId
    If Err.Number <> 0 Then Say "(0): " & Err.Number: Err.Clear
    Say "(Count) " & Licenses(Licenses.Count).ProgId
    If Err.Number <> 0 Then Say "(Count): " & Err.Number: Err.Clear
    t = Timer
    Do While Timer < t + 2
        DoEvents
    Loop
    Unload LateForm
End Sub
