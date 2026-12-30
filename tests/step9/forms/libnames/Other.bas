Attribute VB_Name = "Other"
' The library's names (no Option Explicit: they are no new variables).
Public Sub TheLibrary()
    Dim t As OLE_TRISTATE, c As LoadPictureConstants, r As RecordsetTypeConstants, p As StdPicture, b As PropertyBag_VB5, b2 As PropertyBag, a As AsyncProperty_VB5
    On Error Resume Next
    Say Default & Monochrome & VgaColor & Color & " " & Unchecked & Checked1() & Gray
    t = Gray: c = VgaColor: r = vbRSTypeSnapShot
    Say t & c & r & " " & OLE_TRISTATE.Checked & LoadPictureConstants.Color & " " & vbRSTypeTable & vbRSTypeDynaset & " " & VBRUN.vbRSTypeSnapShot
    Set p = LoadPictureOld(): Say "LoadPictureOld: Type " & p.Type
    Set p = LoadPictureOld(App.Path & "/F.frm"): Say "no picture: " & Err.Number: Err.Clear
    Say LoadResStringOld(1): If Err.Number <> 0 Then Say "LoadResStringOld: " & Err.Number: Err.Clear
    Set b2 = New PropertyBag: Set b = b2
    b.WriteProperty "Color", 5, 0
    Say b.ReadProperty("Color", 0) & " " & b.ReadProperty("None", 1) & " " & (b Is b2) & " " & (a Is Nothing)
End Sub

Private Function Checked1() As Long
    Checked1 = stdole.Checked
End Function
