Attribute VB_Name = "ControlKinds"
' (Runtime.ProjectClasses has the program's UserControls with "@" before the name.)
' The controls that Controls.Add can make: a program that uses it has them all.
Option Explicit

Public Function NewControl(ByVal ProgID As String) As Control
    Select Case LCase$(ProgID)
    Case "vb.commandbutton": Set NewControl = New CommandButton
    Case "vb.label": Set NewControl = New Label
    Case "vb.textbox": Set NewControl = New TextBox
    Case "vb.picturebox": Set NewControl = New PictureBox
    Case "vb.image": Set NewControl = New Image
    Case "vb.checkbox": Set NewControl = New CheckBox
    Case "vb.optionbutton": Set NewControl = New OptionButton
    Case "vb.frame": Set NewControl = New Frame
    Case "vb.listbox": Set NewControl = New ListBox
    Case "vb.combobox": Set NewControl = New ComboBox
    Case "vb.drivelistbox": Set NewControl = New DriveListBox
    Case "vb.dirlistbox": Set NewControl = New DirListBox
    Case "vb.filelistbox": Set NewControl = New FileListBox
    Case "vb.hscrollbar": Set NewControl = New HScrollBar
    Case "vb.vscrollbar": Set NewControl = New VScrollBar
    Case "vb.timer": Set NewControl = New Timer
    Case "sysinfo.sysinfo", "sysinfo.sysinfo.1", "sysinfolib.sysinfo": Set NewControl = New SysInfo
    Case "vb.shape": Set NewControl = New Shape
    Case "vb.line": Set NewControl = New Line
    Case Else
        Set NewControl = OwnControl("@" & LCase$(ProgID))
        If NewControl Is Nothing Then Set NewControl = FarControl(ProgID)
    End Select
End Function

' An ActiveX control: the class that the compiler made for it, else one that finds the control's members when the program runs.
Private Function FarControl(ByVal ProgID As String) As Control
    Dim id As Guid, c As HostControl
    If Not SysComHas(ProgID, VarPtr(id)) Then Exit Function
    If id.Lo <> 0 Then Set FarControl = OwnControl("@" & LCase$(GuidText(VarPtr(id))))
    If Not FarControl Is Nothing Then Exit Function
    Set c = New HostControl
    c.Known ProgID
    Set FarControl = c
End Function

Private Function OwnControl(ByVal Name As String) As Control
    Dim p As LongLong, k As LongLong
    p = ProjectClasses
    For k = 1 To MemLongLong(p)
        If StrTake(StrCopy(MemLongLong(p + 16 * k - 8))) = Name Then ObjDefault MemLongLong(p + 16 * k), VarPtr(OwnControl), 0: Exit Function
    Next
End Function
