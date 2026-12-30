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
    Case "vb.data": Set NewControl = New Data
    Case "vb.ole": Set NewControl = New OLE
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

' For Licenses.Add: the program was compiled with the control's license key.
Public Function KeyIsInProgram(ByVal ProgID As String) As Boolean
    Dim c As Control, h As HostControl
    Set c = OwnControl("@" & LCase$(ProgID))
    If c Is Nothing Then Set c = FarControl(ProgID)
    If c Is Nothing Then Exit Function
    If Not TypeOf c Is HostControl Then Exit Function
    Set h = c
    KeyIsInProgram = h.HasKey()
End Function

Private Function OwnControl(ByVal Name As String) As Control
    ObjFromProgram Name, VarPtr(OwnControl)
End Function
