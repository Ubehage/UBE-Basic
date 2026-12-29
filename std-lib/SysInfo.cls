VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SysInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's SysInfo control (SYSINFO.OCX) with more events: what the system tells every program (vb6-lang/26-system-events.md). It stands on a form
' as a Timer does, or is made with New and needs no form. The events come on the thread that made it, while that handles events.
Option Explicit
Inherits Control
Hides Appearance BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft Enabled
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides DragMode DragIcon Drag DragOver DragDrop
Hides Container Left Top Width Height Move Visible TabIndex TabStop CausesValidation SetFocus ZOrder Refresh hWnd MousePointer MouseIcon
Hides HelpContextID WhatsThisHelpID ToolTipText Click DblClick GotFocus LostFocus KeyDown KeyPress KeyUp CompositionBegin CompositionChange CompositionEnd MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate ContextMenu Help WindowMessage ShowWhatsThis Validate

Public Event PowerQuerySuspend(Cancel As Boolean)
Public Event PowerSuspend()
Public Event PowerResume()
Public Event PowerStatusChanged()
Public Event DisplayChanged()
Public Event SysColorsChanged()
Public Event SettingChanged(ByVal Item As Integer)
Public Event TimeChanged()
Public Event DevModeChanged()
Public Event DeviceArrival(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Public Event DeviceQueryRemove(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long, Cancel As Boolean)
Public Event DeviceQueryRemoveFailed(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Public Event DeviceRemovePending(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Public Event DeviceRemoveComplete(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Public Event DeviceOtherEvent(ByVal DeviceType As Long, ByVal EventName As String, ByVal DataPointer As LongPtr)
Public Event QueryChangeConfig(Cancel As Boolean)
Public Event ConfigChanged(ByVal OldConfigNum As Long, ByVal NewConfigNum As Long)
Public Event ConfigChangeCancelled()
' (new in UBE)
Public Event ClipboardChanged()
Public Event ThemeChanged()
Public Event FontsChanged()
Public Event LocaleChanged()
Public Event KeyboardLayoutChanged()
Public Event SessionLocked()
Public Event SessionUnlocked()
Public Event SessionConnected(ByVal Remote As Boolean)
Public Event SessionDisconnected(ByVal Remote As Boolean)
Public Event SessionEnding(ByVal Reason As Integer, Cancel As Boolean)
Public Event ProgramActivated()
Public Event ProgramDeactivated()
Public Event MonitorPower(ByVal IsOn As Boolean)
Public Event LowMemory()
Public Event NetworkChanged(ByVal IsConnected As Boolean)
Public Event CompositorChanged()
Public Event HotKey(ByVal KeyCode As Integer, ByVal Shift As Integer)

Private mOnForm As Boolean        ' a form made it

Private Sub Class_Initialize()
    If [@Handled]("SysInfo", "*") Then SysInfoJoin ObjPtr(Me)
End Sub

Private Sub Class_Terminate()
    If [@Handled]("SysInfo", "*") Then SysInfoLeave ObjPtr(Me)
End Sub

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mOnForm = True
End Sub

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get TakesTab() As Boolean
End Property

Friend Sub FormGone()
    If ByCode Then IsGone = True
End Sub

Friend Sub Vanish()
    IsGone = True
End Sub

' Something happened (SysInfos.Announce). Only Cancel goes back, and to the next object.
Friend Sub Happens(ByVal What As SystemNotice, ByVal A As Long, ByVal B As Long, ByVal Data As LongLong, ByVal Name As String, ByRef Cancel As Boolean)
    Dim m As Long, yes As Boolean
    If mOnForm Then
        If IsGone Then Exit Sub
        If FormOf() Is Nothing Then Exit Sub
    End If
    m = MemLong(VarPtr(Data))         ' (its low half: only DeviceOtherEvent has a pointer there)
    yes = (A <> 0)
    Select Case What
    Case TellPowerQuerySuspend: If [@Handled]("SysInfo", "PowerQuerySuspend") Then RaiseEvent PowerQuerySuspend(Cancel)
    Case TellPowerSuspend: If [@Handled]("SysInfo", "PowerSuspend") Then RaiseEvent PowerSuspend
    Case TellPowerResume: If [@Handled]("SysInfo", "PowerResume") Then RaiseEvent PowerResume
    Case TellPowerStatus: If [@Handled]("SysInfo", "PowerStatusChanged") Then RaiseEvent PowerStatusChanged
    Case TellDisplay: If [@Handled]("SysInfo", "DisplayChanged") Then RaiseEvent DisplayChanged
    Case TellSysColors: If [@Handled]("SysInfo", "SysColorsChanged") Then RaiseEvent SysColorsChanged
    Case TellSetting: If [@Handled]("SysInfo", "SettingChanged") Then RaiseEvent SettingChanged(A)
    Case TellTime: If [@Handled]("SysInfo", "TimeChanged") Then RaiseEvent TimeChanged
    Case TellDevMode: If [@Handled]("SysInfo", "DevModeChanged") Then RaiseEvent DevModeChanged
    Case TellDeviceArrival: If [@Handled]("SysInfo", "DeviceArrival") Then RaiseEvent DeviceArrival(A, B, Name, m)
    Case TellDeviceQueryRemove: If [@Handled]("SysInfo", "DeviceQueryRemove") Then RaiseEvent DeviceQueryRemove(A, B, Name, m, Cancel)
    Case TellDeviceQueryRemoveFailed: If [@Handled]("SysInfo", "DeviceQueryRemoveFailed") Then RaiseEvent DeviceQueryRemoveFailed(A, B, Name, m)
    Case TellDeviceRemovePending: If [@Handled]("SysInfo", "DeviceRemovePending") Then RaiseEvent DeviceRemovePending(A, B, Name, m)
    Case TellDeviceRemoveComplete: If [@Handled]("SysInfo", "DeviceRemoveComplete") Then RaiseEvent DeviceRemoveComplete(A, B, Name, m)
    Case TellDeviceOther: If [@Handled]("SysInfo", "DeviceOtherEvent") Then RaiseEvent DeviceOtherEvent(A, Name, Data)
    Case TellQueryConfig: If [@Handled]("SysInfo", "QueryChangeConfig") Then RaiseEvent QueryChangeConfig(Cancel)
    Case TellConfigChanged: If [@Handled]("SysInfo", "ConfigChanged") Then RaiseEvent ConfigChanged(A, B)
    Case TellConfigCancelled: If [@Handled]("SysInfo", "ConfigChangeCancelled") Then RaiseEvent ConfigChangeCancelled
    Case TellClipboard: If [@Handled]("SysInfo", "ClipboardChanged") Then RaiseEvent ClipboardChanged
    Case TellTheme: If [@Handled]("SysInfo", "ThemeChanged") Then RaiseEvent ThemeChanged
    Case TellFonts: If [@Handled]("SysInfo", "FontsChanged") Then RaiseEvent FontsChanged
    Case TellLocale: If [@Handled]("SysInfo", "LocaleChanged") Then RaiseEvent LocaleChanged
    Case TellKeyboardLayout: If [@Handled]("SysInfo", "KeyboardLayoutChanged") Then RaiseEvent KeyboardLayoutChanged
    Case TellSessionLocked: If [@Handled]("SysInfo", "SessionLocked") Then RaiseEvent SessionLocked
    Case TellSessionUnlocked: If [@Handled]("SysInfo", "SessionUnlocked") Then RaiseEvent SessionUnlocked
    Case TellSessionConnected: If [@Handled]("SysInfo", "SessionConnected") Then RaiseEvent SessionConnected(yes)
    Case TellSessionDisconnected: If [@Handled]("SysInfo", "SessionDisconnected") Then RaiseEvent SessionDisconnected(yes)
    Case TellSessionEnding: If [@Handled]("SysInfo", "SessionEnding") Then RaiseEvent SessionEnding(A, Cancel)
    Case TellActivated: If [@Handled]("SysInfo", "ProgramActivated") Then RaiseEvent ProgramActivated
    Case TellDeactivated: If [@Handled]("SysInfo", "ProgramDeactivated") Then RaiseEvent ProgramDeactivated
    Case TellMonitorPower: If [@Handled]("SysInfo", "MonitorPower") Then RaiseEvent MonitorPower(yes)
    Case TellLowMemory: If [@Handled]("SysInfo", "LowMemory") Then RaiseEvent LowMemory
    Case TellNetwork: If [@Handled]("SysInfo", "NetworkChanged") Then RaiseEvent NetworkChanged(yes)
    Case TellCompositor: If [@Handled]("SysInfo", "CompositorChanged") Then RaiseEvent CompositorChanged
    Case TellHotKey: If [@Handled]("SysInfo", "HotKey") Then RaiseEvent HotKey(A, B)
    End Select
End Sub

' Before every use of a member.
Private Sub Check()
    If mOnForm Then Ready
End Sub

' (a control of a component gives itself here)
Public Property Get [Object]() As Object
    Check
    Set [Object] = Me
End Property

' ---------------------------------------------------------------- keys for this program, data for others

' From now on the key raises HotKey whichever program the user works in, until RemoveHotKey or until the thread's last SysInfo is gone. Shift: vbShiftMask,
' vbCtrlMask, vbAltMask, vbWinMask added. False: another program has it.
Public Function AddHotKey(ByVal KeyCode As Integer, Optional ByVal Shift As Integer) As Boolean
    Check
    If KeyCode < 1 Or KeyCode > 254 Or (Shift And Not 15) <> 0 Then RaiseNumber 5
    If [@Handled]("SysInfo", "HotKey") Then AddHotKey = SysEvents.HotKeyAdd(KeyCode + Shift * 256&)
End Function

Public Sub RemoveHotKey(ByVal KeyCode As Integer, Optional ByVal Shift As Integer)
    Check
    If [@Handled]("SysInfo", "HotKey") Then SysEvents.HotKeyDrop KeyCode + Shift * 256&
End Sub

' Gives Data to a window, also of another program: its form gets DataReceived. Target: a window's number (hWnd), or its title as for AppActivate.
' False: there is no such window, or it does not take it.
Public Function SendData(Target As Variant, ByVal ID As LongPtr, Data() As Byte) As Boolean
    Dim w As LongLong, n As LongLong, p As LongLong
    Check
    If VarType(Target) = vbString Then w = OtherWindows.WindowNamed(Target) Else w = Target
    If w = 0 Then Exit Function
    On Error Resume Next                            ' (an array without elements)
    n = UBound(Data) - LBound(Data) + 1
    On Error GoTo 0
    If n > 0 Then p = VarPtr(Data(LBound(Data)))
    If n > &H7FFFFFFF Then RaiseNumber 5
    SendData = OtherWindows.SendBytes(w, ID, p, n)
End Function

' ---------------------------------------------------------------- power

Private Function Power(ByVal Which As Long) As Long
    Dim v(0 To 4) As Long
    Check
    PowerValues v
    Power = v(Which)
End Function

' 0 on battery, 1 on the mains, 255 not known.
Public Property Get ACStatus() As Integer
    ACStatus = Power(0)
End Property

' 1 high, 2 low, 4 critical, 8 (added) charging, 128 no battery, 255 not known.
Public Property Get BatteryStatus() As Integer
    BatteryStatus = Power(1)
End Property

' 0 to 100, 255 not known.
Public Property Get BatteryLifePercent() As Integer
    BatteryLifePercent = Power(2)
End Property

' Seconds until it is empty, -1 not known.
Public Property Get BatteryLifeTime() As Long
    BatteryLifeTime = Power(3)
End Property

' Seconds that it lasts when it is full, -1 not known.
Public Property Get BatteryFullTime() As Long
    BatteryFullTime = Power(4)
End Property

' ---------------------------------------------------------------- the system

Private Function Number(ByVal Which As Long) As Long
    Dim v(0 To 3) As Long
    Check
    SystemNumbers v
    Number = v(Which)
End Function

' 2 Windows, 4 Linux.
Public Property Get OSPlatform() As Integer
    OSPlatform = Number(0)
End Property

' The minor version counts as hundredths: 5.01 for Windows XP.
Public Property Get OSVersion() As Single
    OSVersion = Number(1) + Number(2) / 100
End Property

Public Property Get OSBuild() As Long
    OSBuild = Number(3)
End Property

' ---------------------------------------------------------------- the screen, in twips

Public Property Get ScrollBarSize() As Single
    Check
    ScrollBarSize = Int(ToTwips(Win32.GetSystemMetrics(3)) + 0.5)
End Property

' The part of the main monitor that no taskbar takes.
Private Function Area(ByVal Which As Long) As Single
    Dim r(0 To 3) As Long, dpi As Long
    Check
    dpi = ScreenDpi()                 ' (first: it makes Windows tell the true size)
    Win32.SystemParametersInfoW 48, 0, VarPtr(r(0)), 0
    If Which > 1 Then r(Which) = r(Which) - r(Which - 2)
    Area = Int(ToTwips(r(Which)) + 0.5)
End Function

Public Property Get WorkAreaLeft() As Single
    WorkAreaLeft = Area(0)
End Property

Public Property Get WorkAreaTop() As Single
    WorkAreaTop = Area(1)
End Property

Public Property Get WorkAreaWidth() As Single
    WorkAreaWidth = Area(2)
End Property

Public Property Get WorkAreaHeight() As Single
    WorkAreaHeight = Area(3)
End Property
