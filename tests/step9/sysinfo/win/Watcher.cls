VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Watcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Writes down every event of its SysInfo.
Public WithEvents S As SysInfo
Public Label As String
Public Deny As Boolean
Public DropAt As String            ' lets go of its SysInfo in this event
Private Sub Say(ByVal What As String, ParamArray More() As Variant)
    Dim i As Long, t As String
    t = Label & What
    For i = 0 To UBound(More): t = t & " " & More(i): Next
    Note t
    If What = DropAt Then Set S = Nothing: Note Label & "dropped"
End Sub
Private Sub S_PowerQuerySuspend(Cancel As Boolean): Say "PowerQuerySuspend", Cancel: Cancel = Cancel Or Deny: End Sub
Private Sub S_PowerSuspend(): Say "PowerSuspend": End Sub
Private Sub S_PowerResume(): Say "PowerResume": End Sub
Private Sub S_PowerStatusChanged(): Say "PowerStatusChanged": End Sub
Private Sub S_DisplayChanged(): Say "DisplayChanged": End Sub
Private Sub S_SysColorsChanged(): Say "SysColorsChanged": End Sub
Private Sub S_SettingChanged(ByVal Item As Integer): Say "SettingChanged", Item: End Sub
Private Sub S_TimeChanged(): Say "TimeChanged": End Sub
Private Sub S_DevModeChanged(): Say "DevModeChanged": End Sub
Private Sub S_DeviceArrival(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long): Say "DeviceArrival", DeviceType, DeviceID, DeviceName, DeviceData: End Sub
Private Sub S_DeviceQueryRemove(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long, Cancel As Boolean): Say "DeviceQueryRemove", DeviceType, DeviceID, DeviceName, DeviceData, Cancel: Cancel = Cancel Or Deny: End Sub
Private Sub S_DeviceQueryRemoveFailed(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long): Say "DeviceQueryRemoveFailed", DeviceType, DeviceID, DeviceName, DeviceData: End Sub
Private Sub S_DeviceRemovePending(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long): Say "DeviceRemovePending", DeviceType, DeviceID, DeviceName, DeviceData: End Sub
Private Sub S_DeviceRemoveComplete(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long): Say "DeviceRemoveComplete", DeviceType, DeviceID, DeviceName, DeviceData: End Sub
Private Sub S_DeviceOtherEvent(ByVal DeviceType As Long, ByVal EventName As String, ByVal DataPointer As LongPtr): Say "DeviceOtherEvent", DeviceType, EventName, DataPointer <> 0: End Sub
Private Sub S_QueryChangeConfig(Cancel As Boolean): Say "QueryChangeConfig", Cancel: Cancel = Cancel Or Deny: End Sub
Private Sub S_ConfigChanged(ByVal OldConfigNum As Long, ByVal NewConfigNum As Long): Say "ConfigChanged", OldConfigNum, NewConfigNum: End Sub
Private Sub S_ConfigChangeCancelled(): Say "ConfigChangeCancelled": End Sub
Private Sub S_ClipboardChanged(): Say "ClipboardChanged": End Sub
Private Sub S_ThemeChanged(): Say "ThemeChanged": End Sub
Private Sub S_FontsChanged(): Say "FontsChanged": End Sub
Private Sub S_LocaleChanged(): Say "LocaleChanged": End Sub
Private Sub S_KeyboardLayoutChanged(): Say "KeyboardLayoutChanged": End Sub
Private Sub S_SessionLocked(): Say "SessionLocked": End Sub
Private Sub S_SessionUnlocked(): Say "SessionUnlocked": End Sub
Private Sub S_SessionConnected(ByVal Remote As Boolean): Say "SessionConnected", Remote: End Sub
Private Sub S_SessionDisconnected(ByVal Remote As Boolean): Say "SessionDisconnected", Remote: End Sub
Private Sub S_SessionEnding(ByVal Reason As Integer, Cancel As Boolean): Say "SessionEnding", Reason, Cancel: Cancel = Cancel Or Deny: End Sub
Private Sub S_ProgramActivated(): Say "ProgramActivated": End Sub
Private Sub S_ProgramDeactivated(): Say "ProgramDeactivated": End Sub
Private Sub S_MonitorPower(ByVal IsOn As Boolean): Say "MonitorPower", IsOn: End Sub
Private Sub S_LowMemory(): Say "LowMemory": End Sub
Private Sub S_CompositorChanged(): Say "CompositorChanged": End Sub
Private Sub S_NetworkChanged(ByVal IsConnected As Boolean): Say "NetworkChanged", IsConnected: End Sub
