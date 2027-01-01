Attribute VB_Name = "SysSession"
' What logind tells SysInfo objects over the system bus: sleep, shutdown, and the state of the session (locked, seen on the screen, over the
' network). Desktops that lock the screen by themselves tell it on the user's bus. Without a bus or logind these events do not come.
Option Explicit

Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long

Private Const LOGIND As String = "org.freedesktop.login1"
Private Const MANAGER_PATH As String = "/org/freedesktop/login1"
Private Const MANAGER As String = "org.freedesktop.login1.Manager"
Private Const SESSION As String = "org.freedesktop.login1.Session"
Private Const PROPS As String = "org.freedesktop.DBus.Properties"

Private PerThread mSystem As SysBus
Private PerThread mUser As SysBus
Private PerThread mSleepLock As Long                ' + 1: while the program holds this descriptor, logind waits with the sleep (seconds at most)
Private PerThread mEndLock As Long                  ' + 1: the same for a shutdown
Private PerThread mSleepAsked As Long               ' the numbers of calls whose answer is awaited
Private PerThread mEndAsked As Long
Private PerThread mSessionAsked As Long
Private PerThread mStateAsked As Long
Private PerThread mById As Boolean                  ' the session was asked for by its number
Private PerThread mSession As String                ' its path
Private PerThread mKnown As Boolean                 ' its state is known: only changes are told
Private PerThread mActive As Boolean
Private PerThread mLocked As Boolean
Private PerThread mRemote As Boolean

Public Sub SessionStart()
    If [@Handled]("SysInfo", "PowerSuspend") Then
        WatchSleep
        HoldSleep
    ElseIf [@Handled]("SysInfo", "PowerResume") Then
        WatchSleep
    End If
    If [@Handled]("SysInfo", "SessionEnding") Then WatchShutdown
    If [@Handled]("SysInfo", "SessionLocked") Then
        WatchLock
    ElseIf [@Handled]("SysInfo", "SessionUnlocked") Then
        WatchLock
    ElseIf [@Handled]("SysInfo", "SessionConnected") Then
        FindSession
    ElseIf [@Handled]("SysInfo", "SessionDisconnected") Then
        FindSession
    End If
    If [@Handled]("SysInfo", "ThemeChanged") Then
        If UserBus() Then Listen mUser, "interface='org.freedesktop.portal.Settings',member='SettingChanged'"
    End If
End Sub

' ---------------------------------------------------------------- the two buses

Private Function SystemBus() As Boolean
    Dim s As String
    If mSystem Is Nothing Then
        s = SysEnvironment("DBUS_SYSTEM_BUS_ADDRESS")
        If s = "" Then s = "unix:path=/run/dbus/system_bus_socket"
        Set mSystem = Connected(s, AddressOf SystemTold)
        mSleepLock = 0: mEndLock = 0: mSession = "": mKnown = False
    End If
    SystemBus = Not mSystem Is Nothing
End Function

Private Function UserBus() As Boolean
    Dim s As String
    If mUser Is Nothing Then
        s = SysEnvironment("DBUS_SESSION_BUS_ADDRESS")
        If s = "" Then s = "unix:path=" & SysEnvironment("XDG_RUNTIME_DIR") & "/bus"
        Set mUser = Connected(s, AddressOf UserTold)
    End If
    UserBus = Not mUser Is Nothing
End Function

Private Function Connected(ByVal Address As String, ByVal Proc As LongLong) As SysBus
    Dim b As SysBus
    Set b = New SysBus
    If Not b.Dial(Address) Then Exit Function
    WatchEnds AddressOf DropSession, 0
    Watching b.Fd, Proc
    Set Connected = b
End Function

Private Function DropSession(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Set mSystem = Nothing
    Set mUser = Nothing
    LetGo mSleepLock
    LetGo mEndLock
End Function

Private Sub LetGo(ByRef Held As Long)
    If Held > 0 Then CClose Held - 1
    Held = 0
End Sub

Private Sub Listen(ByVal Bus As SysBus, ByVal Rule As String)
    Bus.Ask "org.freedesktop.DBus", "/org/freedesktop/DBus", "org.freedesktop.DBus", "AddMatch", "type='signal'," & Rule
End Sub

Private Function SystemTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim bus As SysBus
    Set bus = mSystem
    Do While bus.NextMessage()
        If bus.Kind = 2 Then
            Answered bus
        ElseIf bus.Kind = 3 Then
            If bus.ReplyTo = mSessionAsked And mById Then mById = False: AskSession "auto"
        ElseIf bus.Kind = 4 Then
            Select Case bus.Member
            Case "PrepareForSleep": Sleeps bus.ReadLong() <> 0
            Case "PrepareForShutdown": Shuts bus.ReadLong() <> 0
            Case "Lock": If bus.Path = mSession Then LockIs True
            Case "Unlock": If bus.Path = mSession Then LockIs False
            Case "PropertiesChanged": If bus.Path = mSession And mKnown Then If bus.ReadText() = SESSION Then ReadState bus
            End Select
        End If
        If Not mSystem Is bus Then Exit Function    ' (the event let the last SysInfo go)
    Loop
    If bus.IsOver Then Set mSystem = Nothing: Unwatch bus.Fd: LetGo mSleepLock: LetGo mEndLock
End Function

Private Function UserTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim bus As SysBus
    Set bus = mUser
    Do While bus.NextMessage()
        If bus.Kind = 4 Then
            Select Case bus.Member
            Case "ActiveChanged": If Right$(bus.Interface, 12) = ".ScreenSaver" Then LockIs bus.ReadLong() <> 0
            Case "SettingChanged": If bus.ReadText() = "org.freedesktop.appearance" Then ThemeSoon
            End Select
        End If
        If Not mUser Is bus Then Exit Function
    Loop
    If bus.IsOver Then Set mUser = Nothing: Unwatch bus.Fd
End Function

Private Sub Answered(ByVal Bus As SysBus)
    Dim s As String
    Select Case Bus.ReplyTo
    Case mSleepAsked
        LetGo mSleepLock
        mSleepLock = Bus.TakeFd() + 1
    Case mEndAsked
        LetGo mEndLock
        mEndLock = Bus.TakeFd() + 1
    Case mSessionAsked
        mSession = Bus.ReadText()
        Listen Bus, "sender='" & LOGIND & "',path='" & mSession & "'"
        mStateAsked = Bus.Ask(LOGIND, mSession, PROPS, "GetAll", SESSION)
    Case mStateAsked
        ReadState Bus
        mKnown = True
    End Select
End Sub

' ---------------------------------------------------------------- sleep and shutdown

Private Sub WatchSleep()
    If SystemBus() Then Listen mSystem, "sender='" & LOGIND & "',interface='" & MANAGER & "',member='PrepareForSleep'"
End Sub

Private Function Hold(ByVal What As String) As Long
    Hold = mSystem.Ask(LOGIND, MANAGER_PATH, MANAGER, "Inhibit", What, AppTitle(), "The program saves its work", "delay")
End Function

Private Sub HoldSleep()
    If Not mSystem Is Nothing Then mSleepAsked = Hold("sleep")
End Sub

Private Sub WatchShutdown()
    If Not SystemBus() Then Exit Sub
    Listen mSystem, "sender='" & LOGIND & "',interface='" & MANAGER & "',member='PrepareForShutdown'"
    mEndAsked = Hold("shutdown")
End Sub

Private Sub Sleeps(ByVal Begins As Boolean)
    If Begins Then
        Announce TellPowerSuspend
        LetGo mSleepLock
    Else
        If [@Handled]("SysInfo", "PowerSuspend") Then HoldSleep
        Announce TellPowerResume
    End If
End Sub

' Cancel cannot hold it up here, but the program is then not ended by this event.
Private Sub Shuts(ByVal Begins As Boolean)
    Dim cancel As Boolean
    If [@Handled]("SysInfo", "SessionEnding") Then
        If Not Begins Then
            If mEndLock = 0 Then mEndAsked = Hold("shutdown")
            Exit Sub
        End If
        Announce TellSessionEnding, 0, Cancel:=cancel
        If Not cancel Then
            EndIsNear 15
            ' (they are asked now: logind waits until the program has ended)
            If ProjectCarried Then
                If Not NoneLoaded() Then Exit Sub
            Else
                If Not NoForms() Then Exit Sub
            End If
        End If
        LetGo mEndLock
    End If
End Sub

' ---------------------------------------------------------------- the session

Private Sub WatchLock()
    FindSession
    If UserBus() Then Listen mUser, "member='ActiveChanged'"
End Sub

Private Sub FindSession()
    Dim s As String
    mLocked = False
    If Not SystemBus() Then Exit Sub
    s = SysEnvironment("XDG_SESSION_ID")
    mById = (s <> "")
    AskSession IIf(mById, s, "auto")
End Sub

Private Sub AskSession(ByVal Id As String)
    mSessionAsked = mSystem.Ask(LOGIND, MANAGER_PATH, MANAGER, "GetSession", Id)
End Sub

' Names and values of the session: all of them, or those that changed.
Private Sub ReadState(ByVal Bus As SysBus)
    Dim last As Long, name As String, sort As String, active As Boolean, locked As Boolean
    active = mActive: locked = mLocked
    last = Bus.OpenNames()
    Do
        name = Bus.ReadName(last)
        If name = "" Then Exit Do
        sort = Bus.ReadKind()
        Select Case name
        Case "Active": active = Bus.ReadLong() <> 0
        Case "LockedHint": locked = Bus.ReadLong() <> 0
        Case "Remote": mRemote = Bus.ReadLong() <> 0
        Case Else: Bus.SkipOne sort
        End Select
    Loop
    If Not mKnown Then mActive = active: mLocked = locked: Exit Sub
    If active <> mActive Then
        mActive = active
        Announce IIf(active, TellSessionConnected, TellSessionDisconnected), -CLng(mRemote)
    End If
    LockIs locked
End Sub

' A lock is told in up to three ways; the first one counts.
Private Sub LockIs(ByVal Locked As Boolean)
    If Locked = mLocked Then Exit Sub
    mLocked = Locked
    Announce IIf(Locked, TellSessionLocked, TellSessionUnlocked)
End Sub
