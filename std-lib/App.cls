VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "App"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "EXEName LogMode LogPath Path PrevInstance RetainedProject StartMode ThreadID UnattendedApp"
' The program (vb6-lang/24-app-and-globals.md "App"). It keeps nothing itself: what can change is in AppData, one for the
' whole program; the rest are constants from the project file (CodeGen.ProjectValue).
Option Explicit

' The folder of the program's file, without a mark at its end except for a root.
Public Property Get Path() As String
    Path = AppFolder()
End Property

Public Property Get EXEName() As String
    EXEName = AppExeName()
End Property

Public Property Get Title() As String
    Title = AppTitle()
End Property

Public Property Let Title(ByVal Value As String)
    AppTextLet APP_TITLE, Value
End Property

Public Property Get HelpFile() As String
    HelpFile = AppText(APP_HELPFILE)
End Property

Public Property Let HelpFile(ByVal Value As String)
    AppTextLet APP_HELPFILE, Value
End Property

' How many processors the program may run on (vb6-lang/03-threads.md).
Public Property Get ProcessorCount() As Long
    ProcessorCount = SysProcessorCount()
End Property

Public Property Get PrevInstance() As Boolean
    PrevInstance = AppPrevInstance()
End Property

' 1: the program (an ActiveX EXE) was started because another one wants an object of it.
Public Property Get StartMode() As Integer
    StartMode = StartedMode
End Property

Public Property Get Major() As Integer
    Major = ProjectMajor
End Property

Public Property Get Minor() As Integer
    Minor = ProjectMinor
End Property

Public Property Get Revision() As Integer
    Revision = ProjectRevision
End Property

Public Property Get Comments() As String
    Comments = ProjectCommentsText
End Property

Public Property Get CompanyName() As String
    CompanyName = ProjectCompanyText
End Property

Public Property Get FileDescription() As String
    FileDescription = ProjectDescriptionText
End Property

Public Property Get LegalCopyright() As String
    LegalCopyright = ProjectCopyrightText
End Property

Public Property Get LegalTrademarks() As String
    LegalTrademarks = ProjectTrademarksText
End Property

Public Property Get ProductName() As String
    ProductName = ProjectProductText
End Property

Public Property Get hInstance() As LongPtr
    hInstance = SysInstance()
End Property

Public Property Get ThreadID() As Long
    ThreadID = SysThreadId()
End Property

Public Property Get NonModalAllowed() As Boolean
    NonModalAllowed = True
End Property

Public Property Get RetainedProject() As Boolean
End Property

Public Property Get UnattendedApp() As Boolean
    UnattendedApp = (ProjectUnattended <> 0)
End Property

' The code the program ends with (00-foundations.md "Exit code"): the value of a Function Main goes before it.
Public Property Get ExitCode() As Long
    ExitCode = AppExitCode
End Property

Public Property Let ExitCode(ByVal Value As Long)
    AppExitCode = Value
End Property

' Kept for the program's windows, which come later.
Public Property Get TaskVisible() As Boolean
    TaskVisible = (AppNumber(APP_TASKHIDDEN) = 0)
End Property

Public Property Let TaskVisible(ByVal Value As Boolean)
    AppNumberLet APP_TASKHIDDEN, IIf(Value, 0, 1)
End Property

' ---- calls to other programs' objects (kept for the COM side)

Public Property Get OleServerBusyTimeout() As Long
    OleServerBusyTimeout = AppNumber(APP_BUSYTIME)
End Property

Public Property Let OleServerBusyTimeout(ByVal Value As Long)
    AppNumberLet APP_BUSYTIME, Value
End Property

Public Property Get OleServerBusyMsgTitle() As String
    OleServerBusyMsgTitle = AppText(APP_BUSYTITLE)
End Property

Public Property Let OleServerBusyMsgTitle(ByVal Value As String)
    AppTextLet APP_BUSYTITLE, Value
End Property

Public Property Get OleServerBusyMsgText() As String
    OleServerBusyMsgText = AppText(APP_BUSYTEXT)
End Property

Public Property Let OleServerBusyMsgText(ByVal Value As String)
    AppTextLet APP_BUSYTEXT, Value
End Property

Public Property Get OleServerBusyRaiseError() As Boolean
    OleServerBusyRaiseError = (AppNumber(APP_BUSYRAISE) <> 0)
End Property

Public Property Let OleServerBusyRaiseError(ByVal Value As Boolean)
    AppNumberLet APP_BUSYRAISE, IIf(Value, 1, 0)
End Property

Public Property Get OleRequestPendingTimeout() As Long
    OleRequestPendingTimeout = AppNumber(APP_PENDINGTIME)
End Property

Public Property Let OleRequestPendingTimeout(ByVal Value As Long)
    AppNumberLet APP_PENDINGTIME, Value
End Property

Public Property Get OleRequestPendingMsgTitle() As String
    OleRequestPendingMsgTitle = AppText(APP_PENDINGTITLE)
End Property

Public Property Let OleRequestPendingMsgTitle(ByVal Value As String)
    AppTextLet APP_PENDINGTITLE, Value
End Property

Public Property Get OleRequestPendingMsgText() As String
    OleRequestPendingMsgText = AppText(APP_PENDINGTEXT)
End Property

Public Property Let OleRequestPendingMsgText(ByVal Value As String)
    AppTextLet APP_PENDINGTEXT, Value
End Property

' ---- the log

Public Property Get LogMode() As Long
    LogMode = LogModeNow()
End Property

Public Property Get LogPath() As String
    LogPath = AppText(APP_LOGPATH)
End Property

Public Sub StartLogging(ByVal LogTarget As String, ByVal LogModes As Long)
    LogStart LogTarget, LogModes
End Sub

Public Sub LogEvent(ByVal LogBuffer As String, Optional ByVal EventType As Long = 4)
    LogWrite LogBuffer, EventType
End Sub
