VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Lane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public Event Tick(ByVal N As Long, ByVal Thread As Long)
Private mName As String

Private Sub Class_Initialize()
    gLanes = gLanes + 1
End Sub

Private Sub Class_Terminate()
    gLanes = gLanes - 1
    If mName <> "" Then Note mName & " ends, " & gText & " " & gTexts(2)
End Sub

Public Property Let Name(ByVal S As String)
    mName = S
End Property

Public Property Get Thread() As Long
    Thread = App.ThreadID
End Property

' How often Main has run on this thread, and in how many threads it ran.
Public Property Get Mains() As Long
    Mains = gMains
End Property

Public Property Get MainThread() As Long
    MainThread = gMainThread
End Property

Public Property Get StartMode() As Long
    StartMode = App.StartMode
End Property

Public Property Get Lanes() As Long
    Lanes = gLanes
End Property

Public Property Get Shared() As String
    Shared = gText & "/" & gTexts(2) & "/" & gKind.S & "/" & gKind.N & "/" & Counted() & "/" & Only.N
End Property

Public Sub SetShared(ByVal S As String, ByVal N As Long)
    gText = S: gTexts(2) = S & "2": gKind.S = S & "k": gKind.N = N: Only.N = N + 1
End Sub

' An object that this one makes with New, and one that it asks for as others do.
Public Function Sibling() As Lane
    Set Sibling = New Lane
End Function

Public Function Outsider(ByVal Project As String) As Lane
    Set Outsider = CreateObject(Project & ".Lane")
End Function

Public Function OutsiderThread(ByVal Project As String) As Long
    Dim x As Lane, o As Object
    Set x = CreateObject(Project & ".Lane")
    OutsiderThread = x.Thread
    Set o = x
    If o.Thread <> x.Thread Then OutsiderThread = -1
End Function

' One that lives as long as this thread, whose Class_Terminate reads the module's variables.
Public Sub Keep(ByVal S As String)
    Set gKept = New Lane
    gKept.Name = S
End Sub

' Works for so long without letting anybody in, or while letting calls in.
Public Function Work(ByVal Milliseconds As Long) As Double
    Dim t As Double, x As Double
    t = Timer
    Do While (Timer - t) * 1000 < Milliseconds
        x = x + 1
    Loop
    Work = x
End Function

Public Sub WorkLater(ByVal Milliseconds As Long)
    gTicks = 0
    RaiseEvent Tick(0, App.ThreadID)
    Work Milliseconds
    RaiseEvent Tick(1, App.ThreadID)
End Sub

Public Function Yield(ByVal Milliseconds As Long) As Long
    Dim t As Double
    gTicks = 0
    t = Timer
    Do While (Timer - t) * 1000 < Milliseconds
        DoEvents
    Loop
    Yield = gTicks
End Function

Public Sub Poke()
    gTicks = gTicks + 1
End Sub

Public Sub Fail(ByVal N As Long, ByVal S As String)
    Err.Raise N, "Lane", S
End Sub

' The form of this thread is shown, or unloaded; the error that gives.
Public Function LoadPlate(ByVal Wanted As Boolean) As Long
    On Error Resume Next
    If Wanted Then Plate.Show Else Unload Plate
    LoadPlate = Err.Number
End Function

Public Sub ClosePlate(ByVal Milliseconds As Long)
    Plate.Closer.Interval = Milliseconds
    Plate.Closer.Enabled = True
End Sub

' The form of this thread is shown modally until its timer closes it; the error that gives.
Public Function ModalPlate(ByVal Milliseconds As Long) As Long
    On Error Resume Next
    Plate.Closer.Interval = Milliseconds
    Plate.Closer.Enabled = True
    Plate.Show vbModal
    ModalPlate = Err.Number
End Function

' The handles that the program has of GDI (0) and of windows and the like (1).
Public Property Get Handles(ByVal Kind As Long) As Long
    Handles = GetGuiResources(GetCurrentProcess(), Kind)
End Property

Public Property Get Process() As Long
    Process = GetCurrentProcessId()
End Property
