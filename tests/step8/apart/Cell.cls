VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Function Bump() As Long
    gCount = gCount + 1
    Bump = gCount
End Function

Public Function Counts() As Long
    Counts = Counted()
End Function

Public Property Get Thread() As Long
    Thread = App.ThreadID
End Property

' How often Main has run, and on which thread it ran last.
Public Property Get Mains() As Long
    Mains = gMains
End Property

Public Property Get MainThread() As Long
    MainThread = gMainThread
End Property

Public Property Get Text() As String
    Text = gText & "," & gParts(2)
End Property

Public Property Let Text(ByVal S As String)
    gText = S: gParts(2) = S & "2"
End Property

' The record at At is told when this thread's variables go, and (4) when its form does.
Public Sub Keep(ByVal At As LongLong)
    Set gKeeper = New Keeper
    gKeeper.At = At
    gTell = At
End Sub

' The objects of the module variables go, also that of the form, which stays after Unload: the library may leave memory.
Public Sub Free()
    gTell = 0
    Set Plate = Nothing
    Set gKeeper = Nothing
End Sub

Public Sub OpenPlate(ByVal Caption As String)
    Plate.Caption = Caption
    Plate.Text1.Text = Caption
    Plate.Show
End Sub

Public Property Get PlateSays() As String
    PlateSays = Plate.Caption & "," & Plate.Text1.Text & "," & Plate.Changes & "," & Forms.Count
End Property

Public Property Get FormCount() As Long
    FormCount = Forms.Count
End Property

Public Sub ClosePlate()
    Unload Plate
End Sub

#If Works Then
' A thread of the library's own has variables of its own too, and a form.
Public Function Work(ByVal N As Long) As String
    Dim t As Object
    Set t = CallNew Worked(N)
    t.Wait
    Work = t.Result & "|" & gCount
End Function

Public Function Worked(ByVal N As Long) As String
    Dim i As Long
    For i = 1 To N: gCount = gCount + 1: Next
    Load Plate
    Plate.Text1.Text = "worker"
    Worked = gCount & "," & gMains & "," & Plate.Text1.Text & "," & Forms.Count
    Unload Plate
End Function

' The worker uses the form of the thread that calls.
Public Function WorkOn() As String
    Dim t As Object
    Plate.Text1.Text = "mine"
    Set t = CallNew Touch(Plate)
    Do While t.Running: DoEvents: Loop
    t.Wait
    WorkOn = Plate.Text1.Text & "," & t.Result
End Function

Public Function Touch(ByVal F As Plate) As String
    F.Text1.Text = F.Text1.Text & "+other"
    Touch = Forms.Count
End Function
#End If
