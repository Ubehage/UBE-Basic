VERSION 1.0 CLASS
Attribute VB_Name = "Tracked"
Option Explicit
Public Name As String
Private WithEvents mSource As Emitter
Private mArr(0 To 3) As Variant

Private Sub Class_Initialize()
    Live = Live + 1
    mArr(1) = "made"
End Sub

Private Sub Class_Terminate()
    Live = Live - 1
    If Name = "calls" Then If Work(50) = 50 Then Ended = Ended + 1
    If Name = "dive" Then
        On Error Resume Next
        Dive 1
        LastDive = Err.Number
    End If
End Sub

Public Sub Method(ByVal N As Long, ByVal S As String)
    Dim t As New Tracked
    t.Method N + 1, Left$(S, 3) & "m"
End Sub

Public Property Get Prop() As Long
    Dim s As String
    s = "p" & Name
    Prop = Me.Prop + Len(s)
End Property
Public Property Let Prop(ByVal V As Long)
    Dim s As String
    s = "l" & V
    Prop = V + 1
    Name = s
End Property

Public Function LateMethod(ByVal X As Variant) As Variant
    Dim o As Object
    Set o = Me
    LateMethod = o.LateMethod(Left$(X, 2) & "")
End Function

Public Property Get Dflt(ByVal N As Long) As Variant
Attribute Dflt.VB_UserMemId = 0
    Dflt = Me(N + 1)
End Property

Public Sub Watch(ByVal E As Emitter)
    Set mSource = E
End Sub

Private Sub mSource_Fired(ByVal S As String)
    On Error Resume Next
    If Fired28 > 0 Then Exit Sub
    mSource.Fire
    If Err.Number = 28 Then Fired28 = Fired28 + 1
End Sub
