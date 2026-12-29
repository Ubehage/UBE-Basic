VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Meter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Keeps a gauge of another component, hears its events and hands both on.
Public Event Moved(ByVal Which As UbeParts.Gauge, ByVal Way As Long)

Private WithEvents mGauge As UbeParts.Gauge

Private Sub Class_Initialize()
    Set mGauge = New UbeParts.Gauge
    mGauge.Label = "own"
End Sub

Public Property Get Needle() As UbeParts.Gauge
    Set Needle = mGauge
End Property

Public Property Set Needle(ByVal NewGauge As UbeParts.Gauge)
    Set mGauge = NewGauge
End Property

Private Sub mGauge_Changed(ByVal OldValue As Long, ByVal NewValue As Long)
    RaiseEvent Moved(mGauge, NewValue - OldValue)
End Sub

' The two of other makers and the own Disc by one interface.
Public Function AreaOf(ByVal F As UbeParts.Figure) As Double
    AreaOf = F.Area
End Function

Public Function NewFigure(ByVal Kind As String) As UbeParts.Figure
    If Kind = "box" Then
        Dim b As New UbeParts.Box
        b.Side = 3
        Set NewFigure = b
    Else
        Dim d As New Disc
        d.Radius = 2
        Set NewFigure = d
    End If
End Function

Public Function PersonFrom(ByRef F As UbeParts.Files, ByVal Name As String) As String
    Dim p As UbeParts.Person
    p = F.Make(Name)
    p.Home.Town = "here"
    PersonFrom = F.Tell(p)
End Function

Public Sub Fail()
    Dim g As New UbeParts.Gauge
    g.Fail 9
End Sub
