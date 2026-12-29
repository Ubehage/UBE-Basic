VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Src"
Option Explicit
' The event source (as vb6-lang/measure/m88-events/Src.cls, with the event Carry added).

Public Event Changed(ByVal N As Long, S As String)
Public Event Ping()
Public Event Carry(ByVal Text As String, ByVal Who As Src, Arr() As Long, Total As Long)
Public Name As String

Public Function Fire(ByVal N As Long) As String
    Dim s As String
    s = "<"
    RaiseEvent Changed(N, s)
    Log "after raise " & N & " s=" & s & " N=" & N
    Fire = s
End Function

Public Sub FirePing()
    RaiseEvent Ping
End Sub

' Text and Me ByVal (each handler its own), Arr and Total ByRef (one place for all of them).
Public Sub FireCarry(ByVal Text As String, Arr() As Long, Total As Long)
    RaiseEvent Carry(Text & "!", Me, Arr, Total)
    Log "after carry " & Text & " arr " & Arr(1) & " total " & Total
End Sub

Private Sub Class_Initialize()
    RaiseEvent Ping
End Sub

Private Sub Class_Terminate()
    Log "term src " & Name
End Sub
