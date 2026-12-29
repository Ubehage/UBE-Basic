VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sink"
Option Explicit
' A WithEvents sink (as vb6-lang/measure/m88-events/Sink.cls). Mode says what its handler does
' besides logging.

Private WithEvents W As Src
Attribute W.VB_VarHelpID = -1
Public Name As String
Public Mode As String

Public Sub Attach(ByVal S As Src)
    Set W = S
End Sub

Public Sub Detach()
    Set W = Nothing
End Sub

' Sets W through a ByRef parameter.
Public Sub AttachByRef(ByVal S As Src)
    SetIt W, S
End Sub

Private Sub SetIt(O As Src, ByVal S As Src)
    Set O = S
End Sub

Public Function Holds() As String
    If W Is Nothing Then Holds = "Nothing" Else Holds = "an object"
End Function

Public Sub CallDirect()
    Dim t As String
    t = "d"
    W_Changed 99, t
    Log "direct t=" & t
End Sub

Private Sub W_Changed(ByVal N As Long, S As String)
    Log Name & " got " & N & " s=" & S
    S = S & Name
    N = N + 1000
    Select Case Mode
    Case "detach": Set W = Nothing: Mode = ""
    Case "reenter": Mode = "": Log Name & " inner returns " & W.Fire(N - 1000 + 100)
    Case "reattach": Mode = "": Set W = W
    Case "lastref": Mode = "": Set W = Nothing: Log Name & " dropped W"
    End Select
End Sub

Private Sub W_Carry(ByVal Text As String, ByVal Who As Src, Arr() As Long, Total As Long)
    Log Name & " carry " & Text & " from " & Who.Name & " arr " & Arr(1) & " total " & Total
    Text = Text & "?"
    Set Who = Nothing
    Arr(1) = Arr(1) + 1
    Total = Total + 10
End Sub

' Not a handler: Src has no event Other.
Private Sub W_Other()
End Sub

Private Sub Class_Terminate()
    Log "term sink " & Name
End Sub
