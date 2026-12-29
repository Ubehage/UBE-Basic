VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Counter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Private First As Counter

Private Sub Class_Terminate()
  Console.WriteLine "end " & Name
End Sub

Public Function Count() As Long
  Static N As Long
  N = (N + 1)
  Count = N
End Function

Public Property Get Calls() As Long
  Static N As Long
  N = (N + 1)
  Calls = N
End Property

Public Static Function Total() As Long
  Dim T As Long
  T = (T + 10)
  Total = T
End Function

Public Sub Keep(ByVal Text As String)
  Static Kept As Counter
  Static S As String
  Static Seen(1 To 3) As Long
  Static Last As Variant
  Static Made As New Counter
  S = (S & Text)
  Seen(Len(S)) = Len(S)
  If (Kept Is Nothing) Then
    Set Kept = New Counter
    Kept.Name = (Name & ".kept")
    Set First = New Counter
    First.Name = (Name & ".first")
    Set Last = New Counter
    Last.Name = (Name & ".last")
    Made.Name = (Name & ".made")
  End If
  Console.WriteLine (Name & " kept " & S & " in " & Kept.Name & ", " & CStr(Seen(1) + Seen(2) + Seen(3)) & ", " & Last.Name & ", " & Made.Name)
End Sub
