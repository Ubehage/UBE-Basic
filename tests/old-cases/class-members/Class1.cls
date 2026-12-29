VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Count As Long
Public Other As Class1
Private Secret As Long

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Secret = Made * 100
End Sub

Private Sub Class_Terminate()
  Ended = Ended + 1
  If Ended <= 20 Then Console.WriteLine "term " & Name
End Sub

Public Sub Add(ByVal N As Long)
  Count = Count + N
  Me.Count = Me.Count + 1
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function

Public Function Describe() As String
  Describe = Me.Name & " count " & Count & " secret " & Secret & " twice " & Me.Twice(Count)
End Function

Public Sub MakeOther()
  Set Other = New Class1
  Other.Name = Name & "-other"
  Set Me.Other = Other
End Sub

Public Sub Drop()
  Set Kept = Nothing
  Console.WriteLine "dropped, still " & Name
End Sub
