VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tally"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mTotal As Long
Event Told(ByVal N As Long)

Public Property Get Total() As Long
Attribute Total.VB_UserMemId = 0
    Total = mTotal
End Property

Public Property Let Total(ByVal NewTotal As Long)
    mTotal = NewTotal
End Property

Public Function Add(ByVal N As Long) As Long
    mTotal = mTotal + N: Add = mTotal
End Function

Public Property Get Process() As Long
    Process = App.ThreadID
End Property

Public Function Fresh(ByVal Start As Long) As Tally
    Set Fresh = New Tally
    Fresh.Total = Start
End Function

Public Function SumWith(ByVal Other As Tally) As Long
    SumWith = mTotal + Other.Total
End Function

Public Function LateSumWith(ByVal Other As Object) As Long
    LateSumWith = mTotal + Other.Total
End Function

Public Function IsMe(ByVal Other As Object) As Boolean
    IsMe = (Other Is Me)
End Function

Public Sub Replace(ByRef Other As Object)
    Dim t As Tally
    Set t = New Tally
    t.Total = Other.Total + 1000
    Set Other = t
End Sub

Public Sub Leave(ByRef Other As Object)
    Other.Total = Other.Total + 1
End Sub

Public Property Get Numbers() As Collection
    Set Numbers = New Collection
    Numbers.Add 1: Numbers.Add 2: Numbers.Add 3
End Property

Public Sub Tell(ByVal N As Long)
    RaiseEvent Told(N)
End Sub

Public Sub Refuse()
    Err.Raise vbObjectError + 77, "Tally", "refused by the other program"
End Sub
