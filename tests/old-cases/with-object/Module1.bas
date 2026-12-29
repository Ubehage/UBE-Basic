Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean

Private Type Pair
  N As Long
  K As Kid
End Type

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Function MakeKid() As Kid
  Set MakeKid = New Kid
End Function

Private Sub WithTests()
  Dim K As Kid
  Dim O As Object
  Dim V As Variant
  Dim N As New Kid
  On Error Resume Next
  Set K = New Kid
  With K
    .Name = "w"
    Console.WriteLine "with " & .Name & " " & .Twice(2)
    .Run
    Set K = Nothing
    Console.WriteLine "with after nothing " & .Name
  End With
  Console.WriteLine "after end with"
  With New Kid
    .Run
  End With
  Console.WriteLine "after with new"
  With MakeKid()
    .Run
  End With
  Console.WriteLine "after with make"
  With K
    Console.WriteLine "with nothing a"
    .Run
    Report "with nothing run"
    Console.WriteLine "with nothing b"
  End With
  Report "with nothing end"
  Set O = New Kid
  With O
    .Name = "o"
    .Run
    .Missing
    Report "with object missing"
  End With
  Set O = Nothing
  Set V = New Kid
  With V
    .Run
  End With
  V = Empty
  With N
    .Run
  End With
  Set N = Nothing
  Set K = New Kid
  Set K.Partner = New Kid
  With K.Partner
    .Run
    With .Partner
      Console.WriteLine "inner nothing"
      .Run
      Report "inner run"
    End With
  End With
  Set K = Nothing
  Console.WriteLine "with end"
End Sub

Private Sub WithExit()
  With New Kid
    .Run
    Exit Sub
  End With
End Sub

Private Sub WithVariant()
  Dim V As Variant
  On Error Resume Next
  V = 5
  With V
    Console.WriteLine "with number a"
    .Run
    Report "with number run"
  End With
  V = Empty
  With V
    .Run
    Report "with empty run"
  End With
End Sub

Private Sub WithAssign()
  Dim K As Kid
  Set K = New Kid
  With K
    Set K = New Kid
    Console.WriteLine "with holds " & .Name & " k " & K.Name
  End With
  Console.WriteLine "after with"
  Set K = Nothing
End Sub

Private Sub WithMembers()
  Dim K As Kid
  Dim P As Pair
  Dim A(1 To 2) As Kid
  Set K = New Kid
  With K
    Set .Partner = New Kid
    .Partner.Name = "p"
    Console.WriteLine "partner " & .Partner.Name & " " & (.Partner Is K.Partner)
    .Partner.Run
    Set .Partner = Nothing
    Console.WriteLine "partner gone " & (.Partner Is Nothing)
  End With
  Set P.K = K
  With P
    .N = 3
    .K.Run
    Console.WriteLine "pair " & .N & " " & .K.Name
  End With
  Set P.K = Nothing
  Set A(2) = K
  Set K = Nothing
  With A(2)
    .Name = "a"
    .Run
    Set A(2) = Nothing
    Console.WriteLine "element held " & .Name
  End With
  Console.WriteLine "members end"
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  Console.WriteLine "start"
  WithTests
  WithExit
  Console.WriteLine "after with exit"
  WithVariant
  WithAssign
  WithMembers
  Console.WriteLine "end of main"
End Sub
