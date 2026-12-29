Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Function MakeKid() As Kid
  Set MakeKid = New Kid
End Function

Sub Main()
  Console.Show
  Dim K As Kid
  Dim O As Object
  Dim V As Variant
  Dim T As Other
  Dim A(1 To 2) As Kid
  Dim B As Boolean
  On Error Resume Next
  Console.WriteLine "typeof nothing " & (TypeOf K Is Kid)
  Report "typeof nothing"
  Console.WriteLine "typeof object nothing " & (TypeOf O Is Object)
  Report "typeof object nothing"
  Set K = New Kid
  Set T = New Other
  Set O = K
  Console.WriteLine "typeof " & (TypeOf K Is Kid) & " " & (TypeOf K Is Other) & " " & (TypeOf K Is Object)
  Console.WriteLine "typeof object " & (TypeOf O Is Kid) & " " & (TypeOf O Is Other) & " " & (TypeOf O Is Object)
  Console.WriteLine "typeof other " & (TypeOf T Is Kid) & " " & (TypeOf T Is Other)
  Console.WriteLine "not " & (Not TypeOf K Is Kid) & " " & (Not TypeOf K Is Other)
  If TypeOf O Is Kid Then Console.WriteLine "if typeof"
  If TypeOf O Is Kid And TypeOf T Is Other Then Console.WriteLine "and typeof"
  If Not TypeOf O Is Other Then Console.WriteLine "if not typeof"
  B = TypeOf K Is Kid = True
  Console.WriteLine "compared " & B & " " & (TypeOf K Is Kid = False)
  Console.WriteLine "me " & K.IsKid
  Set A(2) = K
  Console.WriteLine "element " & (TypeOf A(2) Is Kid)
  Console.WriteLine "element nothing " & (TypeOf A(1) Is Kid)
  Report "element nothing"
  Set V = K
  Console.WriteLine "typeof variant " & (TypeOf V Is Kid) & " " & (TypeOf V Is Other) & " " & (TypeOf V Is Object)
  Set V = Nothing
  Console.WriteLine "typeof variant nothing " & (TypeOf V Is Kid)
  Report "typeof variant nothing"
  V = 5
  Console.WriteLine "typeof variant number " & (TypeOf V Is Kid)
  Report "typeof variant number"
  V = Empty
  Console.WriteLine "typeof variant empty " & (TypeOf V Is Kid)
  Report "typeof variant empty"
  Console.WriteLine "typeof make " & (TypeOf MakeKid() Is Kid)
  Console.WriteLine "typeof make other " & (TypeOf MakeKid() Is Other)
  Set A(2) = Nothing
  Set K = Nothing
  Set O = Nothing
  Set T = Nothing
  Console.WriteLine "end of main"
End Sub
