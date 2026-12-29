Attribute VB_Name = "M"
Sub Main(): Console.Show
 Dim n As Node, k As Node, i As Long
 For i = 1 To 2000000
 Set k = New Node
 Set k.NextOne = n
 Set n = k
 Next
 Set k = Nothing
 Console.WriteLine "made"
 Set n = Nothing
 Console.WriteLine "gone"
End Sub
