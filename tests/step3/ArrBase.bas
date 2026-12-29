Attribute VB_Name = "ArrBase"
Option Explicit
Option Base 1
' Option Base 1 applies to this module's declarations and ReDims.
Public BaseFixed(3) As Long

Public Sub TestBase()
    Dim d() As String
    ReDim d(2)
    Console.WriteLine "base1 fixed " & LBound(BaseFixed) & " to " & UBound(BaseFixed) & ", redim " & LBound(d) & " to " & UBound(d)
    ReDim d(0 To 1)
    Console.WriteLine "base1 explicit " & LBound(d) & " to " & UBound(d)
End Sub
