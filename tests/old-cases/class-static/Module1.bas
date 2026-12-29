Attribute VB_Name = "Module1"
Option Explicit

Public G As Counter

Sub Remember(ByVal Text As String)
  Static R As Counter
  Static O As Object
  Static L(1 To 2) As Counter
  If (R Is Nothing) Then
    Set R = New Counter
    R.Name = "module static"
    Set O = R
    Set L(2) = New Counter
    L(2).Name = "module static array"
  End If
  Console.WriteLine (R.Name & " " & Text & " " & CStr(R.Count) & " " & O.Name & " " & L(2).Name)
End Sub

Sub Main()
  Dim A As Counter
  Dim B As Counter
  Dim L As Object

  Console.Show
  Set A = New Counter
  A.Name = "a"
  Set B = New Counter
  B.Name = "b"
  Console.WriteLine ("count " & CStr(A.Count) & " " & CStr(A.Count) & " " & CStr(B.Count) & " " & CStr(A.Count))
  Console.WriteLine ("total " & CStr(A.Total) & " " & CStr(A.Total) & " " & CStr(B.Total))
  A.Keep "x"
  A.Keep "y"
  B.Keep "z"
  Set L = B
  Console.WriteLine ("calls late " & CStr(L.Calls))
  Console.WriteLine ("calls late " & CStr(L.Calls))
  Console.WriteLine ("calls b " & CStr(B.Calls))
  Console.WriteLine ("calls a " & CStr(A.Calls))
  Console.WriteLine "a goes"
  Set A = Nothing
  Console.WriteLine "a gone"
  Remember "one"
  Remember "two"
  Set G = New Counter
  G.Name = "g"
  Remember2
  Console.WriteLine "end of Main"
End Sub
