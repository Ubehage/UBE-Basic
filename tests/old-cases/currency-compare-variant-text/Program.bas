Option Explicit
Private Function B(ByVal X As Boolean) As String
  If X Then B = "T" Else B = "F"
End Function
Private Sub Row(ByVal T As String, ByVal C As Currency, ByVal Name As String)
  Dim V As Variant, S As String, R As String, L As String, K As Variant
  On Error Resume Next
  V = T: S = T
  L = L & " VC "
  Err.Clear: R = "?": R = B(V = C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(V <> C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(V < C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(V > C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(V <= C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(V >= C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  L = L & " CV "
  Err.Clear: R = "?": R = B(C = V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C <> V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C < V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C > V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C <= V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C >= V): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  L = L & " SC "
  Err.Clear: R = "?": R = B(S = C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(S <> C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(S < C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(S > C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(S <= C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(S >= C): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  L = L & " CS "
  Err.Clear: R = "?": R = B(C = S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C <> S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C < S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C > S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C <= S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: R = "?": R = B(C >= S): If Err.Number <> 0 Then R = "e" & Err.Number
  L = L & R
  Err.Clear: K = Empty: K = CCur(V): L = L & " CCur " & K & " e" & Err.Number
  Console.WriteLine Name & " vs " & C & ":" & L
End Sub
Sub Main()
  Console.Show
  Row "0.00005", 0@, "0.00005"
  Row "0.00005", 0.0001@, "0.00005"
  Row "0.00015", 0@, "0.00015"
  Row "0.00015", 0.0001@, "0.00015"
  Row "0.000049", 0@, "0.000049"
  Row "0.000049", 0.0001@, "0.000049"
  Row "0.000051", 0@, "0.000051"
  Row "0.000051", 0.0001@, "0.000051"
  Row "-0.00005", 0@, "-0.00005"
  Row "-0.00005", 0.0001@, "-0.00005"
  Row "922337203685477.58075", 0@, "922337203685477.58075"
  Row "922337203685477.58075", 0.0001@, "922337203685477.58075"
  Row "922337203685477.58065", 0@, "922337203685477.58065"
  Row "922337203685477.58065", 0.0001@, "922337203685477.58065"
  Row "922337203685478", 0@, "922337203685478"
  Row "922337203685478", 0.0001@, "922337203685478"
  Row "1E20", 0@, "1E20"
  Row "1E20", 0.0001@, "1E20"
  Row "-1E20", 0@, "-1E20"
  Row "-1E20", 0.0001@, "-1E20"
  Row "-922337203685477.58085", 0@, "-922337203685477.58085"
  Row "-922337203685477.58085", 0.0001@, "-922337203685477.58085"
  Row "922337203685477.5807", 922337203685477.5807@, "max"
  Row "0.000050000000000000001", 0@, "0.000050000000000000001"
  Row "0.000050000000000000001", 0.0001@, "0.000050000000000000001"
  Row "922337203685477.58065", 922337203685477.5807@, "922337203685477.58065"
  Row "922337203685477.5806", 922337203685477.5806@, "922337203685477.5806"
  Row "-922337203685477.5808", -922337203685477.5807@ - 0.0001@, "-922337203685477.5808"
  Row "-922337203685477.58085", -922337203685477.5807@ - 0.0001@, "-922337203685477.58085"
  Row "&H10", 16@, "&H10"
  Row " 1 ", 1@, "space 1 space"
  Row "1E-4", 0.0001@, "1E-4"
  Row "abc", 0@, "abc"
  Row "", 0@, "empty text"
  Row "1E35", 0@, "1E35"
  Row "-1E35", 0@, "-1E35"
  Row "1E400", 0@, "1E400"
  Row "-1E400", 0@, "-1E400"
  Row "-0.00015", 0@, "-0.00015"
  Row "&HFFFFFFFFFFFFFFFF", 0@, "&HFFFFFFFFFFFFFFFF"
  Row "&H7FFFFFFFFFFFFFFF", 0@, "&H7FFFFFFFFFFFFFFF"
  Console.WriteLine "end"
End Sub
