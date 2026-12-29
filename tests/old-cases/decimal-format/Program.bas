'Format of a Decimal with the named formats and number formats with all its digits (0.0.273).
Option Explicit

'Returns text as a Decimal.
Function D(ByVal T As String) As Variant
  D = CDec(T)
End Function

'Writes V in each format, or the error.
Sub Fm(ByVal Label As String, V As Variant)
  Dim Styles As Variant
  Dim I As Long
  Dim W As String
  Dim T As String
  On Error Resume Next
  Styles = Array("Currency", "Standard", "Percent", "Scientific", "Yes/No", "General Number", "Fixed", "0.##", "#,##0.00;(#,##0.00)", "0.00E+00", "##0.0000000000000000000000000000")
  For I = 0 To UBound(Styles)
    W = Styles(I)
    Err.Clear
    T = Format(V, W)
    If (Err.Number <> 0) Then T = "err " & Err.Number
    Console.WriteLine Label & " [" & W & "] " & T
  Next I
End Sub

'Formats six Decimals.
Sub Main()
  Console.Show
  Fm "a", D("1234.565")
  Fm "b", D("-0.005")
  Fm "c", D("79228162514264337593543950335")
  Fm "d", D("0.0000000000000000000000000001")
  Fm "e", D("-1234567890123456789.125")
  Fm "f", D("0")
End Sub
