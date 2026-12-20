Attribute VB_Name = "Program"
Option Explicit

Private Declare Function MulDiv Lib "kernel32" (ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long

'Twice a whole number.
Private Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function

'Half a Double.
Private Function Half(ByVal D As Double) As Double
  Half = (D / 2)
End Function

'Gives its argument, 7 when left out, or 5 from text.
Private Function Opt(Optional ByVal N As Long = 7) As Long
  Opt = N
End Function

'Gives its argument, its default the text "2.5".
Private Function OptText(Optional ByVal N As Long = "2.5") As Long
  OptText = N
End Function

'Gives the type and value of the first item.
Private Function First(ParamArray P() As Variant) As String
  First = TypeName(P(0)) & " " & P(0)
End Function

'Writes a result with its type and the error, then clears it.
Private Sub W(ByVal Name As String, ByVal R As Variant)
  Console.WriteLine Name & " = [" & CStr(R) & "] " & TypeName(R) & " err " & Err.Number
  Err.Clear
End Sub

'Text passed ByVal to number parameters of the program's procedures, a Declare's, a class's field, property and
'method.
Sub Main()
  Dim R As Variant, K As Kid
  Console.Show
  On Error Resume Next
  R = "-": R = Twice("2.5"): W "twice 2.5", R
  R = "-": R = Twice("abc"): W "twice abc", R
  R = "-": R = Twice("1e30"): W "twice 1e30", R
  R = "-": R = Half("3"): W "half", R
  R = "-": R = Opt("4.5"): W "opt 4.5", R
  R = "-": R = Opt(): W "opt none", R
  R = "-": R = OptText(): W "opt text", R
  R = "-": R = First("5"): W "paramarray", R
  R = "-": R = MulDiv("6", "4", "3"): W "declare", R
  R = "-": R = MulDiv("6", "x", "3"): W "declare x", R
  Set K = New Kid
  K.Age = "7"
  K.Count = "3.5"
  K.Add "5"
  W "class", K.Age & " " & K.Count & " " & K.Total
End Sub
