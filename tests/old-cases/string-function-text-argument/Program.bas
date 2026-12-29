Attribute VB_Name = "Program"
Option Explicit

'Writes a result with its type and the error, then clears it.
Private Sub W(ByVal Name As String, ByVal R As Variant)
  Console.WriteLine Name & " = [" & CStr(R) & "] " & TypeName(R) & " err " & Err.Number
  Err.Clear
End Sub

'Text where a string function takes a number is read as a whole number of 64 bits, rounded half to even.
Sub Main()
  Dim R As Variant, S As String
  Console.Show
  On Error Resume Next
  R = "-": R = Mid$("abcdef", "2.5", "3.5"): W "mid 2.5 3.5", R
  R = "-": R = Mid$("abcdef", "abc"): W "mid abc", R
  R = "-": R = Mid$("abcdef", "3000000000"): W "mid big", R
  R = "-": R = Mid$("abcdef", ""): W "mid empty", R
  R = "-": R = Mid$("abcdef", "0"): W "mid 0", R
  R = "-": R = Mid$("abcdef", "2", "-1"): W "mid len -1", R
  R = "-": R = Left$("abcdef", "2.5"): W "left 2.5", R
  R = "-": R = Left$("abcdef", "abc"): W "left abc", R
  R = "-": R = Left$("abcdef", "1e30"): W "left 1e30", R
  R = "-": R = Left$("abcdef", " 3 "): W "left sp3", R
  R = "-": R = Left$("abcdef", "&H3"): W "left &H3", R
  R = "-": R = Right$("abcdef", "3.5"): W "right 3.5", R
  R = "-": R = InStr("2.5", "abcabc", "b"): W "instr 2.5", R
  R = "-": R = InStr("3.5", "abcabc", "b"): W "instr 3.5", R
  R = "-": R = InStr("x", "abcabc", "b"): W "instr x", R
  R = "-": R = InStrRev("abcabc", "b", "5.5"): W "instrrev 5.5", R
  R = "-": R = Replace("aaaa", "a", "b", "2.5", "1.5"): W "replace 2.5 1.5", R
  R = "-": R = Chr$("65.5"): W "chr 65.5", R
  R = "-": R = Chr$("abc"): W "chr abc", R
  R = "-": R = Chr$("300"): W "chr 300", R
  R = "-": R = Chr$("3000000000"): W "chr big", R
  R = "-": R = ChrW$("66"): W "chrw 66", R
  R = "-": R = ChrW$("70000"): W "chrw 70000", R
  R = "-": R = Hex$("255.5"): W "hex 255.5", R
  R = "-": R = Hex$("3000000000"): W "hex big", R
  R = "-": R = Hex$("abc"): W "hex abc", R
  R = "-": R = Hex$("-1"): W "hex -1", R
  R = "-": R = Hex$("1e30"): W "hex 1e30", R
  R = "-": R = Oct$("8"): W "oct 8", R
  R = "-": R = Space$("2.5") & "|": W "space 2.5", R
  R = "-": R = String$("2.5", "x"): W "string 2.5", R
  S = "3"
  R = "-": R = Left$("abcdef", S): W "left S", R
  R = "-": R = Mid$("abcdef", S & "", Left$("21", 1)): W "mid made", R
End Sub
