Attribute VB_Name = "Module1"
Option Explicit

Private Const Custom As Long = vbObjectError + 513
Private Const Line As String = "a" & vbNewLine & "b"

Private Function Codes(ByVal Text As String) As String
  Dim I As Long
  Codes = CStr(Len(Text)) & ":"
  For I = 1 To Len(Text)
    Codes = Codes & " " & CStr(AscW(Mid$(Text, I, 1)))
  Next I
End Function

Private Sub RaiseCustom()
  Err.Raise vbObjectError + 1000
End Sub

Sub Main()
  Dim S As String
  Dim V As Variant
  On Error Resume Next
  Console.Show
  Console.WriteLine "vbNewLine " & Codes(vbNewLine)
  Console.WriteLine "vbBack " & Codes(vbBack)
  Console.WriteLine "vbFormFeed " & Codes(vbFormFeed)
  Console.WriteLine "vbVerticalTab " & Codes(vbVerticalTab)
  Console.WriteLine "vbNullString " & Codes(vbNullString)
  Console.WriteLine "vbObjectError " & CStr(vbObjectError)
  Console.WriteLine "Custom " & CStr(Custom)
  Console.WriteLine "Line " & Codes(Line)
  Console.WriteLine "StrPtr " & CStr(StrPtr(vbNullString) = 0)
  S = vbNullString
  Console.WriteLine "S empty " & CStr(S = "") & " " & CStr(Len(S))
  Console.WriteLine "equal " & CStr(vbNullString = "")
  V = vbNullString
  Console.WriteLine "V " & CStr(VarType(V)) & " " & CStr(Len(V))
  V = vbObjectError
  Console.WriteLine "V " & CStr(VarType(V))
  V = vbNewLine
  Console.WriteLine "V " & CStr(VarType(V))
  Err.Clear
  RaiseCustom
  Console.WriteLine "Err " & CStr(Err.Number)
  Select Case 12
    Case AscW(vbFormFeed)
      Console.WriteLine "Select formfeed"
  End Select
  Console.WriteLine "Hex " & Hex$(vbObjectError)
End Sub
