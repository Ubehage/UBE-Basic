Attribute VB_Name = "Shared"
' What the class and Program.bas share: a constant for a default and Describe.
Option Explicit
Public Const SHARED_DEFAULT As String = "shared"

' Tells what a Variant holds: its TypeName, VarType, IsMissing and its value (Dates as their number).
Public Function Describe(V As Variant) As String
  Dim T As String
  On Error Resume Next
  If (VarType(V) = vbDate) Then T = "d" & CStr(CDbl(V)) Else T = CStr(V)
  If (Err.Number <> 0) Then T = "err " & Err.Number
  Describe = TypeName(V) & " " & VarType(V) & " " & IsMissing(V) & " [" & T & "]"
End Function
