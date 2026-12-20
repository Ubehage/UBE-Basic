Attribute VB_Name = "Module1"
Option Explicit

'Shows a ByRef Long and writes into it.
Sub SLng(N As Long)
  Console.WriteLine "lng " & CStr(N)
  N = 77
End Sub

'Adds 1 to a ByRef Long.
Sub Inc(N As Long)
  N = N + 1
End Sub

'An object's field from outside goes as a copy, converted for a parameter of another type: a Variant field as a
'String field does; the callee's writes do not reach the field.
Sub Main()
  Dim C As New Class1
  Console.Show
  C.VFld = "5": C.SFld = "6": C.LFld = 10
  SLng C.VFld
  Console.WriteLine "VFld " & C.VFld
  SLng C.SFld
  Console.WriteLine "SFld " & C.SFld
  Inc C.LFld
  Console.WriteLine "LFld " & CStr(C.LFld)
  C.Inside
End Sub
