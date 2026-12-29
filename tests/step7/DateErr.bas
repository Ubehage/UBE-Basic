Attribute VB_Name = "DateErr"
Option Explicit
' Every procedure here has one error about dates.
Private Const K1 As Date = "1/2/2003"
Private Const K2 As Date = 2958466
Private Const K3 = #12/31/9999# + 1

Sub E1(): Dim d As Date: d = #2/30/2003#: End Sub
Sub E2(): Dim d As Date: d = #1/2#: End Sub
Sub E3(): Dim d As Date: d = #13/13/2003#: End Sub
Sub E4(): Dim d As Date: d = #25:00#: End Sub
Sub E5(): Dim d As Date: d = #13:00 PM#: End Sub
Sub E6(): Dim d As Date: d = #hello#: End Sub
Sub E7(): Dim d As Date: d = #1/2/0000#: End Sub
Sub E8(): Dim d As Date: d = K1: End Sub
Sub E9(): Dim d As Date: d = K2: End Sub
Sub E10(): Dim d As Date: d = K3: End Sub
Sub E11(): Dim d As Date, l As Long: ByLong d: End Sub
Sub ByLong(L As Long): End Sub
Sub E12(): Dim d As Date: Set d = Nothing: End Sub
Sub Main(): End Sub
