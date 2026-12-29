Attribute VB_Name = "Module1"
' CBool, CByte and CVar (0.0.138) as VB6, measured 2026-12-13: numbers, Booleans, text, Variants, Null and
' Empty, ranges and rounding. VB6's output but for the owner's choices: " TRUE " is True (spaces allowed) and
' the point ("2.5" is 2, CVar(1.5) is "1.5"; VB6 on a Danish PC: 25 and "1,5").
Option Explicit

Sub Main()
  Dim R As String
  Dim VE As Variant
  Dim VN As Variant
  Dim VS As Variant
  Dim VI As Variant
  Dim VD As Variant
  Dim VT As Variant
  Dim L300 As Long
  Dim V As Variant
  VN = Null
  VS = "200"
  VI = 7
  VD = 2.5
  VT = True
  L300 = 300
  Console.Show
  On Error Resume Next
  Err.Clear
  R = "-"
  R = CBool(0)
  Console.WriteLine "CBool(0) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(1)
  Console.WriteLine "CBool(1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(-1)
  Console.WriteLine "CBool(-1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(0.4)
  Console.WriteLine "CBool(0.4) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(0.0001@)
  Console.WriteLine "CBool(0.0001@) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(True)
  Console.WriteLine "CBool(True) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("True")
  Console.WriteLine "CBool(""True"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("false")
  Console.WriteLine "CBool(""false"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(" TRUE ")
  Console.WriteLine "CBool("" TRUE "") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("1")
  Console.WriteLine "CBool(""1"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("0")
  Console.WriteLine "CBool(""0"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("-0")
  Console.WriteLine "CBool(""-0"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("2.5")
  Console.WriteLine "CBool(""2.5"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("&H0")
  Console.WriteLine "CBool(""&H0"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("&H10")
  Console.WriteLine "CBool(""&H10"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("1e3")
  Console.WriteLine "CBool(""1e3"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("yes")
  Console.WriteLine "CBool(""yes"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool("")
  Console.WriteLine "CBool("""") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VE)
  Console.WriteLine "CBool(VE) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VN)
  Console.WriteLine "CBool(VN) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VS)
  Console.WriteLine "CBool(VS) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VI)
  Console.WriteLine "CBool(VI) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VD)
  Console.WriteLine "CBool(VD) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(VT)
  Console.WriteLine "CBool(VT) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CBool(#1/1/2000#)
  Console.WriteLine "CBool(#1/1/2000#) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(0)
  Console.WriteLine "CByte(0) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(255)
  Console.WriteLine "CByte(255) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(256)
  Console.WriteLine "CByte(256) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(-1)
  Console.WriteLine "CByte(-1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(2.5)
  Console.WriteLine "CByte(2.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(3.5)
  Console.WriteLine "CByte(3.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(-0.5)
  Console.WriteLine "CByte(-0.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(-0.6)
  Console.WriteLine "CByte(-0.6) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(255.4)
  Console.WriteLine "CByte(255.4) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(255.5)
  Console.WriteLine "CByte(255.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(True)
  Console.WriteLine "CByte(True) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(False)
  Console.WriteLine "CByte(False) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("12")
  Console.WriteLine "CByte(""12"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(" 7 ")
  Console.WriteLine "CByte("" 7 "") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("2.5")
  Console.WriteLine "CByte(""2.5"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("&HFF")
  Console.WriteLine "CByte(""&HFF"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("&H100")
  Console.WriteLine "CByte(""&H100"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("&HFFFF")
  Console.WriteLine "CByte(""&HFFFF"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("x")
  Console.WriteLine "CByte(""x"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("")
  Console.WriteLine "CByte("""") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte("True")
  Console.WriteLine "CByte(""True"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VE)
  Console.WriteLine "CByte(VE) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VN)
  Console.WriteLine "CByte(VN) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VS)
  Console.WriteLine "CByte(VS) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VI)
  Console.WriteLine "CByte(VI) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VD)
  Console.WriteLine "CByte(VD) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(VT)
  Console.WriteLine "CByte(VT) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(1.5@)
  Console.WriteLine "CByte(1.5@) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CByte(L300)
  Console.WriteLine "CByte(L300) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar(VN)
  Console.WriteLine "CVar(VN) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar(VE)
  Console.WriteLine "CVar(VE) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar(1)
  Console.WriteLine "CVar(1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar("a")
  Console.WriteLine "CVar(""a"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar(1.5)
  Console.WriteLine "CVar(1.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CVar(True)
  Console.WriteLine "CVar(True) " & R & " " & Err.Number
  Console.WriteLine VarType(CBool(1)) & " " & VarType(CByte(1)) & " " & VarType(CVar(1)) & " " & VarType(CVar(1&)) & " " & VarType(CVar(CByte(1))) & " " & VarType(CVar("a")) & " " & VarType(CVar(1.5)) & " " & VarType(CVar(True)) & " " & VarType(CVar(VN)) & " " & VarType(CVar(VE))
  Err.Clear
  V = 1
  V = CVar(VN)
  Console.WriteLine "V=CVar(Null) " & VarType(V) & " " & Err.Number
End Sub
