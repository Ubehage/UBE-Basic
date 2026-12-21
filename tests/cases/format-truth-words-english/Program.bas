Attribute VB_Name = "Program"
'Measures which Boolean words a program gets: Format's named formats, CStr/Str/& of a Boolean, Print # of a
'Boolean, and reading words back (CBool, stores, conditions, comparisons).
Option Explicit

Private Sub Show(ByVal Label As String, ByVal Text As String)
  Console.WriteLine Label & " [" & Text & "] " & CStr(Err.Number)
  Err.Clear
End Sub

Public Sub Main()
  Dim S As String
  Dim B As Boolean
  Dim V As Variant
  Dim L As String
  Dim N As Long

  On Error Resume Next
  Console.Show
  S = "-": S = Format(True, "Yes/No"): Show "Format(True, Yes/No)", S
  S = "-": S = Format(False, "Yes/No"): Show "Format(False, Yes/No)", S
  S = "-": S = Format(True, "True/False"): Show "Format(True, True/False)", S
  S = "-": S = Format(False, "True/False"): Show "Format(False, True/False)", S
  S = "-": S = Format(True, "On/Off"): Show "Format(True, On/Off)", S
  S = "-": S = Format(False, "On/Off"): Show "Format(False, On/Off)", S
  S = "-": S = Format$(5, "yes/no"): Show "Format$(5, yes/no)", S
  S = "-": S = Format$(0, "ON/OFF"): Show "Format$(0, ON/OFF)", S
  S = "-": S = Format(True): Show "Format(True)", S
  S = "-": S = Format(False, ""): Show "Format(False, empty)", S
  S = "-": S = CStr(True): Show "CStr(True)", S
  S = "-": S = Str(False): Show "Str(False)", S
  S = "-": S = "x" & True: Show "x & True", S
  V = True
  S = "-": S = V: Show "S = Variant True", S
  S = "-": S = CStr(V): Show "CStr(Variant True)", S
  S = "-": S = V & "": Show "Variant True & empty", S
  N = FreeFile
  Open "probe-file.txt" For Output As #N
  Print #N, True; False
  Close #N
  Open "probe-file.txt" For Input As #N
  L = "-"
  Line Input #N, L
  Close #N
  Show "Print # True; False", L
  B = False: B = CBool("Ja"): Show "CBool(Ja)", CStr(B)
  B = False: B = CBool("Sand"): Show "CBool(Sand)", CStr(B)
  B = True: B = CBool("Falsk"): Show "CBool(Falsk)", CStr(B)
  B = False: B = CBool("Yes"): Show "CBool(Yes)", CStr(B)
  B = False: B = CBool("On"): Show "CBool(On)", CStr(B)
  B = False: B = CBool("Til"): Show "CBool(Til)", CStr(B)
  B = False: B = CBool("True"): Show "CBool(True)", CStr(B)
  B = False: S = "Sand": B = S: Show "B = String Sand", CStr(B)
  B = False: V = "Sand": B = V: Show "B = Variant Sand", CStr(B)
  V = True
  S = "-": If V = "Sand" Then S = "match" Else S = "no match"
  Show "Variant True = Sand", S
  S = "-": If V = "True" Then S = "match" Else S = "no match"
  Show "Variant True = True", S
  S = "-": S = CStr(Val("Sand")): Show "Val(Sand)", S
End Sub
