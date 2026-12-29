Attribute VB_Name = "CaseTable"
Option Explicit
' Every mapping UCase and LCase make, over all UTF-16 units and supplementary code points, to compare
' with the Windows measurement (tests/step3/CaseTable.txt, from vb6-lang/measure/m34-casetables).

Function CodeOf(ByVal S As String) As Long
    Dim h As Long, l As Long
    h = AscW(S)
    If Len(S) = 2 Then
        l = AscW(Mid$(S, 2, 1))
        CodeOf = &H10000 + (h - &HD800&) * 1024 + (l - &HDC00&)
    Else
        CodeOf = h
    End If
End Function

Sub Main(): Console.Show
    Dim u As Long, s As String, r As String
    For u = 0 To 65535
        s = ChrW(u)
        r = UCase$(s)
        If r <> s Then Console.WriteLine "U " & u & " " & CodeOf(r)
        r = LCase$(s)
        If r <> s Then Console.WriteLine "L " & u & " " & CodeOf(r)
    Next
    For u = &H10000 To &H10FFFF
        s = ChrW(u)
        r = UCase$(s)
        If r <> s Then Console.WriteLine "U " & u & " " & CodeOf(r)
        r = LCase$(s)
        If r <> s Then Console.WriteLine "L " & u & " " & CodeOf(r)
    Next
End Sub
