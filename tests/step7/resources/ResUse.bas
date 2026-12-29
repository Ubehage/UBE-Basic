Attribute VB_Name = "ResUse"
' Resources (vb6-lang/24-app-and-globals.md "Resources"): what LoadResString, LoadResData and LoadResPicture give of ResUse.res
' (made by make-res.pl), into results.txt. The same source in VB6 and UBE; it shows the pictures for five seconds.
' expected.txt is for a user with Danish as language. On Linux: LC_ALL=da_DK.UTF-8.
Option Explicit

Private File As Integer

Public Sub Report(ByVal Text As String)
    Print #File, Text
End Sub

' A text with everything outside 32 to 126 as its number, cut at 80.
Private Function Shown(ByVal Text As String) As String
    Dim i As Long, c As Long
    For i = 1 To Len(Text)
        If i > 80 Then Shown = Shown & "...": Exit For
        c = AscW(Mid$(Text, i, 1)) And &HFFFF&
        If c < 32 Or c > 126 Then Shown = Shown & "[" & Hex$(c) & "]" Else Shown = Shown & Chr$(c)
    Next
    Shown = """" & Shown & """ (" & Len(Text) & ")"
End Function

Private Function Failed() As String
    Failed = "error " & Err.Number & " " & Err.Source & ": " & Err.Description
End Function

Private Sub Str(ByVal Id As Variant)
    Dim s As String, how As String
    how = "LoadResString(" & Named(Id) & ") "
    On Error GoTo bad
    s = LoadResString(Id)
    Report how & Shown(s)
    Exit Sub
bad:
    Report how & Failed()
End Sub

Private Function Named(ByVal V As Variant) As String
    If VarType(V) = vbString Then
        Named = """" & V & """"
    ElseIf IsNull(V) Then
        Named = "Null"
    ElseIf IsEmpty(V) Then
        Named = "Empty"
    Else
        Named = CStr(V)
    End If
End Function

Private Sub Data(ByVal Id As Variant, ByVal Kind As Variant)
    Dim v As Variant, how As String, b() As Byte, i As Long, s As String
    how = "LoadResData(" & Named(Id) & ", " & Named(Kind) & ") "
    On Error GoTo bad
    v = LoadResData(Id, Kind)
    If VarType(v) = vbArray + vbByte Then
        b = v
        s = LBound(b) & " To " & UBound(b) & ":"
        For i = LBound(b) To UBound(b)
            If i = 12 Then s = s & "...": Exit For
            s = s & " " & Hex$(b(i))
        Next
        Report how & TypeName(v) & " " & s
    Else
        Report how & TypeName(v) & " " & Shown(CStr(v))
    End If
    Exit Sub
bad:
    Report how & Failed()
End Sub

Private Sub Pic(ByVal F As ResForm, ByVal Id As Variant, ByVal Kind As Integer)
    Dim p As StdPicture, how As String
    how = "LoadResPicture(" & Named(Id) & ", " & Kind & ") "
    On Error GoTo bad
    Set p = LoadResPicture(Id, Kind)
    Report how & TypeName(p) & " type " & p.Type & ", " & p.Width & " x " & p.Height & ", handle " & (p.Handle <> 0) & F.PutOne(p)
    Exit Sub
bad:
    Report how & Failed()
End Sub

Sub Main()
    Dim i As Variant, f As ResForm
    File = FreeFile
    Open App.Path & "\results.txt" For Output As #File
    For Each i In Array(101, 102, 103, 104, 200, 201, 202, 203, 204, 208, 224, 240, 0, 1, 2, 65535, -1, -2, 70000, -40000, 999, "101", "#101", "abc", 101.5, 102.5, Empty, Null, True)
        Str i
    Next
    For Each i In Array(1, 2, 3, "1", "#1", "NOTES", "notes", "#NOTES", 40000, "#40000", -25536, 70000, "", 1.5, Empty, Null, True, "#99999", "# 1")
        Data i, 10
    Next
    Data "NOTES", "10"
    Data "NOTES", "#10"
    For Each i In Array("MYDATA", "mydata", "MyData", 256, "#256", "256", 0, -1, 70000, "", Empty, Null, 10.4, True)
        Data 1, i
    Next
    Data "NAMED", "MYDATA"
    Data "named", "mydata"
    Data 5, "MYDATA"
    Data "ABC", 5000
    For i = 1 To 25
        If i <> 16 Then Data 1, i
    Next
    Data 101, 2
    Data 40, 3
    Data 201, 3
    Data 201, 14
    Data 201, 12
    Data 48, 1
    Data 301, 1
    Data 301, 12
    Data 7, 6
    Data 101, 6
    Data 1, 6
    Data "PHOTO", 2
    For Each i In Array("#101", "101", "abc", "", 70000, -1, 999, Empty, Null, 101.5, "# 101", "#101x", "#65637")
        Data i, 6
    Next
    Data 101, "#6"
    Data 101, 65542
    For Each i In Array("#1x", "#+1", "#-1", " #1", "#&H1", "#", "#0", "#65537", "#1.5")
        Data i, 10
    Next
    Set f = New ResForm
    f.Show
    For i = 101 To 110
        Pic f, i, vbResBitmap
    Next
    Pic f, "PHOTO", vbResBitmap
    Pic f, "photo", vbResBitmap
    Pic f, "#101", vbResBitmap
    Pic f, "101", vbResBitmap
    Pic f, 101.4, vbResBitmap
    Pic f, 112, vbResBitmap
    Pic f, 201, vbResBitmap
    Pic f, 0, vbResBitmap
    Pic f, -1, vbResBitmap
    Pic f, 70000, vbResBitmap
    Pic f, "", vbResBitmap
    Pic f, Empty, vbResBitmap
    Pic f, Null, vbResBitmap
    For i = 201 To 205
        Pic f, i, vbResIcon
    Next
    Pic f, "APPICON", vbResIcon
    Pic f, 40, vbResIcon
    Pic f, 1, vbResIcon
    Pic f, 301, vbResIcon
    Pic f, 301, vbResCursor
    Pic f, 302, vbResCursor
    Pic f, "HAND", vbResCursor
    Pic f, 201, vbResCursor
    Pic f, 1, vbResCursor
    Pic f, 101, 3
    Pic f, 101, -1
    Pic f, 101, 100
    f.Finish
End Sub

Public Sub Done()
    Report "end"
    Close #File
End Sub
