Attribute VB_Name = "OwnLibrary"
' The check of std-lib's own projects, as the IDE does it: no false errors, for both systems, and a real one is found at its line.
' Run it in the repository's root (README.md).
Option Explicit
Private mGood As Long, mWrong As Long

Sub Main()
    Dim root As String, k As Long, part As Variant, linux As Boolean
    Console.Show
    root = IIf(Command$ <> "", Command$, "std-lib")
    For k = 0 To 1
        linux = (k = 1)
        Ask "UBECore, " & IIf(linux, "Linux", "Windows"), Checked(root & "/UBECore.ube", linux), ""
    Next
    Ask "WinLib", Checked(root & "/win-lib/WinLib.ube", True), ""
    Ask "LinLib", Checked(root & "/lin-lib/LinLib.ube", False), ""
    ' an error in a procedure of a module, of a class, and of a part for one system
    Fault root & "/UBECore.ube", root & "/Strings.bas", "Public Function StrReverse("
    Fault root & "/UBECore.ube", root & "/Collection.cls", "Public Sub Remove("
    Fault root & "/lin-lib/LinLib.ube", root & "/lin-lib/XEvents.bas", "Public Function Clock("
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Function Checked(ByVal Path As String, ByVal Linux As Boolean) As String
    Dim f As Compilation
    Path = Replace(Path, "/", PathSeparator())
    Checked = Analyse(Path, Linux, 4, f)
    If f Is Nothing Then Checked = Checked & "(nothing was read)"
End Function

' A line with a name that is not declared is put after the line that begins with Before.
Private Sub Fault(ByVal Project As String, ByVal File As String, ByVal Before As String)
    Dim w() As String, k As Long, s As String
    File = Replace(File, "/", PathSeparator())
    w = Split(Replace(SourceText(File), vbCrLf, vbLf), vbLf)
    For k = 0 To UBound(w)
        If Left$(w(k), Len(Before)) = Before Then Exit For
    Next
    If k > UBound(w) Then Ask File, Before & " is not there", "": Exit Sub
    w(k) = w(k) & vbLf & "    NoSuchName1 = 5"
    PutText File, Join(w, vbLf)
    s = Checked(Project, False)
    ForgetTexts
    Ask Before, IIf(InStr(s, "(" & k + 2 & "): error:") > 0 And InStr(s, "NoSuchName1") > 0, "found", "line " & k + 2 & " wanted: " & s), "found"
    Ask "again without it", Checked(Project, False), ""
End Sub

Private Sub Ask(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Left$(Got, 1500)
End Sub
