Attribute VB_Name = "ToolMain"
' What the IDE asks the compiler about the project's copies of procedures of the library (compiler/LibraryCopies.bas), from a command line:
'   CopyTool needs <library file> <module> <kind> <name>           what the procedure needs of its file
'   CopyTool make <library file> <module> <kind> <name> <copy>     puts it into the copy file, which is made when it is not there
'   CopyTool compare <library file> <copy>                         the copy beside the library's file
'   CopyTool keep <library file> <kind> <name> <copy>              the copy stays although the library's is another now
Option Explicit

Sub Main()
    Dim w() As String, lib As String, copy As String
    w = Split(Command$, " ")
    Console.Show
    If UBound(w) < 2 Then Console.WriteLine "what?": Exit Sub
    lib = TextOf(w(1))
    Select Case w(0)
    Case "needs"
        If CopyRefusal(w(2), w(4)) <> "" Then Console.WriteLine CopyRefusal(w(2), w(4)): Exit Sub
        Console.WriteText CopyNeeds(lib, w(2), w(4), w(3))
    Case "make"
        If CopyRefusal(w(2), w(4)) <> "" Then Console.WriteLine CopyRefusal(w(2), w(4)): Exit Sub
        If Dir$(w(5)) <> "" Then copy = TextOf(w(5))
        PutTo w(5), CopyFileText(lib, copy, Mid$(w(1), InStrRev(Replace(w(1), "\", "/"), "/") + 1), w(2), w(4), w(3))
    Case "compare"
        Console.WriteText CompareCopy(lib, TextOf(w(2)))
    Case "keep"
        PutTo w(4), KeepCopy(lib, TextOf(w(4)), w(3), w(2))
    End Select
End Sub

Private Function TextOf(ByVal Path As String) As String
    Dim f As Long, b() As Byte
    f = FreeFile
    Open Path For Binary Access Read As #f
    If LOF(f) > 0 Then
        ReDim b(0 To LOF(f) - 1)
        Get #f, , b
        TextOf = StrConv(b, vbUnicode)
    End If
    Close #f
End Function

Private Sub PutTo(ByVal Path As String, ByVal Text As String)
    Dim f As Long
    f = FreeFile
    Open Path For Output As #f
    Print #f, Text;
    Close #f
End Sub
