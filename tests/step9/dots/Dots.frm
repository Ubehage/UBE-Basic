VERSION 5.00
Begin VB.Form Dots 
   Caption         =   "Dots"
   ClientHeight    =   2400
   ClientWidth     =   4800
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   Begin VB.DirListBox Dir1 
      Height          =   1890
      Left            =   120
      Top             =   120
      Width           =   2175
   End
   Begin VB.FileListBox File1 
      Height          =   1845
      Left            =   2400
      Top             =   120
      Width           =   2175
   End
End
Attribute VB_Name = "Dots"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' "." and ".." in paths: the same on every system. Makes the folders dots1/two/three beside the program and writes dots.txt.
Private Root As String

Private Sub Say(ByVal What As String, ByVal Path As String)
    Print #1, What; ": "; Replace(Replace(Path, Root, "<root>"), "\", "/")
End Sub

Private Sub Form_Load()
    Dim f As Integer
    Root = App.Path
    ChDrive Root: ChDir Root
    Open "dots.txt" For Output As #1
    On Error Resume Next
    MkDir "dots1": MkDir "dots1/two": MkDir "dots1/two/three"
    On Error GoTo Wrong
    f = FreeFile
    Open "dots1/two/../here.txt" For Output As #f: Print #f, "x": Close #f
    Say "file made through ..", Dir$("dots1/here.txt")
    Say "a name that is not there, and ..", Dir$("dots1/nothing/../here.txt")
    Dir1.Path = "dots1/two": Say "two", Dir1.Path
    Say "in it", Dir1.List(0)
    Dir1.Path = "..": Say "..", Dir1.Path
    Say "in it", Dir1.List(0)
    Say "above it", Dir1.List(-2)
    Dir1.Path = "two/./three": Say "two/./three", Dir1.Path
    Dir1.Path = "../..": Say "../..", Dir1.Path
    Dir1.Path = Root & "/dots1//two/three/../": Say "// and / at the end", Dir1.Path
    File1.Path = "dots1/two/..": Say "file list", File1.Path & " " & File1.List(0)
    ChDir "dots1/two/three": ChDir "..": Say "ChDir ..", CurDir$
    ChDir "./../..": Say "ChDir ./../..", CurDir$
    Name "dots1/two/../here.txt" As "dots1/./there.txt"
    Say "renamed", Dir$("dots1/*.txt")
    Kill "dots1/two/three/../../there.txt"
    Say "killed", Dir$("dots1/*.txt")
    Dir1.Path = "/": Dir1.Path = "..": Say "above the root", Mid$(Dir1.Path, InStr(Replace(Dir1.Path, "\", "/"), "/"))
    RmDir "dots1/two/three/../three": RmDir "dots1/two": RmDir "dots1/."
    Say "removed", Dir$("dots1", vbDirectory)
    Print #1, "end"
    Close
    End
Wrong:
    Print #1, "error"; Err.Number; Err.Description
    Resume Next
End Sub
