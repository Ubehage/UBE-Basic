Attribute VB_Name = "NameMain"
Option Explicit

' internal names of the library as variables and constants of the program
Private WindowNamed As Long
Private FaceOn As String
Private Const DataTaken As Long = 12

Sub Main()
    Console.Show
    Console.WriteLine "-- types"
    Dim s As Shape, v As LongLong, p As LongPtr, l As Label, d As Decimal, many() As LongLong
    s.Sides = 4: s.Name = "square"
    Console.WriteLine s.Sides & " " & s.Name
    v.Low = 1: v.High = 2
    ReDim many(1 To 3)
    many(2) = v
    Console.WriteLine many(2).High & " " & Len(v)
    p = NoPointer
    Console.WriteLine p & " " & LongPtr.NoPointer & " " & Len(p)
    l = lbCold
    Console.WriteLine l & " " & Label.lbWarm
    d.Digits = "3.5"
    Console.WriteLine d.Digits

    Console.WriteLine "-- classes and modules"
    Dim c As Collection, k As VBA.Collection, t As New TextBox
    Set c = New Collection
    c.Add 3: c.Add 4
    Set k = New VBA.Collection
    k.Add "x": k.Add "y"
    Console.WriteLine c.Count & ", " & k.Count & " " & k(2)
    Console.WriteLine TypeOf c Is Collection
    t.Text = 5
    Console.WriteLine t.Text + 1
    Strings.Total = 6
    Console.WriteLine Strings.Twice("ab") & Strings.Total & " " & VBA.Strings.Mid$("hello", 2, 3)

    Console.WriteLine "-- procedures"
    Console.WriteLine Left(3) & ", " & VBA.Left("hello", 2) & ", " & Replace("a-b-c", "-", "+")
    Dim a(1 To 9) As Long
    Console.WriteLine UBound("x") & ", " & VBA.UBound(a)
    Console.WriteLine VarPtr(6, 7) & " " & AtomicAdd("add") & " " & Round(8) & " " & VBA.Round(2.5)
    AtomicAdd "alone"
    vbRed = 21
    Console.WriteLine vbRed & " " & VBA.vbRed & " " & vbGreen
    Console.WriteLine vbCrLf & Len(VBA.vbCrLf)

    Console.WriteLine "-- words and inner names"
    Asm
    WindowNamed = 0: Asm
    Console.WriteLine AsmCalls()
    SyncLock "one"
    UseCallNew
    Dim job As Long
    job = 5
    CallNew job
    CallNew Double(job)
    Console.WriteLine "given " & CallNew(job)
    RaisePending
    MemCopy "two"
    Console.WriteLine MemLong(5) & " " & StrToDouble("text") & " " & CDbl("1.5") * 2
    WindowNamed = 1: FaceOn = "f"
    Console.WriteLine WindowNamed & FaceOn & DataTaken
    WithRealWords
End Sub

Private Function Double(ByVal X As Long) As Long
    Double = X * 2
End Function

' In a procedure that has the ends of the blocks, the words are UBE's.
Private Sub WithRealWords()
    Dim o As New VBA.Collection, n As Long, After As Long
    SyncLock o
        n = 1
    End SyncLock
    Asm
        mov n, 77
    End Asm
    After = n + 1
    Console.WriteLine "block " & n & " " & After
End Sub
