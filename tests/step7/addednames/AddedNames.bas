Attribute VB_Name = "AddedNames"
Option Explicit
Option Console
' Variables, constants and members of an Enum may have the names of functions that UBE added to VB6's: the program's is the nearest. The
' function is reached by its module, or where only it can be meant.

Private LastError As String
Private Const ChrA As Long = 65
Private Enum Kinds
    CLngLng = 7
End Enum
Private Type Item
    AscA As Long
End Type

Sub Main()
    Dim AscA As Long, i As Item, AtomicAdd As Long, CLngPtr As Variant
    Console.Show
    LastError = "mine"
    Console.WriteLine LastError & " " & Len(LastError)
    On Error Resume Next
    Err.Raise 5
    Console.WriteLine Information.LastError().Number & " " & Information.LastError.Number & " " & VBA.LastError.Number
    On Error GoTo 0
    AscA = 3
    AscA = AscA + 1
    i.AscA = 9
    Console.WriteLine AscA & " " & i.AscA & " " & AscA("A") & " " & Strings.AscA("B") & " " & VBA.AscA("C")
    Console.WriteLine ChrA & " " & Strings.ChrA(66) & " " & VBA.ChrA(67)
    Console.WriteLine CLngLng & " " & Conversion.CLngLng("12") & " " & TypeName(VBA.CLngLng("13"))
    CLngPtr = 5
    Console.WriteLine CLngPtr & " " & TypeName(CLngPtr) & " " & TypeName(Conversion.CLngPtr(5))
    AtomicAdd = 2
    Console.WriteLine AtomicAdd & " " & Other()
    LastErrorOf "a parameter"
    Dim CLng128(1 To 2) As Long
    CLng128(2) = 8
    Console.WriteLine CLng128(2) & " " & Conversion.CLng128(5)
End Sub

Private Function Other() As Long
    Dim n As Long
    n = 4
    AtomicAdd n, 3
    Other = n
End Function

Private Sub LastErrorOf(ByVal LastError As String)
    Console.WriteLine LastError
End Sub
