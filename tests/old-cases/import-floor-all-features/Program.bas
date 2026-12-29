'A windowed program that pulls in as much of the library and the start-up code as one program can (callbacks on the
'main thread and on a thread of its own, files, Variants, Decimals, dates, text, Peek and Poke with a fault caught,
'errors, colour), and ends with an error that leaves Main (the way to the error box, which a windowed program opens
'when it has no standard error). Its output is the same in every language, and on Linux the same apart from line ends
'(output-linux.txt: LF, and the file it writes 2 bytes shorter).
Option Explicit

Private Declare Function EnumWindows Lib "user32" (ByVal F As LongPtr, ByVal P As LongPtr) As Long
Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Private Windows As Long
Private ThreadText As String

'Counts the windows EnumWindows gives (a callback on the main thread).
Public Function CountWindow(ByVal H As LongPtr, ByVal P As LongPtr) As Long
  Windows = (Windows + 1)
  CountWindow = 1
End Function

'A thread's procedure (a callback on a thread of its own): a Variant, text and a run-time error caught there.
Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim V As Variant
  Dim L As Long
  V = "thread " & CStr(Param)
  On Error Resume Next
  L = CLng("x")
  ThreadText = V & " " & Format(DateSerial(2026, 12, 25), "yyyy-mm-dd") & " error " & CStr(Err.Number)
  Worker = 0
End Function

Sub Main()
  Dim F As Integer
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Dim D As Variant
  Dim L As Long
  Dim T As LongPtr
  Dim Parts() As String
  Dim Big() As Long
  Console.Show
  Console.WriteLine "start"
  Call EnumWindows(AddressOf CountWindow, 0)
  Console.WriteLine "callbacks on the main thread " & CStr(Windows > 0)
  T = CreateThread(0, 0, AddressOf Worker, 7, 0, 0)
  Call WaitForSingleObject(T, 10000)
  Call CloseHandle(T)
  Console.WriteLine ThreadText
  F = FreeFile
  Open "all-test.txt" For Output As #F
  Print #F, "line one"
  Print #F, "line two"
  Close #F
  F = FreeFile
  Open "all-test.txt" For Input As #F
  Line Input #F, S
  Console.WriteLine "file " & S & " " & CStr(LOF(F))
  Close #F
  V = 3
  W = "4"
  Console.WriteLine "variant " & CStr(V * W) & " " & TypeName(V * W)
  D = CDec("12345678901234567890")
  Console.WriteLine "decimal " & CStr(D * 2)
  Console.WriteLine "date " & Format(DateSerial(2026, 12, 25), "yyyy-mm-dd") & " " & CStr(Year(Now) > 2000)
  Parts = Split("a,b,c", ",")
  Console.WriteLine "split " & CStr(UBound(Parts)) & " " & Join(Parts, "+") & " " & CStr(StrComp("abc", "ABC", vbTextCompare)) & " " & Replace("hello", "l", "L")
  Console.WriteLine "math " & CStr(Sqr(16)) & " " & CStr(Round(2.5)) & " " & Hex$(255) & " " & CStr(Len(Environ$("PATH")) > 0)
  ReDim Big(9)
  Big(9) = 5
  ReDim Preserve Big(999999)
  Console.WriteLine "array " & CStr(Big(9)) & " " & CStr(UBound(Big))
  L = 5
  PokeLong VarPtr(L), 9
  Console.WriteLine "peek " & CStr(PeekLong(VarPtr(L)))
  On Error Resume Next
  L = PeekLong(8)
  Console.WriteLine "peek at 8: error " & CStr(Err.Number)
  Err.Clear
  Err.Raise 11
  Console.WriteLine "error " & CStr(Err.Number)
  On Error GoTo 0
  Console.Color 10
  Console.WriteLine "colour"
  Console.Color 7
  Console.WriteLine "end"
  S = Mid$("abc", 0, 1)
End Sub
