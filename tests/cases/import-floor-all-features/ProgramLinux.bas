'Linux's form: the same program, with qsort calling back on the main thread and pthread_create making the thread of
'its own; the same output apart from line ends (output-linux.txt: LF, and the file it writes 2 bytes shorter, as
'its lines end in LF).
Option Explicit

Private Declare Sub qsort Lib "libc.so.6" (ByRef Items As Long, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal Result As LongPtr) As Long

Private Windows As Long
Private ThreadText As String

'Compares two Longs for qsort, and counts the calls (a callback on the main thread).
Public Function Compare(ByVal A As LongPtr, ByVal B As LongPtr) As Long
  Windows = (Windows + 1)
  Compare = Sgn(PeekLong(A) - PeekLong(B))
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
  Dim Items(2) As Long
  Console.Show
  Console.WriteLine "start"
  Items(0) = 3
  Items(1) = 1
  Items(2) = 2
  Call qsort(Items(0), 3, 4, AddressOf Compare)
  Console.WriteLine "callbacks on the main thread " & CStr((Windows > 0) And (Items(0) = 1) And (Items(2) = 3))
  If (pthread_create(T, 0, AddressOf Worker, 7) = 0) Then Call pthread_join(T, 0)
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
