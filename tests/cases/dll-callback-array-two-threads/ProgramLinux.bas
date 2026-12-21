Attribute VB_Name = "Program"
Option Explicit

'Two threads at once give the same String array A, and the same record B with a String array, to DLL calls that call
'back on the same thread, while each call copies the arrays' Strings for its DLL; each callback assigns its thread's own
'String. 400000 rounds each: every result right, and afterwards A and B.Items are unlocked again (ReDim and Erase
'work): the lock counts are atomic (0.0.288).

Private Type Box
  N As Long
  S As String
  Items() As String
End Type

Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallB Lib "libc.so.6" Alias "bsearch" (B As Box, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private Rounds(1 To 2) As Long
Private A() As String
Private B As Box
Private SideA(1 To 2) As String
Private SideB(1 To 2) As String

'bsearch gives the thread's number as the element's address (Base).
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Act CLng(Element), Rounds(CLng(Element))
  Proc = 1
End Function

'Called back on thread Which while a DLL call holds A or B: assigns that thread's own String (not in A or B: the other
'thread's call copies every element of A and B meanwhile, and a String one thread assigns while another reads it is a
'race of the program's own).
Sub Act(ByVal Which As Long, ByVal Turn As Long)
  If ((Turn Mod 2) = 0) Then
    SideA(Which) = String$(((Turn Mod 7) + 1), "a")
  Else
    SideB(Which) = String$(((Turn Mod 7) + 1), "b")
  End If
End Sub

'400000 rounds on thread Which: its exit code counts the rounds whose result was wrong.
Function Pair(ByVal Which As LongPtr) As LongPtr
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 400000
    Rounds(Which) = I
    If ((I Mod 2) = 0) Then
      Call CallA(A, Which, 1, 8, AddressOf Proc)
      If (SideA(Which) <> String$(((I Mod 7) + 1), "a")) Then Bad = (Bad + 1)
    Else
      Call CallB(B, Which, 1, 8, AddressOf Proc)
      If (SideB(Which) <> String$(((I Mod 7) + 1), "b")) Then Bad = (Bad + 1)
    End If
  Next I
  Pair = Bad
End Function

Function Bound(Items() As String) As String
  On Error Resume Next
  Bound = "none"
  Bound = CStr(UBound(Items))
End Function

Sub Main()
  Dim T As String
  Dim I As Long
  Dim H1 As LongPtr
  Dim H2 As LongPtr
  Dim C1 As LongPtr
  Dim C2 As LongPtr
  Console.Show
  ReDim A(0 To 2)
  ReDim B.Items(0 To 2)
  Call pthread_create(H1, 0, AddressOf Pair, 1)
  Call pthread_create(H2, 0, AddressOf Pair, 2)
  C1 = 99
  C2 = 99
  Console.WriteLine "wait " & CStr(pthread_join(H1, C1)) & " " & CStr(pthread_join(H2, C2))
  Console.WriteLine "at once wrong " & CStr(C1) & " " & CStr(C2) & " [" & SideA(1) & "] [" & SideB(2) & "]"
  ReDim A(0 To 5)
  ReDim B.Items(0 To 6)
  Console.WriteLine "unlocked " & Bound(A) & " " & Bound(B.Items)
  Erase A
  Console.WriteLine "erased " & Bound(A)
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "end"
End Sub
