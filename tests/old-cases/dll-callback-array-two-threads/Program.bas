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

Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallB Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, B As Box, ByVal W As LongPtr) As LongPtr
Private Declare Function CreateThread Lib "kernel32" (ByVal Attributes As LongPtr, ByVal Size As LongPtr, ByVal Start As LongPtr, ByVal Parameter As LongPtr, ByVal Flags As Long, ByVal Id As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal Handle As LongPtr, Code As Long) As Long

Private Rounds(1 To 2) As Long
Private A() As String
Private B As Box
Private SideA(1 To 2) As String
Private SideB(1 To 2) As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Act Message, Rounds(Message)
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
Function Pair(ByVal Which As LongPtr) As Long
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 400000
    Rounds(Which) = I
    If ((I Mod 2) = 0) Then
      Call CallA(AddressOf Proc, 0, CLng(Which), A, 0)
      If (SideA(Which) <> String$(((I Mod 7) + 1), "a")) Then Bad = (Bad + 1)
    Else
      Call CallB(AddressOf Proc, 0, CLng(Which), B, 0)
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
  Dim C1 As Long
  Dim C2 As Long
  Console.Show
  ReDim A(0 To 2)
  ReDim B.Items(0 To 2)
  H1 = CreateThread(0, 0, AddressOf Pair, 1, 0, 0)
  H2 = CreateThread(0, 0, AddressOf Pair, 2, 0, 0)
  Console.WriteLine "wait " & CStr(WaitForSingleObject(H1, 30000)) & " " & CStr(WaitForSingleObject(H2, 30000))
  C1 = 99
  C2 = 99
  Call GetExitCodeThread(H1, C1)
  Call GetExitCodeThread(H2, C2)
  Call CloseHandle(H1)
  Call CloseHandle(H2)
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
