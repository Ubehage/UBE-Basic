Attribute VB_Name = "Module1"
Option Explicit
Private Type R
  X As Integer
End Type
Const F! = 2
Const N% = 5
Const S$ = "s"
Const L& = 70000
Const D# = 3
Const H@ = 4
Const G As Single = 6
Dim A%
Dim B As Long
Dim C@, E!, Q#, W$
Dim Arr%(3)
Dim T As R
Dim M As Integer

Function Fs$()
  Fs$ = "x": Fs = Fs & "y"
End Function

Function Gi%()
  Gi% = 3
End Function

Sub ShowIt(P$, ByVal K&)
  Console.WriteLine P$ & P & " " & TypeName(P) & " " & CStr(K& + K) & " " & TypeName(K)
End Sub

Sub Main()
  Dim X$
  Console.Show
  A% = 5: A = A + 1
  B& = 7
  C@ = 1: E! = 2: Q# = 3: W$ = "w"
  Arr%(1) = 2: Arr(2) = 3
  T.X% = 4
  X = "a"
  Console.WriteLine CStr(A%) & " " & CStr(A) & " " & TypeName(A) & " " & CStr(B&) & " " & TypeName(C@) & TypeName(E!) & TypeName(Q#) & TypeName(W$)
  Console.WriteLine CStr(Arr%(1) + Arr(2)) & " " & TypeName(Arr) & " " & CStr(T.X%) & " " & X$ & TypeName(X)
  Console.WriteLine Fs$() & Fs() & CStr(Gi%()) & CStr(Gi())
  ShowIt "p", 4
  Console.WriteLine CStr(F!) & " " & TypeName(F!) & " " & CStr(N%) & " " & S$ & " " & CStr(L&) & " " & CStr(D#) & " " & CStr(H@) & " " & CStr(G!) & " " & TypeName(G)
  Console.WriteLine CStr(Module1.M%) & " " & CStr(Module1.A%)
End Sub
