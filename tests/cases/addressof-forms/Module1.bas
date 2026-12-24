Attribute VB_Name = "Module1"
'AddressOf (T42) wherever a LongPtr fits (owner, 2026-12-18: "Anywhere"; VB6 allows it only as an argument): stored
'into a LongPtr, a LongLong, a record's member and a Variant (VarType 20, LongLong: UBE's addresses are 64 bits),
'compared, passed ByVal, ByRef (a copy) and to a Variant, in arithmetic; one procedure gives one address,
'written alone or with its module's name, from its own module or another; Main has one too. Too large for an
'Integer: error 6. The address is called through Asm (rcx and rdi both, as in addressof-types).
Option Explicit

Private Type Holder
  Tag As Byte
  Proc As LongPtr
End Type

Private Function CallWhole(ByVal Address As LongPtr, ByVal A As LongLong) As LongLong
  On Error Resume Next
  Dim R As LongLong
  Asm Uses rdi, rsi
    mov rax, Address
    mov rcx, A
    mov rdi, rcx
    push rbx
    mov rbx, rsp
    and rsp, -16
    sub rsp, 32
    call rax
    mov rsp, rbx
    pop rbx
    mov R, rax
  End Asm
  CallWhole = R
End Function

Private Function YesNo(ByVal B As Boolean) As String
  On Error Resume Next
  If B Then YesNo = "yes" Else YesNo = "no"
End Function

Private Function Twice(ByVal N As LongPtr) As LongPtr
  On Error Resume Next
  Twice = N * 2
End Function

Private Function Take(ByVal P As LongPtr) As LongPtr
  On Error Resume Next
  Take = P
End Function

Private Function TakeRef(ByRef P As LongPtr) As LongPtr
  On Error Resume Next
  TakeRef = P
  P = 0
End Function

Private Function TakeVariant(ByVal V As Variant) As Long
  On Error Resume Next
  TakeVariant = VarType(V)
End Function

Sub Main()
  On Error Resume Next
  Dim P As LongPtr
  Dim Q As LongPtr
  Dim LL As LongLong
  Dim V As Variant
  Dim R As Holder
  Dim I As Integer
  Console.Show
  P = AddressOf Twice
  Q = AddressOf Module1.Twice
  Console.WriteLine "same " & YesNo(P = Q) & " " & YesNo(P <> 0) & " " & YesNo(P = AddressOf Twice)
  Console.WriteLine "call " & CallWhole(P, 21) & " " & CallWhole(AddressOf Twice, 5)
  V = AddressOf Twice
  Console.WriteLine "variant " & VarType(V) & " " & YesNo(V = P) & " " & TakeVariant(AddressOf Twice)
  R.Proc = AddressOf Twice
  Console.WriteLine "record " & YesNo(R.Proc = P) & " " & CallWhole(R.Proc, 4)
  Console.WriteLine "args " & YesNo(Take(AddressOf Twice) = P) & " " & YesNo(TakeRef(AddressOf Twice) = P)
  LL = (AddressOf Twice) + 8
  Console.WriteLine "sum " & (LL - P)
  Console.WriteLine "other " & YesNo(AddressOf Triple = AddressOf Module2.Triple) & " " & CallWhole(AddressOf Triple, 5) & " " & CallWhole(Module2.TripleAddress(), 7) & " " & YesNo(Module2.TripleAddress() = AddressOf Triple)
  Console.WriteLine "main " & YesNo((AddressOf Main) <> 0) & " " & YesNo((AddressOf Main) <> P)
  I = 5
  I = AddressOf Twice
  Console.WriteLine "integer " & I & " " & Err.Number
End Sub
