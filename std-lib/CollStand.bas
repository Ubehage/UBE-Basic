Attribute VB_Name = "CollStand"
' A Collection of another program made with UBE, for a variable or parameter As Collection (compiler/DESIGN.md "Components"): it gets a
' Collection without items of its own, which hands every call on to the other one. The compiler calls CollAsk and its kin in place of
' ObjAsk, VarToObject and ObjCast in programs that deal with COM.
Option Explicit

' P (0: Nothing) is a Collection of another program.
Private Function IsFar(ByVal P As LongLong) As Boolean
    If P = 0 Then Exit Function
    If Not ObjForeign(P) Then Exit Function
    If SysComInner(P) = 0 Then IsFar = (SysComTypeName(P) = "Collection")
End Function

' The object P as a Collection, counted; error 13 when it is none.
Public Function CollAsk(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    Dim c As Collection
    If Not IsFar(P) Then CollAsk = ObjAsk(P, ClassInfo): Exit Function
    CollFar = AddressOf FarCall
    Set c = New Collection
    c.StandFor P
    CollInfo = ClassInfo
    CollAsk = ObjPtr(c)
    MemLongLong(VarPtr(c)) = 0
End Function

' The same for the object in the Variant V.
Public Function CollFrom(ByVal V As LongLong, ByVal ClassInfo As LongLong) As LongLong
    If MemInteger(V) <> 9 Then RaiseNumber 424
    CollFrom = CollAsk(MemLongLong(V + 8), ClassInfo)
End Function

' TypeOf P Is Collection: not 0.
Public Function CollIs(ByVal P As LongLong, ByVal ClassInfo As LongLong) As LongLong
    If IsFar(P) Then CollIs = P Else CollIs = ObjCast(P, ClassInfo)
End Function

' TypeOf V Is Collection for a Variant.
Public Function CollVarIs(ByVal V As LongLong, ByVal ClassInfo As LongLong) As Boolean
    If MemInteger(V) = 9 Then CollVarIs = IsFar(MemLongLong(V + 8))
    If Not CollVarIs Then CollVarIs = VarIsClass(V, ClassInfo)
End Function

' Call number What of the Collection at Far (Collection.cls); A to D are the addresses of its Variants. Gives the number of the error.
Public Function FarCall(ByVal What As Long, ByVal Far As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong) As Long
    Dim o As Object, v(0 To 3) As Variant, r As Variant
    On Error GoTo Failed
    ObjAddRef Far
    MemLongLong(VarPtr(o)) = Far
    If What = 0 Or What = 1 Or What = 3 Then VarCopy VarPtr(v(0)), A
    If What = 0 Then VarCopy VarPtr(v(1)), B: VarCopy VarPtr(v(2)), C: VarCopy VarPtr(v(3)), D
    Select Case What
    Case 0: o.Add v(0), v(1), v(2), v(3)
    Case 1
        ComPut r, o.Item(v(0))
        VarMove B, VarPtr(r)
    Case 2: MemLongLong(A) = o.Count
    Case 3: o.Remove v(0)
    Case 4: MemLongLong(A) = SysComEach(Far)
    End Select
    Exit Function
Failed:
    FarCall = Err.Number
End Function
