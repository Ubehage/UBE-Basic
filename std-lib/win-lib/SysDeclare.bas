Attribute VB_Name = "SysDeclare"
' The Windows side of Declares' arguments (std-lib's Declares): text in the ANSI code page, in BSTRs a callee may free or replace,
' and SAFEARRAYs. lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal psz As LongPtr, ByVal ByteLen As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal bstrString As LongPtr)
Private Declare Function SysStringByteLen Lib "oleaut32" (ByVal bstr As LongPtr) As Long
Private Declare Function SafeArrayAllocDescriptorEx Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ByVal ppsaOut As LongPtr) As Long
Private Declare Function SafeArrayAllocDescriptor Lib "oleaut32" (ByVal cDims As Long, ByVal ppsaOut As LongPtr) As Long
Private Declare Function SafeArrayAllocData Lib "oleaut32" (ByVal psa As LongPtr) As Long
Private Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal psa As LongPtr) As Long

Private Const FADF_FIXEDSIZE As Integer = &H10
Private Const FADF_OWNERS As Integer = &HE00      ' elements that SafeArrayDestroy would release as IUnknown, IDispatch or VARIANT

' ---------------------------------------------------------------- text

Public Function SysNarrowEncode(ByVal Source As LongLong, ByVal Units As LongLong, ByVal Dest As LongLong, ByVal Room As LongLong) As LongLong
    SysNarrowEncode = SysPageEncode(0, Source, Units, Dest, Room)
End Function

Public Function SysNarrowDecode(ByVal Source As LongLong, ByVal Bytes As LongLong, ByVal Dest As LongLong) As LongLong
    SysNarrowDecode = SysPageDecode(0, Source, Bytes, Dest)
End Function

' Memory for a text of Bytes bytes that the callee may free or replace (0: none left).
Public Function SysTextNew(ByVal Bytes As LongLong) As LongLong
    If Bytes <= 2147483647 Then SysTextNew = SysAllocStringByteLen(0, Bytes)
End Function

' How long the text at Text is; First: the text that was there before the call.
Public Function SysTextBytes(ByVal Text As LongLong, ByVal First As LongLong, ByVal Wide As Long) As LongLong
    SysTextBytes = SysStringByteLen(Text) And &HFFFFFFFF^
End Function

Public Sub SysTextFree(ByVal Text As LongLong, ByVal First As LongLong)
    SysFreeString Text
End Sub

' 1 when texts must be remembered as they were before the call (Linux).
Public Function SysTextTwice() As LongLong
End Function

' The text a Declare gave is the caller's.
Public Sub SysResultFree(ByVal Text As LongLong)
    SysFreeString Text
End Sub

' ---------------------------------------------------------------- SAFEARRAYs
' +0 the dimensions (16 bits), +2 the flags (16), +4 the element size (32), +8 locks (32), +16 the data, +24 per dimension, the last
' one first, the count and the lower bound (32 bits each).

' A new one without data (0: no memory). Word: the type of its elements as a Variant has it (36: a Type, which SAFEARRAYs know nothing about).
Public Function SysSafeNew(ByVal Word As LongLong, ByVal Dims As LongLong, ByVal ElemSize As LongLong) As LongLong
    Dim sa As LongLong, f As Integer
    If Word = 36 Then
        If SafeArrayAllocDescriptor(Dims, VarPtr(sa)) < 0 Then Exit Function
    Else
        If SafeArrayAllocDescriptorEx(Word, Dims, VarPtr(sa)) < 0 Then Exit Function
        ' objects and Variants are only lent
        f = MemInteger(sa + 2) And Not FADF_OWNERS
        MemInteger(sa + 2) = f
    End If
    MemLong(sa + 4) = ElemSize
    SysSafeNew = sa
End Function

Public Sub SysSafeSetBound(ByVal Array1 As LongLong, ByVal Dimension As LongLong, ByVal Count As LongLong, ByVal Lower As LongLong)
    Dim p As LongLong
    p = Array1 + 24 + 8 * (SysSafeDims(Array1) - 1 - Dimension)
    MemLong(p) = Count
    MemLong(p + 4) = Lower
End Sub

Public Sub SysSafeBound(ByVal Array1 As LongLong, ByVal Dimension As LongLong, ByRef Count As LongLong, ByRef Lower As LongLong)
    Dim p As LongLong
    p = Array1 + 24 + 8 * (SysSafeDims(Array1) - 1 - Dimension)
    Count = MemLong(p) And &HFFFFFFFF^
    Lower = MemLong(p + 4)
End Sub

' Its data, zeroed. FixedSize: the callee must not change its bounds.
Public Function SysSafeFill(ByVal Array1 As LongLong, ByVal FixedSize As Boolean) As Boolean
    If SafeArrayAllocData(Array1) < 0 Then Exit Function
    If FixedSize Then MemInteger(Array1 + 2) = MemInteger(Array1 + 2) Or FADF_FIXEDSIZE
    SysSafeFill = True
End Function

Public Function SysSafeDims(ByVal Array1 As LongLong) As LongLong
    SysSafeDims = MemInteger(Array1)
End Function

Public Function SysSafeSize(ByVal Array1 As LongLong) As LongLong
    SysSafeSize = MemLong(Array1 + 4)
End Function

Public Function SysSafeData(ByVal Array1 As LongLong) As LongLong
    SysSafeData = MemLongLong(Array1 + 16)
End Function

Public Function SysSafeTotal(ByVal Array1 As LongLong) As LongLong
    Dim k As LongLong, n As LongLong, lo As LongLong
    SysSafeTotal = 1
    For k = 0 To SysSafeDims(Array1) - 1
        SysSafeBound Array1, k, n, lo
        SysSafeTotal = SysSafeTotal * n
    Next
End Function

Public Sub SysSafeFree(ByVal Array1 As LongLong)
    Dim rc As Long
    MemInteger(Array1 + 2) = MemInteger(Array1 + 2) And Not FADF_FIXEDSIZE
    MemLong(Array1 + 8) = 0
    rc = SafeArrayDestroy(Array1)
End Sub
