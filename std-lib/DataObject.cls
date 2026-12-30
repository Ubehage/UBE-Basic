VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' What OLE drag and drop carries (vb6-lang/23-components.md "DataObject"): the events of a drag give it to the program, which may use it
' until the event ends. Filled by the source; the target's reads what the source has, in this program (mTwin) or another one (mForeign).
Option Explicit

Private mMode As Long             ' 0 nothing may be done with it, 1 the source fills it, 2 a target reads it
Private mCount As Long
Private mCodes() As Long          ' the formats, and what there is for each: Empty when it is only promised
Private mValues() As Variant
Private mFiles As DataObjectFiles
Private mRead As Boolean          ' a target's: mFiles has the names
Private mForeign As LongLong
Private mTwin As DataObject
Private mLater As Boolean         ' a bitmap was only promised: whether something shows through it is known too late to say

Private Sub Class_Terminate()
    If Not mFiles Is Nothing Then mFiles.Orphan
End Sub

' ---------------------------------------------------------------- for std-lib

' The program may fill it (1), read it (2), or not use it any more (0).
Friend Property Let Mode(ByVal NewMode As Long)
    mMode = NewMode
End Property

Friend Sub ReadFrom(ByVal Foreign As LongLong, ByVal Twin As DataObject)
    mForeign = Foreign
    Set mTwin = Twin
    mMode = 2
End Sub

Friend Property Get Foreign() As LongLong
    Foreign = mForeign
End Property

' A target's: the drag has left it or is over.
Friend Sub Finish()
    mMode = 0
    mForeign = 0
    Set mTwin = Nothing
End Sub

Friend Property Get FormatCount() As Long
    FormatCount = mCount
End Property

Friend Function FormatAt(ByVal At As Long) As Long
    FormatAt = mCodes(At)
End Function

Private Function Find(ByVal Code As Long) As Long
    Dim i As Long
    Find = -1
    For i = 0 To mCount - 1
        If mCodes(i) = Code Then Find = i: Exit Function
    Next
End Function

' The format that a wanted one is made of: Unicode text from text, and one kind of bitmap from the other. 0 for none.
Friend Function Origin(ByVal Code As Long) As Long
    If Find(Code) >= 0 Then Origin = Code: Exit Function
    If Code = 13 Then If Find(1) >= 0 Then Origin = 1
    If Code = 2 Then If Find(8) >= 0 Then Origin = 8
    If Code = 8 Then If Find(2) >= 0 Then Origin = 2
End Function

' Whether there is something in a format.
Friend Function Has(ByVal Code As Long) As Boolean
    If Not mTwin Is Nothing Then
        Has = mTwin.Origin(Code) <> 0
    ElseIf mForeign <> 0 Then
        Has = OleDrag.Offers(mForeign, Code)
        If Not Has And Code = 1 Then Has = OleDrag.Offers(mForeign, 13)
    Else
        Has = Origin(Code) <> 0
    End If
End Function

Friend Sub Keep(ByVal Code As Long, ByVal Value As Variant)
    Dim i As Long
    i = Find(Code)
    If i < 0 Then
        i = mCount
        mCount = mCount + 1
        ReDim Preserve mCodes(0 To i)
        ReDim Preserve mValues(0 To i)
        mCodes(i) = Code
    End If
    If IsObject(Value) Then Set mValues(i) = Value Else mValues(i) = Value
    If IsEmpty(Value) And (Code = 2 Or Code = 8) Then mLater = True
End Sub

' Whether something shows through the picture in a format, or may: one that was only promised is listed before it is there.
Friend Function IsClear(ByVal Code As Long) As Boolean
    Dim i As Long, p As StdPicture
    i = Find(Code)
    If i < 0 Then Exit Function
    IsClear = mLater
    If mLater Or Not IsObject(mValues(i)) Then Exit Function
    Set p = mValues(i)
    IsClear = Not p.FillsAll
End Function

' What the source has in a format, that it has: what is only promised it gives now. Error 676 when it does not.
Friend Function Supplied(ByVal Code As Long) As Variant
    Dim i As Long
    i = Find(Code)
    If IsEmpty(mValues(i)) Then OleDrag.AskSource Code: i = Find(Code)
    If i < 0 Then FormError 676
    If IsEmpty(mValues(i)) Then FormError 676
    If IsObject(mValues(i)) Then Set Supplied = mValues(i) Else Supplied = mValues(i)
End Function

' Its files; what is only promised comes now.
Friend Function SuppliedFiles(Names() As String) As Long
    If Not mFiles Is Nothing Then SuppliedFiles = mFiles.NamesNow(Names)
    If SuppliedFiles > 0 Then Exit Function
    OleDrag.AskSource 15
    If Not mFiles Is Nothing Then SuppliedFiles = mFiles.NamesNow(Names)
End Function

' The program reads the names of files: 461 when there are none. A target gets them from the source now.
Friend Sub NeedFiles()
    Dim n() As String, i As Long, k As Long
    If mMode = 0 Then FormError 425
    If Not Has(15) Then FormError 461
    If mMode = 1 Or mRead Then Exit Sub
    mRead = True
    If Not mTwin Is Nothing Then k = mTwin.SuppliedFiles(n) Else k = OleDrag.FetchFiles(mForeign, n)
    For i = 0 To k - 1: mFiles.Keep n(i): Next
End Sub

' The program changes the names of files.
Friend Sub OfferFiles()
    If mMode <> 1 Then FormError 425
    If Find(15) < 0 Then Keep 15, Empty
End Sub

Private Sub MustFill()
    If mMode <> 1 Then FormError 425
End Sub

' ---------------------------------------------------------------- the members

' Takes a value in a format (without one: that which fits it). Without a value it is a promise: OLESetData comes when it is wanted.
Public Sub SetData(Optional ByVal Value As Variant, Optional ByVal Format As Variant)
    Dim code As Long, v As Variant
    MustFill
    If Not IsMissing(Format) Then code = FormatCode(CLng(Format))
    If IsMissing(Value) Then
        If IsMissing(Format) Then FormError 673
        If code = 0 Then code = 1
        If Not IsFormat(code) Then FormError 460
        Keep code, Empty
        Exit Sub
    End If
    If IsObject(Value) Then Set v = Fitting(Value, code) Else v = Fitting(Value, code)
    Keep code, v
End Sub

Public Function GetFormat(ByVal Format As Long) As Boolean
    If mMode = 0 Then FormError 425
    GetFormat = Has(FormatCode(Format))
End Function

' A String, a picture or an array of bytes; the names of files are in Files.
Public Function GetData(ByVal Format As Long) As Variant
    Dim code As Long, v As Variant, b() As Byte, made() As Byte, d As DataObject, from As Long
    If mMode = 0 Then FormError 425
    code = FormatCode(Format)
    If code = 15 Then RaiseNumber 5
    If Not Has(code) Then FormError 461
    If mForeign <> 0 And mTwin Is Nothing Then
        If code = 1 Then If OleDrag.Offers(mForeign, 13) Then GetData = OleDrag.FetchText(mForeign): Exit Function
        If IsPictureFormat(code) Then Set GetData = OleDrag.Fetch(mForeign, code) Else GetData = OleDrag.Fetch(mForeign, code)
        Exit Function
    End If
    Set d = mTwin
    If d Is Nothing Then Set d = Me
    from = d.Origin(code)
    If IsPictureFormat(from) Then Set GetData = d.Supplied(from): Exit Function
    v = d.Supplied(from)
    If IsTextFormat(code) Then GetData = v: Exit Function
    If VarType(v) = vbString Then b = v & vbNullChar Else b = v
    If UBound(b) < LBound(b) Then GetData = b: Exit Function
    ReDim made(1 To UBound(b) - LBound(b) + 1)
    MemCopy VarPtr(made(1)), VarPtr(b(LBound(b))), UBound(made)
    GetData = made
End Function

Public Sub Clear()
    MustFill
    mCount = 0
    Erase mCodes
    Erase mValues
    If Not mFiles Is Nothing Then mFiles.Forget
End Sub

Public Property Get Files() As DataObjectFiles
    If mMode = 0 Then FormError 425
    If mFiles Is Nothing Then Set mFiles = New DataObjectFiles: mFiles.Start ObjPtr(Me)
    Set Files = mFiles
End Property
