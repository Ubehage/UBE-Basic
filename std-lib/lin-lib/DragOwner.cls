VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DragOwner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The selection of drag and drop: gives other programs what this one drags, and reads what they drag here (OleDrag.bas).
Option Explicit
Inherits XSelection

Private mData As DataObject                       ' what this program drags, or Nothing

Friend Property Set Data(ByVal NewData As DataObject)
    Set mData = NewData
End Property

Friend Property Get CodeCount() As Long
    If Not mData Is Nothing Then CodeCount = mData.FormatCount
End Property

Friend Function CodeAt(ByVal At As Long) As Long
    CodeAt = mData.FormatAt(At)
End Function

' (what is only promised the program gives now, in OLESetData)
Friend Function BytesOf(ByVal Code As Long, ByRef N As LongLong) As LongLong
    Dim names() As String, k As Long
    If Code = 15 Then
        k = mData.SuppliedFiles(names)
        If k > 0 Then BytesOf = PackedFiles(names, k, N)
    Else
        BytesOf = Packed(mData.Supplied(Code), Code, N)
    End If
End Function

Friend Sub Await(ByVal Milliseconds As Long)
    WaitForX IIf(Milliseconds > 20, 20, Milliseconds)
    ReadX
End Sub
