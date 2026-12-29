Attribute VB_Name = "OleBox"
' The OLE container control needs the OLE of Windows (win-lib/OleBox.bas): here BoxStart says that there is none, and nothing else is asked.
Option Explicit

Public Function BoxStart() As Boolean
End Function

Public Function BoxAs(ByVal P As LongLong, ByVal Lo As Long) As LongLong
End Function

Public Function BoxClassId(ByVal Class As String, ByVal Id As LongLong) As Boolean
End Function

Public Function BoxMake(ByVal What As Long, ByVal Text As String, ByVal Item As String, ByVal Clsid As LongLong, ByVal Source As LongLong, _
    ByVal Aspect As Long, ByVal Site As LongLong, ByVal Stg As LongLong, ByRef Obj As LongLong) As Long
End Function

Public Function BoxJoin(ByVal Obj As LongLong, ByVal Host As String, ByVal Doc As String, ByVal Aspect As Long, ByVal Site As LongLong) As Long
End Function

Public Sub BoxPart(ByVal Obj As LongLong, ByVal Advice As Long, ByVal Aspect As Long)
End Sub

Public Sub BoxNames(ByVal Obj As LongLong, ByVal Host As String, ByVal Doc As String)
End Sub

Public Function BoxClass(ByVal Obj As LongLong) As String
End Function

Public Function BoxExtent(ByVal Obj As LongLong, ByVal Aspect As Long, S() As Long) As Boolean
End Function

Public Function BoxVerbs(ByVal Obj As LongLong, Names() As String, Ids() As Long, Flags() As Long) As Long
End Function

Public Function BoxFormats(ByVal Obj As LongLong, ByVal Direction As Long, Codes() As Long) As Long
End Function

Public Function BoxFormatName(ByVal Code As Long) As String
End Function

Public Function BoxFormatCode(ByVal Name As String) As Long
End Function

Public Function BoxData(ByVal Obj As LongLong, ByVal Code As Long, M() As LongLong) As Boolean
End Function

Public Sub BoxDrop(M() As LongLong)
End Sub

Public Function BoxGive(ByVal Obj As LongLong, ByVal Code As Long, ByVal Handle As LongLong) As Long
End Function

Public Function BoxTextIn(ByVal H As LongLong, ByVal Code As Long) As String
End Function

Public Function BoxGiveText(ByVal Obj As LongLong, ByVal Code As Long, ByVal Text As String) As Long
End Function

Public Function BoxRuns(ByVal Obj As LongLong) As Boolean
End Function

Public Function BoxRun(ByVal Obj As LongLong) As Long
End Function

Public Function BoxObject(ByVal Obj As LongLong) As Object
End Function

Public Function BoxDraw(ByVal Obj As LongLong, ByVal Aspect As Long, ByVal Dc As LongLong, R() As Long, ByVal Whole As LongLong) As Long
End Function

Public Function BoxSheet(ByVal Wide As Long, ByVal High As Long) As LongLong
End Function

Public Function BoxPicture(ByVal Dc As LongLong, ByVal Wide As Long, ByVal High As Long) As StdPicture
End Function

Public Function BoxStorage() As LongLong
End Function

Public Function BoxKeep(ByVal Obj As LongLong, ByVal Stg As LongLong) As Long
End Function

Public Function BoxBytes(ByVal Obj As LongLong, ByVal Old As Boolean, ByVal Front As Long, B() As Byte) As Long
End Function

Public Function BoxOpen(ByVal P As LongLong, ByVal N As LongLong, ByVal Old As Boolean, ByRef Used As LongLong, ByRef Hr As Long) As LongLong
End Function

Public Function BoxTime() As LongLong
End Function

Public Function BoxIsLink(ByVal Obj As LongLong) As Boolean
End Function

Public Sub BoxLinkHow(ByVal Obj As LongLong, ByVal How As Long)
End Sub

Public Function BoxLinkName(ByVal Obj As LongLong) As String
End Function

Public Function BoxClip() As LongLong
End Function

Public Function BoxOffer(ByVal Source As LongLong) As Long
End Function

Public Function BoxCopy(ByVal Obj As LongLong, ByVal Aspect As Long, S() As Long, ByVal Dc As LongLong) As Long
End Function

Public Function BoxInsertDialog(ByVal Owner As LongLong, ByVal Kinds As Long, ByVal Id As LongLong, ByRef File As String, _
    ByRef IsIcon As Boolean) As Long
End Function

Public Function BoxPasteDialog(ByVal Owner As LongLong, ByVal Source As LongLong, ByVal Kinds As Long, ByRef IsIcon As Boolean) As Long
End Function

Public Function BoxSite(ByVal Owner As LongLong) As LongLong
End Function

Public Sub BoxSiteEnd(ByVal Site As LongLong)
End Sub
