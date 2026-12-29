VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeSet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements DAO.Recordset
Private mSeen As String
Private Sub Tell(ByVal S As String)
    mSeen = mSeen & "[" & S & "]"
End Sub
Public Function Seen() As String
    Seen = mSeen: mSeen = ""
End Function
Public Property Get Updatable() As Boolean
    Updatable = True
End Property
Public Property Get Name() As String
    Name = "fake"
End Property
Public Property Get BOF() As Boolean
End Property
Public Property Get EOF() As Boolean
End Property
Public Property Get EditMode() As Integer
End Property
Public Property Get Bookmark() As Variant
    Bookmark = Empty
End Property
Public Function Face() As Object
    Set Face = Me
End Function
Private Property Get Recordset_BOF() As Boolean
    Tell "8"
End Property
Private Property Get Recordset_Bookmark() As Byte()
    Tell "9"
    Dim b(0 To 3) As Byte
    b(0) = 9
    Recordset_Bookmark = b
End Property
Private Property Let Recordset_Bookmark(ppsach() As Byte)
    Tell "10" & " " & UBound(ppsach)
End Property
Private Property Get Recordset_Bookmarkable() As Boolean
    Tell "11"
    Recordset_Bookmarkable = True
End Property
Private Property Get Recordset_DateCreated() As Variant
    Tell "12"
    Recordset_DateCreated = "v12"
End Property
Private Property Get Recordset_EOF() As Boolean
    Tell "13"
End Property
Private Property Get Recordset_Filter() As String
    Tell "14"
    Recordset_Filter = "s14"
End Property
Private Property Let Recordset_Filter(ByVal pbstr As String)
    Tell "15" & " " & pbstr
End Property
Private Property Get Recordset_Index() As String
    Tell "16"
    Recordset_Index = "s16"
End Property
Private Property Let Recordset_Index(ByVal pbstr As String)
    Tell "17" & " " & pbstr
End Property
Private Property Get Recordset_LastModified() As Byte()
    Tell "18"
    Dim b(0 To 3) As Byte
    b(0) = 18
    Recordset_LastModified = b
End Property
Private Property Get Recordset_LastUpdated() As Variant
    Tell "19"
    Recordset_LastUpdated = "v19"
End Property
Private Property Get Recordset_LockEdits() As Boolean
    Tell "20"
    Recordset_LockEdits = True
End Property
Private Property Let Recordset_LockEdits(ByVal pb As Boolean)
    Tell "21" & " " & pb
End Property
Private Property Get Recordset_Name() As String
    Tell "22"
    Recordset_Name = "s22"
End Property
Private Property Get Recordset_NoMatch() As Boolean
    Tell "23"
    Recordset_NoMatch = True
End Property
Private Property Get Recordset_Sort() As String
    Tell "24"
    Recordset_Sort = "s24"
End Property
Private Property Let Recordset_Sort(ByVal pbstr As String)
    Tell "25" & " " & pbstr
End Property
Private Property Get Recordset_Transactions() As Boolean
    Tell "26"
    Recordset_Transactions = True
End Property
Private Property Get Recordset_Type() As Integer
    Tell "27"
    Recordset_Type = 27
End Property
Private Property Get Recordset_RecordCount() As Long
    Tell "28"
    Recordset_RecordCount = 28
End Property
Private Property Get Recordset_Updatable() As Boolean
    Tell "29"
    Recordset_Updatable = True
End Property
Private Property Get Recordset_Restartable() As Boolean
    Tell "30"
    Recordset_Restartable = True
End Property
Private Property Get Recordset_ValidationText() As String
    Tell "31"
    Recordset_ValidationText = "s31"
End Property
Private Property Get Recordset_ValidationRule() As String
    Tell "32"
    Recordset_ValidationRule = "s32"
End Property
Private Property Get Recordset_CacheStart() As Byte()
    Tell "33"
    Dim b(0 To 3) As Byte
    b(0) = 33
    Recordset_CacheStart = b
End Property
Private Property Let Recordset_CacheStart(ppsa() As Byte)
    Tell "34" & " " & UBound(ppsa)
End Property
Private Property Get Recordset_CacheSize() As Long
    Tell "35"
    Recordset_CacheSize = 35
End Property
Private Property Let Recordset_CacheSize(ByVal pl As Long)
    Tell "36" & " " & pl
End Property
Private Property Get Recordset_PercentPosition() As Single
    Tell "37"
    Recordset_PercentPosition = 37.5
End Property
Private Property Let Recordset_PercentPosition(ByVal pd As Single)
    Tell "38" & " " & pd
End Property
Private Property Get Recordset_AbsolutePosition() As Long
    Tell "39"
    Recordset_AbsolutePosition = 39
End Property
Private Property Let Recordset_AbsolutePosition(ByVal pl As Long)
    Tell "40" & " " & pl
End Property
Private Property Get Recordset_EditMode() As Integer
    Tell "41"
    Recordset_EditMode = 0
End Property
Private Property Get Recordset_ODBCFetchCount() As Long
    Tell "42"
    Recordset_ODBCFetchCount = 42
End Property
Private Property Get Recordset_ODBCFetchDelay() As Long
    Tell "43"
    Recordset_ODBCFetchDelay = 43
End Property
Private Property Get Recordset_Parent() As DAO.Database
    Tell "44"
End Property
Private Property Get Recordset_Fields() As DAO.Fields
    Tell "45"
End Property
Private Property Get Recordset_Indexes() As DAO.Indexes
    Tell "46"
End Property
Private Sub Recordset__30_CancelUpdate()
    Tell "47"
End Sub
Private Sub Recordset_AddNew()
    Tell "48"
End Sub
Private Sub Recordset_Close()
    Tell "49"
End Sub
Private Function Recordset_OpenRecordset(Optional ByVal Type1 As Variant, Optional ByVal Options As Variant) As DAO.Recordset
    Tell "50" & " " & TypeName(Type1) & " " & TypeName(Options)
End Function
Private Sub Recordset_Delete()
    Tell "51"
End Sub
Private Sub Recordset_Edit()
    Tell "52"
End Sub
Private Sub Recordset_FindFirst(ByVal Criteria As String)
    Tell "53" & " " & Criteria
End Sub
Private Sub Recordset_FindLast(ByVal Criteria As String)
    Tell "54" & " " & Criteria
End Sub
Private Sub Recordset_FindNext(ByVal Criteria As String)
    Tell "55" & " " & Criteria
End Sub
Private Sub Recordset_FindPrevious(ByVal Criteria As String)
    Tell "56" & " " & Criteria
End Sub
Private Sub Recordset_MoveFirst()
    Tell "57"
End Sub
Private Sub Recordset__30_MoveLast()
    Tell "58"
End Sub
Private Sub Recordset_MoveNext()
    Tell "59"
End Sub
Private Sub Recordset_MovePrevious()
    Tell "60"
End Sub
Private Sub Recordset_Seek(ByVal Comparison As String, ByVal Key1 As Variant, Optional ByVal Key2 As Variant, Optional ByVal Key3 As Variant, Optional ByVal Key4 As Variant, Optional ByVal Key5 As Variant, Optional ByVal Key6 As Variant, Optional ByVal Key7 As Variant, Optional ByVal Key8 As Variant, Optional ByVal Key9 As Variant, Optional ByVal Key10 As Variant, Optional ByVal Key11 As Variant, Optional ByVal Key12 As Variant, Optional ByVal Key13 As Variant)
    Tell "61" & " " & Comparison & " " & TypeName(Key1) & " " & TypeName(Key2) & " " & TypeName(Key3) & " " & TypeName(Key4) & " " & TypeName(Key5) & " " & TypeName(Key6) & " " & TypeName(Key7) & " " & TypeName(Key8) & " " & TypeName(Key9) & " " & TypeName(Key10) & " " & TypeName(Key11) & " " & TypeName(Key12) & " " & TypeName(Key13)
End Sub
Private Sub Recordset__30_Update()
    Tell "62"
End Sub
Private Function Recordset_Clone() As DAO.Recordset
    Tell "63"
End Function
Private Sub Recordset_Requery(Optional ByVal NewQueryDef As Variant)
    Tell "64" & " " & TypeName(NewQueryDef)
End Sub
Private Sub Recordset_Move(ByVal Rows As Long, Optional ByVal StartBookmark As Variant)
    Tell "65" & " " & Rows & " " & TypeName(StartBookmark)
End Sub
Private Sub Recordset_FillCache(Optional ByVal Rows As Variant, Optional ByVal StartBookmark As Variant)
    Tell "66" & " " & TypeName(Rows) & " " & TypeName(StartBookmark)
End Sub
Private Function Recordset_CreateDynaset(Optional ByVal Options As Variant, Optional ByVal Inconsistent As Variant) As DAO.Recordset
    Tell "67" & " " & TypeName(Options) & " " & TypeName(Inconsistent)
End Function
Private Function Recordset_CreateSnapshot(Optional ByVal Options As Variant) As DAO.Recordset
    Tell "68" & " " & TypeName(Options)
End Function
Private Function Recordset_CopyQueryDef() As DAO.QueryDef
    Tell "69"
End Function
Private Function Recordset_ListFields() As DAO.Recordset
    Tell "70"
End Function
Private Function Recordset_ListIndexes() As DAO.Recordset
    Tell "71"
End Function
Private Function Recordset_GetRows(Optional ByVal NumRows As Variant) As Variant
    Tell "72" & " " & TypeName(NumRows)
    Recordset_GetRows = "v72"
End Function
Private Property Get Recordset_Collect(ByVal Item As Variant) As Variant
    Tell "73" & " " & TypeName(Item)
    Recordset_Collect = "v73"
End Property
Private Property Let Recordset_Collect(ByVal Item As Variant, ByVal pvar As Variant)
    Tell "74" & " " & TypeName(Item) & " " & TypeName(pvar)
End Property
Private Sub Recordset_Cancel()
    Tell "75"
End Sub
Private Function Recordset_NextRecordset() As Boolean
    Tell "76"
    Recordset_NextRecordset = True
End Function
Private Property Get Recordset_hStmt() As Long
    Tell "77"
    Recordset_hStmt = 77
End Property
Private Property Get Recordset_StillExecuting() As Boolean
    Tell "78"
    Recordset_StillExecuting = True
End Property
Private Property Get Recordset_BatchSize() As Long
    Tell "79"
    Recordset_BatchSize = 79
End Property
Private Property Let Recordset_BatchSize(ByVal pl As Long)
    Tell "80" & " " & pl
End Property
Private Property Get Recordset_BatchCollisionCount() As Long
    Tell "81"
    Recordset_BatchCollisionCount = 81
End Property
Private Property Get Recordset_BatchCollisions() As Variant
    Tell "82"
    Recordset_BatchCollisions = "v82"
End Property
Private Property Get Recordset_Connection() As DAO.Connection
    Tell "83"
End Property
Private Property Set Recordset_Connection(ByVal ppCn As DAO.Connection)
    Tell "84"
End Property
Private Property Get Recordset_RecordStatus() As Integer
    Tell "85"
    Recordset_RecordStatus = 85
End Property
Private Property Get Recordset_UpdateOptions() As Long
    Tell "86"
    Recordset_UpdateOptions = 86
End Property
Private Property Let Recordset_UpdateOptions(ByVal pl As Long)
    Tell "87" & " " & pl
End Property
Private Sub Recordset_CancelUpdate(Optional ByVal UpdateType As Long)
    Tell "88" & " " & UpdateType
End Sub
Private Sub Recordset_Update(Optional ByVal UpdateType As Long, Optional ByVal Force As Boolean)
    Tell "89" & " " & UpdateType & " " & Force
End Sub
Private Sub Recordset_MoveLast(Optional ByVal Options As Long)
    Tell "90" & " " & Options
End Sub
Private Property Get Recordset_Properties() As DAO.Properties
    Tell "7"
End Property
Public Property Let PercentPosition(ByVal p As Single)
    Tell "38 " & p
End Property
