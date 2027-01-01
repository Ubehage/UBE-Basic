Attribute VB_Name = "VBGlobal"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "Load Unload Forms"
' The global members of VB6's library VB: those that belong to forms, and those that read the program's resources (vb6-lang/24-app-and-globals.md).
Option Explicit

' Loads a form without showing it. (A form that is loaded stays as it is.)
Public Sub Load(ByVal Object As Object)
#If GtkControls Then
    If GtkLoads(Object) Then Exit Sub
#End If
    If TypeOf Object Is Control Then
        AsControl(Object).Ready
        If AsControl(Object).ElementIndex >= 0 Then FormError 360
    End If
    If Not TypeOf Object Is Form Then FormError 361
    AsForm(Object).Ready
End Sub

Public Sub Unload(ByVal Object As Object)
    Dim c As Control
#If GtkControls Then
    If GtkUnloads(Object) Then Exit Sub
#End If
    If TypeOf Object Is Control Then
        Set c = Object
        c.Ready
        If c.ElementIndex < 0 Then FormError 361
        If Not c.ByCode Then FormError 362
        FormObject(c.FormAddress).DropControl c
        Exit Sub
    End If
    If Not TypeOf Object Is Form Then FormError 361
    ' (a form that is nobody's is not loaded: nothing is to be done, and a child's MDI form not to be loaded for it)
    If ProjectCarried Then If MemLongLong(ObjPtr(AsForm(Object)) + OBJ_HOME) <= 1 Then Exit Sub
    AsForm(Object).UnloadNow vbFormCode
End Sub

' The picture in a file; without a name an empty one. Size, X, Y and ColorDepth pick one of the icons of an icon file.
Public Function LoadPicture(Optional FileName As Variant, Optional Size As Variant, Optional ColorDepth As Variant, Optional X As Variant, Optional Y As Variant) As StdPicture
    Dim b() As Byte, wide As Long, high As Long, deep As Long, name As String
    If Not IsMissing(FileName) Then name = FileName
    If name = "" Then Set LoadPicture = NoPicture(): Exit Function
    If Not IsMissing(ColorDepth) Then deep = ColorDepth
    If Not IsMissing(Size) Then
        Select Case Size
        Case vbLPSmall, vbLPSmallShell: wide = 16 * ScreenDpi() \ 96
        Case vbLPLarge, vbLPLargeShell
        Case vbLPCustom
            If Not IsMissing(X) Then wide = X
            If Not IsMissing(Y) Then high = Y
        Case Else: RaiseNumber 5
        End Select
    End If
    ReadWhole name, b
    Set LoadPicture = PictureOf(VarPtr(b(0)), UBound(b) + 1, wide, high, deep)
End Function

' (As LoadPicture was once.)
Public Function LoadPictureOld(Optional FileName As Variant) As StdPicture
    Set LoadPictureOld = LoadPicture(FileName)
End Function

' String id of the program's resources, in the language of the user.
Public Function LoadResString(ByVal id As Long) As String
    If id < -32768 Or id > 65535 Then RaiseNumber 5
    LoadResString = StringOf(id And 65535)
End Function

Public Function LoadResStringOld(ByVal id As Integer) As String
    LoadResStringOld = LoadResString(id)
End Function

' A resource as it is, in a Byte array; of type 6 the String with the number id.
Public Function LoadResData(id As Variant, [type] As Variant) As Variant
    Dim k As ResourceKey, i As ResourceKey, p As LongLong, n As LongLong, b() As Byte
    ReadKey id, i
    ReadKey [type], k
    If k.Number = RES_STRINGS And VarType([type]) <> vbString Then
        If VarType(id) = vbString Then RaiseNumber 5
        LoadResData = StringOf(i.Number)
        Exit Function
    End If
    p = ResourceAt(k, i, n)
    If p = 0 Then NotFound i
    ReDim b(0 To n - 1)
    If n > 0 Then MemCopy VarPtr(b(0)), p, n
    LoadResData = b
End Function

' A bitmap, icon or cursor of the resources; icons and cursors in the usual size of icons, as VB6.
Public Function LoadResPicture(id As Variant, ByVal restype As Integer) As StdPicture
    Dim k As ResourceKey, i As ResourceKey, p As LongLong, n As LongLong, b() As Byte
    Select Case restype
    Case vbResBitmap: NumberKey 2, k
    Case vbResIcon: NumberKey 14, k
    Case vbResCursor: NumberKey 12, k
    Case Else: Err.Raise 485, , "Invalid picture type"
    End Select
    ReadKey id, i
    p = ResourceAt(k, i, n)
    If p = 0 Then NotFound i
    If restype = vbResBitmap Then BitmapFile p, n, b Else IconFile p, n, restype = vbResCursor, b
    Set LoadResPicture = New StdPicture
    If Not LoadResPicture.Take(VarPtr(b(0)), UBound(b) + 1, 0, 0, 0, True) Then FormError 481
    LoadResPicture.PictureChanged                             ' (it has no file: SavePicture writes a bitmap of 24 bits, as VB6)
End Function

' Bitmaps, GIF, JPEG and PNG become a bitmap file; icons and metafiles are written as they were read.
Public Sub SavePicture(ByVal Picture As StdPicture, ByVal FileName As String)
    Dim b() As Byte
    If Picture Is Nothing Then RaiseNumber 380
    Picture.FileBytes b
    On Error GoTo named
    WriteWhole FileName, b
    Exit Sub
named:
    If Err.Number = 53 Or Err.Number = 76 Then Err.Raise Err.Number, , Err.Description & ": '" & FileName & "'"
    Err.Raise Err.Number, , Err.Description
End Sub

' The loaded forms, in the order of loading, by number from 0.
Public Property Get Forms() As Object
    Dim s As ObjectList
    If ProjectCarried Then
        ' (of all threads, as they are at this moment; where each thread has all variables for itself, its own)
        Set s = New ObjectList
#If GtkControls Then
        s.Start EveryForm()
#Else
        s.Start AllForms()
#End If
        Set Forms = s
        Exit Property
    End If
    If Loaded Is Nothing Then Set Loaded = New Collection
    Set s = New ObjectList
#If GtkControls Then
    s.Start GtkAndOthers(Loaded)
#Else
    s.Start Loaded
#End If
    Set Forms = s
End Property

' Every printer of the system, by number from 0.
Public Property Get Printers() As Object
    Dim s As ObjectList, c As Collection, p As Printer, n() As String, i As Long
    Set c = New Collection
    For i = 0 To PrinterNames(n) - 1
        Set p = New Printer
        p.PutName n(i)
        c.Add p
    Next
    Set s = New ObjectList
    s.Start c
    Set Printers = s
End Property

Private Function AsControl(ByVal Object As Object) As Control
    Set AsControl = Object
End Function

Private Function AsForm(ByVal Object As Object) As Form
    Set AsForm = Object
End Function
