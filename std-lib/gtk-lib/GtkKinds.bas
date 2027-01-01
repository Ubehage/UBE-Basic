Attribute VB_Name = "GtkKinds"
' What the rest of std-lib asks in a program with GtkControls=1 (Load, Unload, Forms, DoEvents), and the controls that Controls.Add can make.
Option Explicit

' The form of GTK's that Object belongs to, its address; 0: none, or it is one itself.
Public Function GtkFormAround(ByVal Object As Object) As LongLong
    Dim c As GtkControl, a As GtkControlArray, l As GtkControlList
    If TypeOf Object Is GtkControl Then
        Set c = Object: GtkFormAround = c.FormAddress
    ElseIf TypeOf Object Is GtkControlArray Then
        Set a = Object: GtkFormAround = a.FormAddress
    ElseIf TypeOf Object Is GtkControlList Then
        Set l = Object: GtkFormAround = l.FormAddress
    End If
End Function

' The object at Address is a form of GTK's.
Public Function GtkIs(ByVal Address As LongLong) As Boolean
    Dim o As Object
    MemLongLong(VarPtr(o)) = Address
    If Address <> 0 Then GtkIs = TypeOf o Is GtkForm
    MemLongLong(VarPtr(o)) = 0
End Function

Public Function GtkFormCount() As Long
    If Not GtkForms Is Nothing Then GtkFormCount = GtkForms.Count
End Function

' The session ends, or the program is to end: every form of this thread lets itself be unloaded. Then they all go.
Public Function GtkMayEnd(ByVal Mode As Integer) As Boolean
    Dim f As GtkForm
    GtkMayEnd = True
    If GtkForms Is Nothing Then Exit Function
    For Each f In GtkForms
        If Not f.AskUnload(Mode) Then GtkMayEnd = False: Exit Function
    Next
End Function

Public Sub GtkUnloadAll()
    Dim f As GtkForm
    If GtkForms Is Nothing Then Exit Sub
    For Each f In GtkForms
        f.UnloadAsked
    Next
End Sub

' Load: True when Object is of GTK.
Public Function GtkLoads(ByVal Object As Object) As Boolean
    Dim c As GtkControl, f As GtkForm
    If Object Is Nothing Then Exit Function
    If TypeOf Object Is GtkControl Then
        Set c = Object
        c.Ready
        If c.ElementIndex >= 0 Then FormError 360
        FormError 361
    End If
    If Not TypeOf Object Is GtkForm Then Exit Function
    Set f = Object
    f.Ready
    GtkLoads = True
End Function

Public Function GtkUnloads(ByVal Object As Object) As Boolean
    Dim c As GtkControl, f As GtkForm
    If Object Is Nothing Then Exit Function
    If TypeOf Object Is GtkControl Then
        Set c = Object
        c.Ready
        If c.ElementIndex < 0 Then FormError 361
        If Not c.ByCode Then FormError 362
        GtkFormAt(c.FormAddress).DropControl c
        GtkUnloads = True
    ElseIf TypeOf Object Is GtkForm Then
        Set f = Object
        GtkUnloads = True
        If ProjectCarried Then If MemLongLong(ObjPtr(f) + OBJ_HOME) <= 1 Then Exit Function      ' (nobody's: not loaded)
        f.UnloadNow vbFormCode
        GtkUnloads = True
    End If
End Function

' Forms: those of both sets.
Public Function GtkAndOthers(ByVal Others As Collection) As Collection
    Dim f As Object
    Set GtkAndOthers = New Collection
    For Each f In Others
        GtkAndOthers.Put f
    Next
    If GtkForms Is Nothing Then Exit Function
    For Each f In GtkForms
        GtkAndOthers.Put f
    Next
End Function

' Screen.MousePointer is another one.
Public Sub GtkPointers()
    Dim f As GtkForm
    If GtkForms Is Nothing Then Exit Sub
    For Each f In GtkForms
        f.PutPointers
    Next
End Sub

' Screen.ActiveForm: of both sets the form that is active or was so last.
Public Function GtkOrOther(ByVal Other As Form) As Object
    Dim f As GtkForm
    Set f = LastOne()
    If f Is Nothing Then Set GtkOrOther = Other Else Set GtkOrOther = f
End Function

Public Function GtkOrOtherControl(ByVal Other As Form) As Object
    Dim f As GtkForm
    Set f = LastOne()
    If Not f Is Nothing Then
        Set GtkOrOtherControl = f.ActiveControl
    ElseIf Not Other Is Nothing Then
        Set GtkOrOtherControl = Other.ActiveControl
    End If
End Function

Private Function LastOne() As GtkForm
    If ProjectLanes Then
        Set LastOne = GtkFormAt(GtkLast)
    ElseIf ProjectCarried Then
        Set LastOne = GtkFrontForm()
    Else
        Set LastOne = GtkFormAt(GtkLast)
    End If
End Function

Public Function NewGtkControl(ByVal ProgID As String) As GtkControl
    Select Case LCase$(ProgID)
    Case "vb.gtkcommandbutton": Set NewGtkControl = New GtkCommandButton
    Case "vb.gtklabel": Set NewGtkControl = New GtkLabel
    Case "vb.gtktextbox": Set NewGtkControl = New GtkTextBox
    Case "vb.gtkcheckbox": Set NewGtkControl = New GtkCheckBox
    Case "vb.gtkoptionbutton": Set NewGtkControl = New GtkOptionButton
    Case "vb.gtkframe": Set NewGtkControl = New GtkFrame
    Case "vb.gtklistbox": Set NewGtkControl = New GtkListBox
    Case "vb.gtkcombobox": Set NewGtkControl = New GtkComboBox
    Case "vb.gtkhscrollbar": Set NewGtkControl = New GtkHScrollBar
    Case "vb.gtkvscrollbar": Set NewGtkControl = New GtkVScrollBar
    Case "vb.gtkpicturebox": Set NewGtkControl = New GtkPictureBox
    Case "vb.gtkimage": Set NewGtkControl = New GtkImage
    Case "vb.gtkmenu": Set NewGtkControl = New GtkMenu
    Case "vb.gtkshape": Set NewGtkControl = New GtkShape
    Case "vb.gtkline": Set NewGtkControl = New GtkLine
    Case "vb.gtkdrivelistbox": Set NewGtkControl = New GtkDriveListBox
    Case "vb.gtkdirlistbox": Set NewGtkControl = New GtkDirListBox
    Case "vb.gtkfilelistbox": Set NewGtkControl = New GtkFileListBox
    Case "vb.gtktimer": Set NewGtkControl = New GtkTimer
    End Select
End Function
