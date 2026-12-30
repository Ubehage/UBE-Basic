Attribute VB_Name = "GtkKinds"
' What the rest of std-lib asks in a program with GtkControls=1 (Load, Unload, Forms, DoEvents), and the controls that Controls.Add can make.
Option Explicit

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

Public Sub GtkTurn()
    If GtkThread <> 0 Then If GtkThread = SysThreadId() Then GtkSys.GuestTurn
End Sub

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
    Case "vb.gtktimer": Set NewGtkControl = New GtkTimer
    End Select
End Function
