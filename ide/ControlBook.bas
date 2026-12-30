Attribute VB_Name = "ControlBook"
' What the designer knows of the forms and the 20 controls (ide/DESIGN.md "The designer"): their properties with type, default and
' group, the names of the values as VB6 writes them, and what a new control is like.
Option Explicit

' Kinds of properties
Public Const PK_TEXT As Long = 1          ' a line of text
Public Const PK_LINES As Long = 2         ' a text that may have several lines
Public Const PK_NUMBER As Long = 3        ' a whole number
Public Const PK_SIZE As Long = 4          ' a place or a size, with decimals when the scale has them
Public Const PK_FLAG As Long = 5          ' True or False
Public Const PK_COLOR As Long = 6
Public Const PK_FONT As Long = 7
Public Const PK_PICTURE As Long = 8
Public Const PK_ITEMS As Long = 9         ' the lines of a list
Public Const PK_DATA As Long = 10         ' the numbers of a list
Public Const PK_CHOICE As Long = 11       ' a number with a name for each value (Values)
Public Const PK_NAME As Long = 12
Public Const PK_INDEX As Long = 13
Public Const PK_KEYS As Long = 14         ' the shortcut of a menu
Public Const PK_FORMAT As Long = 15       ' DataFormat
Public Const PK_SOURCE As Long = 16       ' DataSource: a control of the form
Public Const PK_OTHER As Long = 17        ' kept as it stands in the file
Public Const PK_PAGES As Long = 18        ' the property pages of a UserControl
Public Const PK_CUSTOM As Long = 19       ' (Custom): the dialog with a control's property pages

Public Type PropInfo
    Name As String
    Kind As Long
    Default As String             ' as in the file, without a remark
    Values As String              ' of PK_CHOICE: "0 - None|1 - Fixed Single"
    Always As Boolean             ' VB6 writes it also when it has its default
    IsOwn As Boolean              ' only its control knows it: a property of a control of the project or of a library
    Note As String                ' and what the control says of it: a description,
    Group As String               ' a category,
    Page As String                ' the property page that edits it
End Type

Private mBooks() As ClassBook
Private mBookCount As Long

Private Type ClassBook
    Name As String
    Count As Long
    Props() As PropInfo
    IsPut As Boolean              ' by PutSheet
End Type

Private Const WINDOWED As String = "Appearance:Flat3D=1 CausesValidation:b=1 DragIcon:p DragMode:DragMode=0 Enabled:b=1 Font:f Height:t! HelpContextID:n=0 Index:x " & _
    "Left:t! MouseIcon:p MousePointer:Pointer=0 OLEDropMode:Drop2=0 RightToLeft:b=0 TabIndex:n! TabStop:b=1 Tag:s ToolTipText:s Top:t! Visible:b=1 WhatsThisHelpID:n=0 Width:t! "
Private Const BOUND As String = "DataField:s DataFormat:o DataMember:s DataSource:q "
Private Const LINKED As String = "LinkItem:s LinkMode:LinkMode=0 LinkTimeout:n=50 LinkTopic:s "
Private Const FACE As String = "BackColor:c=&H8000000F& ForeColor:c=&H80000012& "
Private Const PAPER As String = "BackColor:c=&H80000005& ForeColor:c=&H80000008& "
Private Const DRAWN As String = "AutoRedraw:b=0 ClipControls:b=1 DrawMode:DrawMode=13 DrawStyle:DrawStyle=0 DrawWidth:n=1 FillColor:c=&H00000000& FillStyle:FillStyle=1 FontTransparent:b=1 " & _
    "HasDC:b=1 ScaleHeight:t! ScaleLeft:t=0 ScaleMode:ScaleMode=1 ScaleTop:t=0 ScaleWidth:t! "
Private Const LIGHT As String = "DragIcon:p DragMode:DragMode=0 Enabled:b=1 Height:t! Index:x Left:t! MouseIcon:p MousePointer:Pointer=0 OLEDropMode:Drop2=0 Tag:s ToolTipText:s Top:t! Visible:b=1 " & _
    "WhatsThisHelpID:n=0 Width:t! "
Private Const PUSHED As String = "Caption:s DisabledPicture:p DownPicture:p MaskColor:c=&H00C0C0C0& Picture:p Style:ButtonStyle=0 UseMaskColor:b=0 "
Private Const FORMED As String = "Caption:s Enabled:b=1 Height:t HelpContextID:n=0 Icon:p Left:t LinkMode:LinkForm=0 LinkTopic:s MouseIcon:p MousePointer:Pointer=0 Moveable:b=1 OLEDropMode:Drop2=0 " & _
    "Picture:p RightToLeft:b=0 StartUpPosition:StartUp=0 Tag:s Top:t Visible:b=1 WhatsThisHelp:b=0 Width:t WindowState:State=0 Appearance:Flat3D=1 " & _
    "ClientHeight:t! ClientLeft:t! ClientTop:t! ClientWidth:t! LockControls:b=0 "

' The classes in the order of VB6's toolbox (left to right, from the top).
Public Function ToolClasses() As String
    ToolClasses = "PictureBox|Label|TextBox|Frame|CommandButton|CheckBox|OptionButton|ComboBox|ListBox|HScrollBar|VScrollBar|Timer|DriveListBox|DirListBox|FileListBox|Shape|Line|Image|Data|OLE"
End Function

' What the names of new controls begin with.
Public Function NewName(ByVal Class As String) As String
    Select Case LCase$(Class)
    Case "picturebox": NewName = "Picture"
    Case "textbox": NewName = "Text"
    Case "commandbutton": NewName = "Command"
    Case "checkbox": NewName = "Check"
    Case "optionbutton": NewName = "Option"
    Case "combobox": NewName = "Combo"
    Case "listbox": NewName = "List"
    Case "hscrollbar": NewName = "HScroll"
    Case "vscrollbar": NewName = "VScroll"
    Case "drivelistbox": NewName = "Drive"
    Case "dirlistbox": NewName = "Dir"
    Case "filelistbox": NewName = "File"
    Case Else: NewName = Class
    End Select
End Function

' The event whose procedure a double click on it opens.
Public Function DefaultEvent(ByVal Class As String) As String
    Select Case LCase$(Class)
    Case "form", "mdiform": DefaultEvent = "Load"
    Case "usercontrol", "propertypage", "userdocument": DefaultEvent = "Initialize"
    Case "textbox", "combobox", "hscrollbar", "vscrollbar", "drivelistbox", "dirlistbox": DefaultEvent = "Change"
    Case "timer": DefaultEvent = "Timer"
    Case "data": DefaultEvent = "Validate"
    Case "ole": DefaultEvent = "Updated"
    Case "shape", "line": DefaultEvent = ""
    Case Else: DefaultEvent = "Click"
    End Select
End Function

' It has no window of its own: it lies below those that have one, and stands after them in the file.
Public Function IsLight(ByVal Class As String) As Boolean
    IsLight = InStr("|label|image|shape|line|", "|" & LCase$(Class) & "|") > 0
End Function

Public Function IsBox(ByVal Class As String) As Boolean
    IsBox = InStr("|form|mdiform|usercontrol|propertypage|userdocument|frame|picturebox|", "|" & LCase$(Class) & "|") > 0
End Function

Public Function IsRootClass(ByVal Class As String) As Boolean
    IsRootClass = InStr("|form|mdiform|usercontrol|propertypage|userdocument|", "|" & LCase$(Class) & "|") > 0
End Function

Public Function HasTab(ByVal Class As String) As Boolean
    HasTab = InStr("|timer|menu|image|shape|line|data|", "|" & LCase$(Class) & "|") = 0 And Not IsRootClass(Class)
End Function

' "VB.TextBox": TextBox; "" for one that is not VB's own.
Public Function OwnClass(ByVal Written As String) As String
    If LCase$(Left$(Written, 3)) = "vb." Then OwnClass = Mid$(Written, 4)
End Function

Private Function Sheet(ByVal Class As String) As String
    Select Case LCase$(Class)
    Case "form"
        Sheet = FORMED & DRAWN & FACE & "BorderStyle:FormBorder=2 ControlBox:b=1 Font:f KeyPreview:b=0 MaxButton:b=1 MDIChild:b=0 MinButton:b=1 NegotiateMenus:b=1 Palette:p " & _
            "PaletteMode:Palette=0 ShowInTaskbar:b=1 WhatsThisButton:b=0 "
    Case "mdiform": Sheet = FORMED & "AutoShowChildren:b=1 BackColor:c=&H8000000C& NegotiateToolbars:b=1 ScrollBars:b=1 "
    Case "checkbox": Sheet = WINDOWED & FACE & PUSHED & BOUND & "Alignment:Side2=0 Value:Check=0 "
    Case "optionbutton": Sheet = WINDOWED & FACE & PUSHED & "Alignment:Side2=0 Value:b=0 "
    Case "commandbutton": Sheet = WINDOWED & PUSHED & "BackColor:c=&H8000000F& Cancel:b=0 Default:b=0 "
    Case "textbox"
        Sheet = WINDOWED & PAPER & BOUND & LINKED & "Alignment:Side3=0 BorderStyle:Single=1 HideSelection:b=1 Locked:b=0 MaxLength:n=0 MultiLine:b=0 OLEDragMode:DragOle=0 OLEDropMode:Drop3=0 " & _
            "PasswordChar:s ScrollBars:Bars=0 Text:m "
    Case "combobox": Sheet = WINDOWED & PAPER & BOUND & "IntegralHeight:b=1 ItemData:d List:l Locked:b=0 OLEDragMode:DragOle=0 Sorted:b=0 Style:Combo=0 Text:s "
    Case "listbox": Sheet = WINDOWED & PAPER & BOUND & "Columns:n=0 IntegralHeight:b=1 ItemData:d List:l MultiSelect:Multi=0 OLEDragMode:DragOle=0 Sorted:b=0 Style:ListStyle=0 "
    Case "label"
        Sheet = LIGHT & FACE & BOUND & LINKED & "Alignment:Side3=0 Appearance:Flat3D=1 AutoSize:b=0 BackStyle:Back=1 BorderStyle:Single=0 Caption:s Font:f RightToLeft:b=0 TabIndex:n! UseMnemonic:b=1 " & _
            "WordWrap:b=0 "
    Case "image": Sheet = LIGHT & BOUND & "Appearance:Flat3D=1 BorderStyle:Single=0 OLEDragMode:DragOle=0 OLEDropMode:Drop3=0 Picture:p Stretch:b=0 "
    Case "shape"
        Sheet = "BackColor:c=&H80000005& BackStyle:Back=0 BorderColor:c=&H80000008& BorderStyle:LineStyle=1 BorderWidth:n=1 DrawMode:DrawMode=13 FillColor:c=&H00000000& FillStyle:FillStyle=1 " & _
            "Height:t! Index:x Left:t! Shape:Shape=0 Tag:s Top:t! Visible:b=1 Width:t! "
    Case "line": Sheet = "BorderColor:c=&H80000008& BorderStyle:LineStyle=1 BorderWidth:n=1 DrawMode:DrawMode=13 Index:x Tag:s Visible:b=1 X1:t! X2:t! Y1:t! Y2:t! "
    Case "frame"
        Sheet = "Appearance:Flat3D=1 BorderStyle:Single=1 Caption:s ClipControls:b=1 DragIcon:p DragMode:DragMode=0 Enabled:b=1 Font:f Height:t! HelpContextID:n=0 Index:x Left:t! MouseIcon:p " & _
            "MousePointer:Pointer=0 OLEDropMode:Drop2=0 RightToLeft:b=0 TabIndex:n! Tag:s ToolTipText:s Top:t! Visible:b=1 WhatsThisHelpID:n=0 Width:t! " & FACE
    Case "picturebox": Sheet = WINDOWED & FACE & DRAWN & BOUND & LINKED & "Align:Edge=0 AutoSize:b=0 BorderStyle:Single=1 Negotiate:b=0 OLEDragMode:DragOle=0 OLEDropMode:Drop3=0 Picture:p "
    Case "hscrollbar", "vscrollbar"
        Sheet = "CausesValidation:b=1 DragIcon:p DragMode:DragMode=0 Enabled:b=1 Height:t! HelpContextID:n=0 Index:x LargeChange:n=1 Left:t! Max:n=32767 Min:n=0 MouseIcon:p MousePointer:Pointer=0 " & _
            "RightToLeft:b=0 SmallChange:n=1 TabIndex:n! TabStop:b=1 Tag:s Top:t! Value:n=0 Visible:b=1 WhatsThisHelpID:n=0 Width:t! "
    Case "timer": Sheet = "Enabled:b=1 Index:x Interval:n=0 Left:t! Tag:s Top:t! "
    Case "drivelistbox": Sheet = Replace(WINDOWED, "RightToLeft:b=0 ", "") & PAPER
    Case "dirlistbox": Sheet = Replace(WINDOWED, "RightToLeft:b=0 ", "") & PAPER & "OLEDragMode:DragOle=0 "
    Case "filelistbox": Sheet = Replace(WINDOWED, "RightToLeft:b=0 ", "") & PAPER & "Archive:b=1 Hidden:b=0 MultiSelect:Multi=0 Normal:b=1 OLEDragMode:DragOle=0 Pattern:s=""*.*"" ReadOnly:b=1 System:b=0 "
    Case "data"
        Sheet = LIGHT & PAPER & "Align:Edge=0 Appearance:Flat3D=1 BOFAction:Bof=0 Caption:s Connect:s! DatabaseName:s! DefaultCursorType:Cursor=0! DefaultType:Engine=2! EOFAction:Eof=0 Exclusive:b=0! " & _
            "Font:f Options:n=0! ReadOnly:b=0! RecordsetType:Records=1! RecordSource:s! RightToLeft:b=0 "
    Case "ole"
        Sheet = "Appearance:Flat3D=1 AutoActivate:Activate=2 AutoVerbMenu:b=1 BackColor:c=&H80000005& BackStyle:Back=1 BorderStyle:Single=1 CausesValidation:b=1 Class:s " & BOUND & "DisplayType:Display=0 " & _
            "DragIcon:p DragMode:DragMode=0 Enabled:b=1 Height:t! HelpContextID:n=0 HostName:s Index:x Left:t! MiscFlags:n=0 MouseIcon:p MousePointer:Pointer=0 OLEDropAllowed:b=0 OLETypeAllowed:OleType=2 " & _
            "SizeMode:SizeMode=0 SourceDoc:s SourceItem:s TabIndex:n! TabStop:b=1 Tag:s Top:t! UpdateOptions:Update=0 Visible:b=1 WhatsThisHelpID:n=0 Width:t! OleObjectBlob:o "
    Case "menu": Sheet = "Caption:s! Checked:b=0 Enabled:b=1 HelpContextID:n=0 Index:x NegotiatePosition:Negotiate=0 Shortcut:k Tag:s Visible:b=1 WindowList:b=0 "
    Case "usercontrol"
        Sheet = DRAWN & FACE & "AccessKeys:s Alignable:b=0 Appearance:Flat3D=1 BackStyle:Back=1 BorderStyle:Single=0 CanGetFocus:b=1 ClientHeight:t! ClientLeft:t! ClientTop:t! ClientWidth:t! " & _
            "ClipBehavior:Clip=1 ControlContainer:b=0 DataBindingBehavior:Binding=0 DataSourceBehavior:Source=0 DefaultCancel:b=0 EditAtDesignTime:b=0 Enabled:b=1 Font:f ForwardFocus:b=0 Height:t " & _
            "HitBehavior:Hit=1 InvisibleAtRuntime:b=0 KeyPreview:b=0 LockControls:b=0 MaskColor:c=&H8000000F& MaskPicture:p MouseIcon:p MousePointer:Pointer=0 OLEDropMode:Drop2=0 Palette:p " & _
            "PaletteMode:PaletteOf=3 Picture:p PropertyPages:g RightToLeft:b=0 ToolboxBitmap:p Width:t Windowless:b=0 "
    Case "propertypage"
        Sheet = DRAWN & FACE & "Appearance:Flat3D=1 Caption:s ClientHeight:t! ClientLeft:t! ClientTop:t! ClientWidth:t! Font:f Height:t HelpContextID:n=0 KeyPreview:b=0 LockControls:b=0 " & _
            "MouseIcon:p MousePointer:Pointer=0 OLEDropMode:Drop2=0 Palette:p PaletteMode:Palette=0 Picture:p RightToLeft:b=0 Width:t "
    Case "userdocument"
        Sheet = DRAWN & FACE & "Appearance:Flat3D=1 ClientHeight:t! ClientLeft:t! ClientTop:t! ClientWidth:t! ContinuousScroll:b=1 Font:f Height:t HScrollSmallChange:n! KeyPreview:b=0 " & _
            "LockControls:b=0 MouseIcon:p MousePointer:Pointer=0 OLEDropMode:Drop2=0 Palette:p PaletteMode:PaletteOf=3 Picture:p RightToLeft:b=0 ScrollBars:Bars=3 " & _
            "VScrollSmallChange:n! Width:t "
    Case "font": Sheet = "Name:s! Size:t! Charset:n! Weight:n! Underline:b=0! Italic:b=0! Strikethrough:b=0! "
    Case Else
        ' a control of a library or of the project: what every control on a form has (its own properties are not known here)
        Sheet = "Align:Edge=0 Cancel:b=0 CausesValidation:b=1 DataField:s DataMember:s DataSource:q Default:b=0 DragIcon:p DragMode:DragMode=0 Height:t! HelpContextID:n=0 Index:x Left:t! TabIndex:n! " & _
            "TabStop:b=1 Tag:s ToolTipText:s Top:t! Visible:b=1 WhatsThisHelpID:n=0 Width:t! "
    End Select
End Function

' The names of the values, as VB6's Properties window shows them and as its files say them after the number.
Public Function ValuesOf(ByVal Name As String) As String
    Select Case Name
    Case "Flat3D": ValuesOf = "0 - Flat|1 - 3D"
    Case "DragMode": ValuesOf = "0 - Manual|1 - Automatic"
    Case "DragOle": ValuesOf = "0 - Manual|1 - Automatic"
    Case "Drop2": ValuesOf = "0 - None|1 - Manual"
    Case "Drop3": ValuesOf = "0 - None|1 - Manual|2 - Automatic"
    Case "Pointer"
        ValuesOf = "0 - Default|1 - Arrow|2 - Cross|3 - I-Beam|4 - Icon|5 - Size|6 - Size NE SW|7 - Size N S|8 - Size NW SE|9 - Size W E|10 - Up Arrow|11 - Hourglass|12 - No Drop|" & _
            "13 - Arrow and Hourglass|14 - Arrow and Question|15 - Size All|99 - Custom"
    Case "LinkMode": ValuesOf = "0 - None|1 - Automatic|2 - Manual|3 - Notify"
    Case "LinkForm": ValuesOf = "0 - None|1 - Source"
    Case "DrawMode"
        ValuesOf = "1 - Blackness|2 - Not Merge Pen|3 - Mask Not Pen|4 - Not Copy Pen|5 - Mask Pen Not|6 - Invert|7 - Xor Pen|8 - Not Mask Pen|9 - Mask Pen|10 - Not Xor Pen|11 - Nop|" & _
            "12 - Merge Not Pen|13 - Copy Pen|14 - Merge Pen Not|15 - Merge Pen|16 - Whiteness"
    Case "DrawStyle": ValuesOf = "0 - Solid|1 - Dash|2 - Dot|3 - Dash-Dot|4 - Dash-Dot-Dot|5 - Transparent|6 - Inside Solid"
    Case "LineStyle": ValuesOf = "0 - Transparent|1 - Solid|2 - Dash|3 - Dot|4 - Dash-Dot|5 - Dash-Dot-Dot|6 - Inside Solid"
    Case "FillStyle": ValuesOf = "0 - Solid|1 - Transparent|2 - Horizontal Line|3 - Vertical Line|4 - Upward Diagonal|5 - Downward Diagonal|6 - Cross|7 - Diagonal Cross"
    Case "ScaleMode": ValuesOf = "0 - User|1 - Twip|2 - Point|3 - Pixel|4 - Character|5 - Inch|6 - Millimeter|7 - Centimeter"
    Case "ButtonStyle": ValuesOf = "0 - Standard|1 - Graphical"
    Case "StartUp": ValuesOf = "0 - Manual|1 - CenterOwner|2 - CenterScreen|3 - Windows Default"
    Case "State": ValuesOf = "0 - Normal|1 - Minimized|2 - Maximized"
    Case "FormBorder": ValuesOf = "0 - None|1 - Fixed Single|2 - Sizable|3 - Fixed Dialog|4 - Fixed ToolWindow|5 - Sizable ToolWindow"
    Case "Palette": ValuesOf = "0 - Halftone|1 - UseZOrder|2 - Custom"
    Case "PaletteOf": ValuesOf = "0 - Halftone|1 - UseZOrder|2 - Custom|3 - Container|4 - None"
    Case "Side2": ValuesOf = "0 - Left Justify|1 - Right Justify"
    Case "Side3": ValuesOf = "0 - Left Justify|1 - Right Justify|2 - Center"
    Case "Check": ValuesOf = "0 - Unchecked|1 - Checked|2 - Grayed"
    Case "Single": ValuesOf = "0 - None|1 - Fixed Single"
    Case "Bars": ValuesOf = "0 - None|1 - Horizontal|2 - Vertical|3 - Both"
    Case "Combo": ValuesOf = "0 - Dropdown Combo|1 - Simple Combo|2 - Dropdown List"
    Case "Multi": ValuesOf = "0 - None|1 - Simple|2 - Extended"
    Case "ListStyle": ValuesOf = "0 - Standard|1 - Checkbox"
    Case "Back": ValuesOf = "0 - Transparent|1 - Opaque"
    Case "Shape": ValuesOf = "0 - Rectangle|1 - Square|2 - Oval|3 - Circle|4 - Rounded Rectangle|5 - Rounded Square"
    Case "Edge": ValuesOf = "0 - None|1 - Align Top|2 - Align Bottom|3 - Align Left|4 - Align Right"
    Case "Bof": ValuesOf = "0 - Move First|1 - BOF"
    Case "Eof": ValuesOf = "0 - Move Last|1 - EOF|2 - Add New"
    Case "Cursor": ValuesOf = "0 - DefaultCursor|1 - ODBCCursor|2 - ServerSideCursor"
    Case "Engine": ValuesOf = "1 - UseODBC|2 - UseJet"
    Case "Records": ValuesOf = "0 - Table|1 - Dynaset|2 - Snapshot"
    Case "Activate": ValuesOf = "0 - Manual|1 - GetFocus|2 - DoubleClick|3 - Automatic"
    Case "Display": ValuesOf = "0 - Content|1 - Icon"
    Case "OleType": ValuesOf = "0 - Linked|1 - Embedded|2 - Either"
    Case "SizeMode": ValuesOf = "0 - Clip|1 - Stretch|2 - AutoSize|3 - Zoom"
    Case "Update": ValuesOf = "0 - Automatic|1 - Frozen|2 - Manual"
    Case "Negotiate": ValuesOf = "0 - None|1 - Left|2 - Middle|3 - Right"
    Case "Clip": ValuesOf = "0 - None|1 - Use Region"
    Case "Hit": ValuesOf = "0 - None|1 - Use Region|2 - Use Paint"
    Case "Binding": ValuesOf = "0 - vbNone|1 - vbSimpleBound|2 - vbComplexBound"
    Case "Source": ValuesOf = "0 - vbNone|1 - vbDataSource"
    Case "PageSize": ValuesOf = "0 - Custom|1 - Small|2 - Large"
    End Select
End Function

' The own properties of a control of the project or of a library (CodeModel.SheetOf), a line for each: name, kind, values, page, category, description, a
' Tab between them. Its book has them beside what every control on a form has.
Public Sub PutSheet(ByVal Class As String, ByVal Rows As String)
    Dim b As Long, all As Long, w() As String, v() As String, k As Long, one As PropInfo
    all = BookOf("*")
    b = BookOf(Class)
    mBooks(b).IsPut = True
    mBooks(b).Count = mBooks(all).Count
    mBooks(b).Props = mBooks(all).Props
    w = Split(Rows, vbLf)
    ReDim Preserve mBooks(b).Props(0 To mBooks(b).Count + UBound(w) + 1)
    For k = 0 To UBound(w)
        v = Split(w(k) & String$(5, vbTab), vbTab)
        If v(0) <> "" Then
            one.Name = v(0): one.Kind = Val(v(1)): one.Values = v(2): one.Page = v(3): one.Group = v(4): one.Note = v(5)
            one.Default = "": one.IsOwn = True: one.Always = True
            PutProp b, one
        End If
    Next
End Sub

Public Function HasSheet(ByVal Class As String) As Boolean
    Dim k As Long
    Class = LCase$(Class)
    For k = 0 To mBookCount - 1
        If mBooks(k).Name = Class Then HasSheet = mBooks(k).IsPut: Exit Function
    Next
End Function

' The code of the controls may be another one now.
Public Sub ForgetSheets()
    Dim k As Long
    For k = 0 To mBookCount - 1
        mBooks(k).IsPut = False
    Next
End Sub

' The name of the book for a control of the class: TextBox, Project1.Meter, or * for one that is not VB's and not known.
Public Function BookName(ByVal It As FormItem) As String
    BookName = It.OwnClass1
    If BookName = "" Then If HasSheet(It.Class) Then BookName = It.Class Else BookName = "*"
End Function

' In the order of the alphabet; a later one of the same name counts (TextBox: OLEDropMode).
Private Sub PutProp(ByVal B As Long, ByRef One As PropInfo)
    Dim i As Long, p As Long, c As Long
    For i = 0 To mBooks(B).Count - 1
        c = StrComp(mBooks(B).Props(i).Name, One.Name, vbTextCompare)
        If c = 0 Then mBooks(B).Props(i) = One: Exit Sub
        If c > 0 Then Exit For
    Next
    For p = mBooks(B).Count To i + 1 Step -1
        mBooks(B).Props(p) = mBooks(B).Props(p - 1)
    Next
    mBooks(B).Props(i) = One
    mBooks(B).Count = mBooks(B).Count + 1
End Sub

' The number of the class's book, made the first time.
Private Function BookOf(ByVal Class As String) As Long
    Dim w() As String, k As Long, p As Long, s As String
    Dim one As PropInfo
    Class = LCase$(Class)
    For k = 0 To mBookCount - 1
        If mBooks(k).Name = Class Then BookOf = k: Exit Function
    Next
    If mBookCount = 0 Then ReDim mBooks(0 To 31)
    If mBookCount > UBound(mBooks) Then ReDim Preserve mBooks(0 To mBookCount * 2)
    BookOf = mBookCount
    mBookCount = mBookCount + 1
    mBooks(BookOf).Name = Class
    w = Split(Trim$(Sheet(Class)), " ")
    ReDim mBooks(BookOf).Props(0 To UBound(w) + 1)
    For k = 0 To UBound(w)
        p = InStr(w(k), ":")
        one.Name = Left$(w(k), p - 1)
        s = Mid$(w(k), p + 1)
        one.Always = (Right$(s, 1) = "!")
        If one.Always Then s = Left$(s, Len(s) - 1)
        one.Default = ""
        p = InStr(s, "=")
        If p > 0 Then one.Default = Mid$(s, p + 1): s = Left$(s, p - 1)
        one.Values = ""
        Select Case s
        Case "s": one.Kind = PK_TEXT: If one.Default = "" Then one.Default = """"""
        Case "m": one.Kind = PK_LINES: one.Default = """"""
        Case "n": one.Kind = PK_NUMBER
        Case "t": one.Kind = PK_SIZE
        Case "b": one.Kind = PK_FLAG: If one.Default = "1" Then one.Default = "-1"
        Case "c": one.Kind = PK_COLOR
        Case "f": one.Kind = PK_FONT
        Case "p": one.Kind = PK_PICTURE
        Case "l": one.Kind = PK_ITEMS
        Case "d": one.Kind = PK_DATA
        Case "x": one.Kind = PK_INDEX
        Case "k": one.Kind = PK_KEYS
        Case "q": one.Kind = PK_SOURCE: one.Default = """"""
        Case "g": one.Kind = PK_PAGES
        Case "o": one.Kind = IIf(one.Name = "DataFormat", PK_FORMAT, PK_OTHER)
        Case Else: one.Kind = PK_CHOICE: one.Values = ValuesOf(s)
        End Select
        PutProp BookOf, one
    Next
End Function

Public Function PropCount(ByVal Class As String) As Long
    PropCount = mBooks(BookOf(Class)).Count
End Function

Public Function PropAt(ByVal Class As String, ByVal Index As Long) As PropInfo
    PropAt = mBooks(BookOf(Class)).Props(Index)
End Function

' False: the class has no such property (or it is not known here).
Public Function FindProp(ByVal Class As String, ByVal Name As String, ByRef Info As PropInfo) As Boolean
    Dim b As Long, lo As Long, hi As Long, k As Long, c As Long
    b = BookOf(Class)
    hi = mBooks(b).Count - 1
    Do While lo <= hi
        k = (lo + hi) \ 2
        c = StrComp(mBooks(b).Props(k).Name, Name, vbTextCompare)
        If c = 0 Then Info = mBooks(b).Props(k): FindProp = True: Exit Function
        If c < 0 Then lo = k + 1 Else hi = k - 1
    Loop
End Function

' The name of the value Number in Values: "3 - Pixel" gives Pixel.
Public Function ValueName(ByVal Values As String, ByVal Number As Long) As String
    Dim p As Long, s As String
    s = "|" & Values & "|"
    p = InStr(s, "|" & Number & " - ")
    If p = 0 Then Exit Function
    p = p + Len(CStr(Number)) + 4
    ValueName = Mid$(s, p, InStr(p, s, "|") - p)
End Function

' ---------------------------------------------------------------- groups and explanations for the Properties window

Public Function GroupOf(ByVal Name As String) As String
    Select Case LCase$(Name)
    Case "appearance", "backcolor", "backstyle", "bordercolor", "borderstyle", "borderwidth", "caption", "fillcolor", "fillstyle", "forecolor", "palette", "picture", "disabledpicture", "downpicture", _
        "maskcolor", "usemaskcolor", "shape", "alignment", "text", "columns", "controlbox", "maxbutton", "minbutton", "displaytype", "sizemode", "maskpicture", "toolboxbitmap"
        GroupOf = "Appearance"
    Case "font", "fonttransparent": GroupOf = "Font"
    Case "left", "top", "width", "height", "startupposition", "moveable", "x1", "x2", "y1", "y2", "align", "standardsize": GroupOf = "Position"
    Case "scaleleft", "scaletop", "scalewidth", "scaleheight", "scalemode": GroupOf = "Scale"
    Case "datafield", "dataformat", "datamember", "datasource", "connect", "databasename", "recordsource", "exclusive", "readonly", "recordsettype", "defaulttype", "defaultcursortype", "options", _
        "bofaction", "eofaction", "databindingbehavior", "datasourcebehavior"
        GroupOf = "Data"
    Case "linkitem", "linkmode", "linktimeout", "linktopic": GroupOf = "DDE"
    Case "list", "itemdata", "sorted", "style": GroupOf = "List"
    Case "(name)", "index", "tag", "helpcontextid", "icon", "keypreview", "mdichild", "mouseicon", "mousepointer", "negotiatemenus", "showintaskbar", "tooltiptext", "whatsthisbutton", "whatsthishelp", _
        "whatsthishelpid", "windowstate", "cancel", "default", "class", "hostname", "miscflags", "sourcedoc", "sourceitem", "propertypages", "accesskeys", "shortcut", "negotiate"
        GroupOf = "Misc"
    Case Else: GroupOf = "Behavior"
    End Select
End Function

' One sentence for the foot of the Properties window.
Public Function Explained(ByVal Class As String, ByVal Name As String) As String
    Dim s As String
    Select Case LCase$(Name)
    Case "(name)": s = "The name that the code uses for this object."
    Case "accesskeys": s = "The letters that with Alt give the control the focus."
    Case "align": s = "The edge of the form that the control keeps to, taking its whole length."
    Case "alignable": s = "Whether the control has the property Align on a form."
    Case "alignment": s = IIf(LCase$(Class) = "checkbox" Or LCase$(Class) = "optionbutton", "The side of the text that the box stands on.", "Where the text stands between the left and the right edge.")
    Case "appearance": s = "Whether edges are drawn raised and sunken (3D) or flat."
    Case "archive", "hidden", "normal", "readonly", "system": s = IIf(LCase$(Class) = "data", "Whether the database is opened for reading only.", "Whether the list shows files with this attribute.")
    Case "autoactivate": s = "How the user starts the object: by the focus, a double click, or only from code."
    Case "autoredraw": s = "Whether what is drawn is kept in a picture and comes back by itself."
    Case "autoshowchildren": s = "Whether an MDI child is shown when it is loaded."
    Case "autosize": s = "Whether the control takes the size of what it shows."
    Case "autoverbmenu": s = "Whether a right click shows the object's commands."
    Case "backcolor": s = "The colour behind the text and the drawings."
    Case "backstyle": s = "Whether the background is filled with BackColor or what lies behind shows through."
    Case "bofaction": s = "What the control does when the user goes back from the first record."
    Case "bordercolor": s = "The colour of the line."
    Case "borderstyle": s = IIf(LCase$(Class) = "form", "The kind of frame the window has, and whether the user can size it.", IIf(LCase$(Class) = "line" Or LCase$(Class) = "shape", "How the line is drawn.", "The edge around the control."))
    Case "borderwidth": s = "How thick the line is, in pixels."
    Case "cancel": s = "Whether the Esc key presses this button."
    Case "caption": s = "The text shown. A letter after & can be pressed with Alt."
    Case "causesvalidation": s = "Whether the control that had the focus gets its Validate event first."
    Case "checked": s = "Whether the menu item has a check mark."
    Case "class": s = "The kind of object in the container."
    Case "clipcontrols": s = "Whether drawing in Paint leaves out the places of the controls."
    Case "columns": s = "0: one column that scrolls down. More: so many columns that scroll sideways."
    Case "connect": s = "The kind of database."
    Case "controlbox": s = "Whether the title bar has a menu and a close button."
    Case "databasename": s = "The file of the database."
    Case "datafield": s = "The field of the record that the control shows."
    Case "dataformat": s = "How the value of the field is shown."
    Case "datamember": s = "The part of the data source."
    Case "datasource": s = "The Data control, or other source, that the record comes from."
    Case "default": s = "Whether the Enter key presses this button."
    Case "defaultcursortype": s = "The kind of cursor for a connection by ODBC."
    Case "defaulttype": s = "The engine that opens the database."
    Case "disabledpicture": s = "The picture while the control is disabled."
    Case "displaytype": s = "Whether the object shows its content or an icon."
    Case "downpicture": s = "The picture while the button is pressed."
    Case "dragicon": s = "The picture at the mouse while the control is dragged."
    Case "dragmode": s = "Whether a press of the mouse begins to drag the control."
    Case "drawmode": s = "How the colour of a drawing is mixed with what was there."
    Case "drawstyle": s = "The kind of line that the drawing methods make."
    Case "drawwidth": s = "How thick the lines of the drawing methods are, in pixels."
    Case "enabled": s = IIf(LCase$(Class) = "timer", "Whether the timer runs.", "Whether the user can work with it.")
    Case "eofaction": s = "What the control does when the user goes on from the last record."
    Case "exclusive": s = "Whether nobody else can open the database meanwhile."
    Case "fillcolor": s = "The colour that figures are filled with."
    Case "fillstyle": s = "The pattern that figures are filled with."
    Case "font": s = "The font of the text."
    Case "fonttransparent": s = "Whether what lies behind printed text can be seen."
    Case "forecolor": s = "The colour of the text and the drawings."
    Case "hasdc": s = "Whether the window has a device context of its own."
    Case "height": s = "How high it is."
    Case "helpcontextid": s = "The number of its topic in the help file."
    Case "hideselection": s = "Whether the selection is hidden while the control does not have the focus."
    Case "hostname": s = "The name that the object's program shows for this one."
    Case "icon": s = "The icon of the window."
    Case "index": s = "The number of the control in its control array; empty when it belongs to none."
    Case "integralheight": s = "Whether the list takes a height that shows whole lines only."
    Case "interval": s = "The thousandths of a second between two Timer events; 0 stops it."
    Case "itemdata": s = "A number for each line of the list."
    Case "keypreview": s = "Whether the form gets the keys before the control that has the focus."
    Case "largechange": s = "How far a click beside the thumb goes."
    Case "left": s = "The distance from the left edge of what it stands on."
    Case "linkitem", "linkmode", "linktimeout", "linktopic": s = "For a DDE conversation with another program (Windows)."
    Case "list": s = "The lines of the list. Ctrl+Enter begins a new one."
    Case "locked": s = "Whether the user can read the text but not change it."
    Case "maskcolor": s = "The colour of the pictures that is not drawn when UseMaskColor is True."
    Case "max": s = "The value at the right or lower end."
    Case "maxbutton": s = "Whether the title bar has a button that makes the window as large as the screen."
    Case "maxlength": s = "The most letters that can be typed; 0: no limit."
    Case "mdichild": s = "Whether the form stands inside the program's MDI form."
    Case "min": s = "The value at the left or upper end."
    Case "minbutton": s = "Whether the title bar has a button that puts the window away."
    Case "miscflags": s = "Special behaviour of the container."
    Case "mouseicon": s = "The mouse pointer when MousePointer is 99 - Custom."
    Case "mousepointer": s = "The mouse pointer over it."
    Case "moveable": s = "Whether the user can move the window."
    Case "multiline": s = "Whether the text can have several lines."
    Case "multiselect": s = "Whether several lines of the list can be chosen, and how."
    Case "negotiate", "negotiatemenus", "negotiatetoolbars", "negotiateposition": s = "Whether it shares the place of menus and toolbars with an active object."
    Case "oledragmode": s = "Whether the control begins a drag to other programs by itself."
    Case "oledropallowed": s = "Whether an object can be dropped on the container."
    Case "oledropmode": s = "What happens with data dropped from other programs."
    Case "oletypeallowed": s = "Whether the container holds embedded objects, links, or either."
    Case "options": s = "Options for opening the records."
    Case "palette": s = "The picture with the palette for screens of 256 colours."
    Case "palettemode": s = "Whose palette counts on screens of 256 colours."
    Case "passwordchar": s = "The letter shown in place of each one that is typed."
    Case "pattern": s = "Which files are shown, such as *.txt;*.doc."
    Case "picture": s = "The picture that is shown."
    Case "recordsettype": s = "The kind of record set."
    Case "recordsource": s = "The table, query or SQL text that the records come from."
    Case "righttoleft": s = "Whether text and scroll bars run from right to left."
    Case "scaleheight": s = "How high the inside is, in units of ScaleMode."
    Case "scaleleft": s = "The X of the left edge inside."
    Case "scalemode": s = "The unit of all places and sizes inside."
    Case "scaletop": s = "The Y of the upper edge inside."
    Case "scalewidth": s = "How wide the inside is, in units of ScaleMode."
    Case "scrollbars": s = IIf(LCase$(Class) = "mdiform", "Whether the form gets scroll bars when children lie outside it.", "Which scroll bars it has.")
    Case "shape": s = "The figure."
    Case "shortcut": s = "The keys that choose the item."
    Case "showintaskbar": s = "Whether the window has a button on the taskbar."
    Case "sizemode": s = "How the object is fitted into the container."
    Case "smallchange": s = "How far a click on an arrow goes."
    Case "sorted": s = "Whether the lines are kept in the order of the alphabet."
    Case "sourcedoc": s = "The file that the object is made from."
    Case "sourceitem": s = "The part of the file that is linked."
    Case "startupposition": s = "Where the window stands when it is shown for the first time."
    Case "stretch": s = "Whether the picture takes the size of the control."
    Case "style": s = "The kind of control and how it works."
    Case "tabindex": s = "Its place in the order of the Tab key."
    Case "tabstop": s = "Whether the Tab key goes to it."
    Case "tag": s = "A text for your own use."
    Case "text": s = "The text in the control."
    Case "tooltiptext": s = "The text shown when the mouse rests on it."
    Case "top": s = "The distance from the upper edge of what it stands on."
    Case "updateoptions": s = "When a linked object is brought up to date."
    Case "usemaskcolor": s = "Whether MaskColor is left out of the pictures."
    Case "usemnemonic": s = "Whether & in the caption makes a letter for Alt."
    Case "value": s = "Its value."
    Case "visible": s = "Whether it can be seen when the program runs."
    Case "whatsthisbutton": s = "Whether the title bar has a question mark for help."
    Case "whatsthishelp": s = "Whether help is shown in a small window at the control."
    Case "whatsthishelpid": s = "The number of its topic for help in a small window."
    Case "width": s = "How wide it is."
    Case "windowlist": s = "Whether the menu lists the open MDI children."
    Case "windowstate": s = "Whether the window begins normal, minimized or maximized."
    Case "wordwrap": s = "Whether the label with AutoSize grows down instead of to the right."
    Case "cangetfocus": s = "Whether the control can get the focus."
    Case "clipbehavior": s = "Whether drawing is cut off at the edge of the region that MaskPicture gives."
    Case "continuousscroll": s = "Whether the document moves while the thumb of the scroll bar is dragged."
    Case "controlcontainer": s = "Whether other controls can be put on the control where it is used."
    Case "databindingbehavior": s = "Whether the control can show data: one field, or a whole set of records."
    Case "datasourcebehavior": s = "Whether the control can give data to others."
    Case "defaultcancel": s = "Whether the control has the properties Default and Cancel on a form."
    Case "editatdesigntime": s = "Whether the control can be used in the designer (Edit in its menu)."
    Case "forwardfocus": s = "Whether the focus goes on to the next control when the access key is pressed."
    Case "hitbehavior": s = "What counts as the control for the mouse when BackStyle is Transparent."
    Case "hscrollsmallchange": s = "How far a click on an arrow of the horizontal scroll bar goes."
    Case "invisibleatruntime": s = "Whether the control is seen in the designer only, as a Timer is."
    Case "maskpicture": s = "The picture that gives the control its shape when BackStyle is Transparent."
    Case "propertypages": s = "The property pages of the control and their order."
    Case "public": s = "Whether other programs can use the control."
    Case "toolboxbitmap": s = "The picture for the toolbox, 16 x 15 dots."
    Case "vscrollsmallchange": s = "How far a click on an arrow of the vertical scroll bar goes."
    Case "windowless": s = "Whether the control works without a window of its own."
    Case "x1", "x2": s = "The X of an end of the line."
    Case "y1", "y2": s = "The Y of an end of the line."
    End Select
    Explained = s
End Function

' The colours of the system, as VB6's list has them: "name" for &H800000nn&, nn from 0.
Public Function SystemColors() As String
    SystemColors = "Scroll Bars|Desktop|Active Title Bar|Inactive Title Bar|Menu Bar|Window Background|Window Frame|Menu Text|Window Text|Active Title Bar Text|Active Border|Inactive Border|" & _
        "Application Workspace|Highlight|Highlight Text|Button Face|Button Shadow|Disabled Text|Button Text|Inactive Title Bar Text|Button Highlight|Button Dark Shadow|Button Light Shadow|ToolTip Text|ToolTip"
End Function

' ---------------------------------------------------------------- the keys of menus

' All that a menu can have, as VB6's list shows them, "|" between them.
Public Function AllKeys() As String
    Dim k As Long, s As String, h As Variant
    s = "(None)"
    For k = 0 To 25: s = s & "|Ctrl+" & Chr$(65 + k): Next
    For Each h In Array("", "Ctrl+", "Shift+", "Shift+Ctrl+")
        For k = 1 To 12
            If k <> 10 Then s = s & "|" & h & "F" & k
        Next
    Next
    AllKeys = s & "|Ctrl+Ins|Shift+Ins|Del|Shift+Del|Alt+Bksp"
End Function

' "Shift+Ctrl+F2" of "+^{F2}", as a form's file has it.
Public Function KeysShown(ByVal Keys As String) As String
    Dim h As Long
    If Keys = "" Then KeysShown = "(None)": Exit Function
    Do While Len(Keys) > 1 And InStr("+^%", Left$(Keys, 1)) > 0
        h = h Or Choose(InStr("+^%", Left$(Keys, 1)), 1, 2, 4)
        Keys = Mid$(Keys, 2)
    Loop
    KeysShown = IIf((h And 4) <> 0, "Alt+", "") & IIf((h And 1) <> 0, "Shift+", "") & IIf((h And 2) <> 0, "Ctrl+", "")
    Select Case UCase$(Left$(Keys, 4))
    Case "{INS": KeysShown = KeysShown & "Ins"
    Case "{DEL": KeysShown = KeysShown & "Del"
    Case "{BKS", "{BS}", "{BAC": KeysShown = KeysShown & "Bksp"
    Case Else: KeysShown = KeysShown & UCase$(Replace(Replace(Keys, "{", ""), "}", ""))
    End Select
End Function

' And back; "" for "(None)" and for keys that a menu cannot have.
Public Function KeysFile(ByVal Shown As String) As String
    Dim w() As String, k As Long, s As String
    w = Split(AllKeys(), "|")
    For k = 1 To UBound(w)
        If StrComp(w(k), Replace(Shown, " ", ""), vbTextCompare) = 0 Then s = w(k): Exit For
    Next
    If s = "" Then Exit Function
    If InStr(s, "Alt+") > 0 Then KeysFile = "%"
    If InStr(s, "Shift+") > 0 Then KeysFile = KeysFile & "+"
    If InStr(s, "Ctrl+") > 0 Then KeysFile = KeysFile & "^"
    s = Mid$(s, InStrRev(s, "+") + 1)
    Select Case s
    Case "Ins": s = "{INSERT}"
    Case "Del", "Bksp": s = "{" & UCase$(s) & "}"
    Case Else: If Len(s) > 1 Then s = "{" & s & "}"
    End Select
    KeysFile = KeysFile & s
End Function
