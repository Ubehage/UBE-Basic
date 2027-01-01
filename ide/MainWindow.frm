VERSION 5.00
Begin VB.Form MainWindow
   Caption         =   "UBE"
   ClientHeight    =   11400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   16800
   Icon            =   "MainWindow.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   760
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1120
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Ticker
      Interval        =   40
      Left            =   600
      Top             =   3000
   End
   Begin VB.Timer Quick
      Interval        =   100
      Left            =   900
      Top             =   3000
   End
   Begin VB.Timer Upper
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1200
      Top             =   3000
   End
   Begin VB.PictureBox ToolPad 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   225
      Left            =   0
      MousePointer    =   1  'Arrow
      ScaleHeight     =   15
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   90
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox Status
      Align           =   0  'None
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   330
      Left            =   0
      MousePointer    =   1  'Arrow
      ScaleHeight     =   22
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1120
      TabStop         =   0   'False
      Top             =   11000
      Width           =   16800
   End
   Begin UBEIde.ToolStrip Tools1
      Height          =   1500
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.TabRow Tabs
      Height          =   1500
      Index           =   0
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.TabRow Tabs
      Height          =   1500
      Index           =   1
      Left            =   0
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin VB.PictureBox Bare
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   1500
      Index           =   0
      Left            =   0
      MousePointer    =   1  'Arrow
      TabIndex        =   91
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   3000
   End
   Begin VB.PictureBox Bare
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   1500
      Index           =   1
      Left            =   0
      MousePointer    =   1  'Arrow
      TabIndex        =   92
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   3000
   End
   Begin UBEIde.CodeBox Code
      Height          =   1500
      Index           =   0
      Left            =   0
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.CodeBox Code
      Height          =   1500
      Index           =   1
      Left            =   0
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.FormatCase Formats
      Height          =   300
      Left            =   0
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   0
      Width           =   300
   End
   Begin UBEIde.FormBox Stage
      Height          =   1500
      Index           =   0
      Left            =   0
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   3000
   End
   Begin UBEIde.FormBox Stage
      Height          =   1500
      Index           =   1
      Left            =   0
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   3000
   End
   Begin UBEIde.ToolPane Tools2
      Height          =   1500
      Left            =   0
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1050
   End
   Begin UBEIde.ListPane ProjectList
      Height          =   1500
      Left            =   0
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.PropPane PropertyList
      Height          =   1500
      Left            =   0
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.TabRow LowTabs
      Height          =   1500
      Index           =   0
      Left            =   0
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.TabRow LowTabs
      Height          =   1500
      Index           =   1
      Left            =   0
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.ListPane ErrorList
      Height          =   1500
      Left            =   0
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.CodeBox Immediate
      Height          =   1500
      Left            =   0
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.ListPane LocalList
      Height          =   1500
      Left            =   0
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.ListPane WatchList
      Height          =   1500
      Left            =   0
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin UBEIde.ListPane CallList
      Height          =   1500
      Left            =   0
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin VB.Menu MenuFile
      Caption         =   "&File"
      Begin VB.Menu FileDo
         Caption         =   "&New Project..."
         Index           =   0
         Shortcut        =   ^N
         Tag             =   "new"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Open Project..."
         Index           =   1
         Shortcut        =   ^O
         Tag             =   "open"
      End
      Begin VB.Menu FileDo
         Caption         =   "A&dd Project..."
         Index           =   2
         Tag             =   "addproject"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Remove Project"
         Index           =   3
         Tag             =   "removeproject"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Close Project"
         Index           =   4
         Tag             =   "closeproject"
      End
      Begin VB.Menu FileDo
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu FileDo
         Caption         =   "Sa&ve Project"
         Index           =   6
         Tag             =   "save"
      End
      Begin VB.Menu FileDo
         Caption         =   "Sav&e Project As..."
         Index           =   7
         Tag             =   "saveas"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Save Module"
         Index           =   8
         Shortcut        =   ^S
         Tag             =   "savemodule"
      End
      Begin VB.Menu FileDo
         Caption         =   "Save Module &As..."
         Index           =   9
         Tag             =   "savemoduleas"
      End
      Begin VB.Menu FileDo
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu FileDo
         Caption         =   "Ma&ke Program..."
         Index           =   11
         Tag             =   "make"
      End
      Begin VB.Menu FileDo
         Caption         =   "Make for the Other S&ystem..."
         Index           =   12
         Tag             =   "makeother"
      End
      Begin VB.Menu FileDo
         Caption         =   "-"
         Index           =   13
      End
      Begin VB.Menu FileDo
         Caption         =   "1"
         Index           =   14
         Tag             =   "recent0"
      End
      Begin VB.Menu FileDo
         Caption         =   "2"
         Index           =   15
         Tag             =   "recent1"
      End
      Begin VB.Menu FileDo
         Caption         =   "3"
         Index           =   16
         Tag             =   "recent2"
      End
      Begin VB.Menu FileDo
         Caption         =   "4"
         Index           =   17
         Tag             =   "recent3"
      End
      Begin VB.Menu FileDo
         Caption         =   "-"
         Index           =   18
      End
      Begin VB.Menu FileDo
         Caption         =   "E&xit	Alt+Q"
         Index           =   19
         Tag             =   "exit"
      End
   End
   Begin VB.Menu MenuEdit
      Caption         =   "&Edit"
      Begin VB.Menu EditDo
         Caption         =   "&Undo	Ctrl+Z"
         Index           =   0
         Tag             =   "undo"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Redo	Ctrl+Shift+Z"
         Index           =   1
         Tag             =   "redo"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu EditDo
         Caption         =   "Cu&t	Ctrl+X"
         Index           =   3
         Tag             =   "cut"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Copy	Ctrl+C"
         Index           =   4
         Tag             =   "copy"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Paste	Ctrl+V"
         Index           =   5
         Tag             =   "paste"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Delete	Del"
         Index           =   6
         Tag             =   "delete"
      End
      Begin VB.Menu EditDo
         Caption         =   "Select &All	Ctrl+A"
         Index           =   7
         Tag             =   "selectall"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu EditDo
         Caption         =   "&Find..."
         Index           =   9
         Shortcut        =   ^F
         Tag             =   "find"
      End
      Begin VB.Menu EditDo
         Caption         =   "Find &Next"
         Index           =   10
         Shortcut        =   {F3}
         Tag             =   "findnext"
      End
      Begin VB.Menu EditDo
         Caption         =   "Find Pre&vious"
         Index           =   11
         Shortcut        =   +{F3}
         Tag             =   "findback"
      End
      Begin VB.Menu EditDo
         Caption         =   "R&eplace..."
         Index           =   12
         Shortcut        =   ^H
         Tag             =   "replace"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Go To Line..."
         Index           =   13
         Tag             =   "goto"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   14
      End
      Begin VB.Menu EditDo
         Caption         =   "&Indent	Tab"
         Index           =   15
         Tag             =   "indent"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Outdent	Shift+Tab"
         Index           =   16
         Tag             =   "outdent"
      End
      Begin VB.Menu EditDo
         Caption         =   "Co&mment Lines"
         Index           =   17
         Tag             =   "comment"
      End
      Begin VB.Menu EditDo
         Caption         =   "Uncomment Line&s"
         Index           =   18
         Tag             =   "uncomment"
      End
      Begin VB.Menu EditDo
         Caption         =   "Insert Fi&le..."
         Index           =   19
         Tag             =   "insertfile"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   20
      End
      Begin VB.Menu EditDo
         Caption         =   "List Properties/Met&hods"
         Index           =   21
         Shortcut        =   ^J
         Tag             =   "members"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Quick Info"
         Index           =   22
         Shortcut        =   ^I
         Tag             =   "info"
      End
      Begin VB.Menu EditDo
         Caption         =   "Parameter Info	Ctrl+Shift+I"
         Index           =   23
         Tag             =   "params"
      End
      Begin VB.Menu EditDo
         Caption         =   "Complete &Word	Ctrl+Space"
         Index           =   24
         Tag             =   "complete"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   25
      End
      Begin VB.Menu EditDo
         Caption         =   "Toggle &Bookmark"
         Index           =   26
         Tag             =   "mark"
      End
      Begin VB.Menu EditDo
         Caption         =   "Next Bookmark"
         Index           =   27
         Tag             =   "marknext"
      End
      Begin VB.Menu EditDo
         Caption         =   "Previous Bookmark"
         Index           =   28
         Tag             =   "markback"
      End
      Begin VB.Menu EditDo
         Caption         =   "Clear All Bookmarks"
         Index           =   29
         Tag             =   "markclear"
      End
   End
   Begin VB.Menu MenuView
      Caption         =   "&View"
      Begin VB.Menu ViewDo
         Caption         =   "&Code"
         Index           =   0
         Shortcut        =   {F7}
         Tag             =   "code"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Object"
         Index           =   1
         Shortcut        =   +{F7}
         Tag             =   "object"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Definition"
         Index           =   2
         Shortcut        =   +{F2}
         Tag             =   "definition"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Last Positio&n	Ctrl+Shift+F2"
         Index           =   3
         Tag             =   "lastplace"
      End
      Begin VB.Menu ViewDo
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Errors"
         Index           =   5
         Tag             =   "errors"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Immediate Window"
         Index           =   6
         Shortcut        =   ^G
         Tag             =   "immediate"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Locals Window"
         Index           =   7
         Tag             =   "locals"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Watc&h Window"
         Index           =   8
         Tag             =   "watches"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Call Stac&k"
         Index           =   9
         Shortcut        =   ^L
         Tag             =   "calls"
      End
      Begin VB.Menu ViewDo
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Project Explorer"
         Index           =   11
         Shortcut        =   ^R
         Tag             =   "project"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Properties &Window"
         Index           =   12
         Shortcut        =   {F4}
         Tag             =   "properties"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Toolbo&x"
         Index           =   13
         Tag             =   "toolbox"
      End
      Begin VB.Menu ViewDo
         Caption         =   "-"
         Index           =   14
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Split"
         Index           =   15
         Tag             =   "split"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Code O&verview"
         Index           =   16
         Tag             =   "overview"
      End
      Begin VB.Menu ViewDo
         Caption         =   "D&ark Colours"
         Index           =   17
         Tag             =   "dark"
      End
   End
   Begin VB.Menu MenuProject
      Caption         =   "&Project"
      Begin VB.Menu ProjectDo
         Caption         =   "Add &Form"
         Index           =   0
         Tag             =   "addform"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add MD&I Form"
         Index           =   1
         Tag             =   "addmdi"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add &Module"
         Index           =   2
         Tag             =   "addmodule"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add &Class Module"
         Index           =   3
         Tag             =   "addclass"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add &User Control"
         Index           =   4
         Tag             =   "addcontrol"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add Propert&y Page"
         Index           =   5
         Tag             =   "addpage"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Add User &Document"
         Index           =   6
         Tag             =   "adddoc"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "&Add File..."
         Index           =   7
         Shortcut        =   ^D
         Tag             =   "addfile"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "&Remove Module"
         Index           =   8
         Tag             =   "remove"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Compare with the &Library..."
         Index           =   11
         Tag             =   "compare"
      End
      Begin VB.Menu ProjectDo
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu ProjectDo
         Caption         =   "Prop&erties..."
         Index           =   10
         Tag             =   "settings"
      End
   End
   Begin VB.Menu MenuFormat
      Caption         =   "F&ormat"
      Begin VB.Menu MenuAlign
         Caption         =   "&Align"
         Begin VB.Menu AlignDo
            Caption         =   "&Lefts"
            Index           =   0
            Tag             =   "align lefts"
         End
         Begin VB.Menu AlignDo
            Caption         =   "&Centers"
            Index           =   1
            Tag             =   "align centers"
         End
         Begin VB.Menu AlignDo
            Caption         =   "&Rights"
            Index           =   2
            Tag             =   "align rights"
         End
         Begin VB.Menu AlignDo
            Caption         =   "-"
            Index           =   3
         End
         Begin VB.Menu AlignDo
            Caption         =   "&Tops"
            Index           =   4
            Tag             =   "align tops"
         End
         Begin VB.Menu AlignDo
            Caption         =   "&Middles"
            Index           =   5
            Tag             =   "align middles"
         End
         Begin VB.Menu AlignDo
            Caption         =   "&Bottoms"
            Index           =   6
            Tag             =   "align bottoms"
         End
         Begin VB.Menu AlignDo
            Caption         =   "-"
            Index           =   7
         End
         Begin VB.Menu AlignDo
            Caption         =   "to &Grid"
            Index           =   8
            Tag             =   "align grid"
         End
      End
      Begin VB.Menu MenuSize
         Caption         =   "&Make Same Size"
         Begin VB.Menu SizeDo
            Caption         =   "&Width"
            Index           =   0
            Tag             =   "size width"
         End
         Begin VB.Menu SizeDo
            Caption         =   "&Height"
            Index           =   1
            Tag             =   "size height"
         End
         Begin VB.Menu SizeDo
            Caption         =   "&Both"
            Index           =   2
            Tag             =   "size both"
         End
      End
      Begin VB.Menu FormatGrid
         Caption         =   "Size to Gri&d"
         Tag             =   "size grid"
      End
      Begin VB.Menu FormatLine1
         Caption         =   "-"
      End
      Begin VB.Menu MenuAcross
         Caption         =   "&Horizontal Spacing"
         Begin VB.Menu AcrossDo
            Caption         =   "Make &Equal"
            Index           =   0
            Tag             =   "across equal"
         End
         Begin VB.Menu AcrossDo
            Caption         =   "&Increase"
            Index           =   1
            Tag             =   "across more"
         End
         Begin VB.Menu AcrossDo
            Caption         =   "&Decrease"
            Index           =   2
            Tag             =   "across less"
         End
         Begin VB.Menu AcrossDo
            Caption         =   "&Remove"
            Index           =   3
            Tag             =   "across none"
         End
      End
      Begin VB.Menu MenuDown
         Caption         =   "&Vertical Spacing"
         Begin VB.Menu DownDo
            Caption         =   "Make &Equal"
            Index           =   0
            Tag             =   "down equal"
         End
         Begin VB.Menu DownDo
            Caption         =   "&Increase"
            Index           =   1
            Tag             =   "down more"
         End
         Begin VB.Menu DownDo
            Caption         =   "&Decrease"
            Index           =   2
            Tag             =   "down less"
         End
         Begin VB.Menu DownDo
            Caption         =   "&Remove"
            Index           =   3
            Tag             =   "down none"
         End
      End
      Begin VB.Menu MenuCenter
         Caption         =   "&Center in Form"
         Begin VB.Menu CenterDo
            Caption         =   "&Horizontally"
            Index           =   0
            Tag             =   "center across"
         End
         Begin VB.Menu CenterDo
            Caption         =   "&Vertically"
            Index           =   1
            Tag             =   "center down"
         End
      End
      Begin VB.Menu FormatLine2
         Caption         =   "-"
      End
      Begin VB.Menu MenuOrder
         Caption         =   "&Order"
         Begin VB.Menu OrderDo
            Caption         =   "&Bring to Front	Ctrl+J"
            Index           =   0
            Tag             =   "tofront"
         End
         Begin VB.Menu OrderDo
            Caption         =   "&Send to Back"
            Index           =   1
            Shortcut        =   ^K
            Tag             =   "toback"
         End
      End
      Begin VB.Menu FormatLine3
         Caption         =   "-"
      End
      Begin VB.Menu FormatLock
         Caption         =   "&Lock Controls"
         Tag             =   "lock"
      End
      Begin VB.Menu FormatTabs
         Caption         =   "&Tab Order"
         Tag             =   "taborder"
      End
   End
   Begin VB.Menu MenuDebug
      Caption         =   "&Debug"
      Begin VB.Menu DebugDo
         Caption         =   "Step &Into"
         Index           =   0
         Shortcut        =   {F8}
         Tag             =   "into"
      End
      Begin VB.Menu DebugDo
         Caption         =   "Step &Over"
         Index           =   1
         Shortcut        =   +{F8}
         Tag             =   "over"
      End
      Begin VB.Menu DebugDo
         Caption         =   "Step O&ut"
         Index           =   2
         Shortcut        =   ^+{F8}
         Tag             =   "out"
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Run To Cursor"
         Index           =   3
         Shortcut        =   ^{F8}
         Tag             =   "runto"
      End
      Begin VB.Menu DebugDo
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Add Watch..."
         Index           =   5
         Tag             =   "addwatch"
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Edit Watch..."
         Index           =   6
         Shortcut        =   ^W
         Tag             =   "editwatch"
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Quick Watch..."
         Index           =   7
         Shortcut        =   +{F9}
         Tag             =   "quickwatch"
      End
      Begin VB.Menu DebugDo
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Toggle Breakpoint"
         Index           =   9
         Shortcut        =   {F9}
         Tag             =   "breakpoint"
      End
      Begin VB.Menu DebugDo
         Caption         =   "&Clear All Breakpoints"
         Index           =   10
         Shortcut        =   ^+{F9}
         Tag             =   "clearbreaks"
      End
      Begin VB.Menu DebugDo
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu DebugDo
         Caption         =   "Set &Next Statement"
         Index           =   12
         Shortcut        =   ^{F9}
         Tag             =   "setnext"
      End
      Begin VB.Menu DebugDo
         Caption         =   "Sho&w Next Statement"
         Index           =   13
         Tag             =   "shownext"
      End
   End
   Begin VB.Menu MenuRun
      Caption         =   "&Run"
      Begin VB.Menu RunDo
         Caption         =   "&Start"
         Index           =   0
         Shortcut        =   {F5}
         Tag             =   "start"
      End
      Begin VB.Menu RunDo
         Caption         =   "Brea&k	Ctrl+Break"
         Index           =   1
         Tag             =   "break"
      End
      Begin VB.Menu RunDo
         Caption         =   "&End"
         Index           =   2
         Tag             =   "end"
      End
      Begin VB.Menu RunDo
         Caption         =   "&Restart"
         Index           =   3
         Shortcut        =   +{F5}
         Tag             =   "restart"
      End
   End
   Begin VB.Menu MenuTools
      Caption         =   "&Tools"
      Begin VB.Menu ToolsDo
         Caption         =   "Add &Procedure..."
         Index           =   0
         Tag             =   "addproc"
      End
      Begin VB.Menu ToolsDo
         Caption         =   "Procedure &Attributes..."
         Index           =   1
         Tag             =   "notes"
      End
      Begin VB.Menu ToolsDo
         Caption         =   "&Menu Editor..."
         Index           =   2
         Shortcut        =   ^E
         Tag             =   "menus"
      End
      Begin VB.Menu ToolsDo
         Caption         =   "&Options..."
         Index           =   3
         Tag             =   "options"
      End
   End
   Begin VB.Menu MenuWindow
      Caption         =   "&Window"
      Begin VB.Menu WindowDo
         Caption         =   "&Split"
         Index           =   0
         Tag             =   "splitw"
      End
      Begin VB.Menu WindowDo
         Caption         =   "&Close	Ctrl+F4"
         Index           =   1
         Tag             =   "closetab"
      End
      Begin VB.Menu WindowDo
         Caption         =   "Close &All"
         Index           =   2
         Tag             =   "closeall"
      End
      Begin VB.Menu WindowDo
         Caption         =   "&Next	Ctrl+Tab"
         Index           =   3
         Tag             =   "nexttab"
      End
   End
   Begin VB.Menu MenuHelp
      Caption         =   "&Help"
      Begin VB.Menu HelpDo
         Caption         =   "&About UBE"
         Index           =   0
         Tag             =   "about"
      End
   End
   Begin VB.Menu MenuPop
      Caption         =   "Pop"
      Visible         =   0   'False
      Begin VB.Menu PopDo
         Caption         =   "Cu&t"
         Index           =   0
         Tag             =   "cut"
      End
      Begin VB.Menu PopDo
         Caption         =   "&Copy"
         Index           =   1
         Tag             =   "copy"
      End
      Begin VB.Menu PopDo
         Caption         =   "&Paste"
         Index           =   2
         Tag             =   "paste"
      End
      Begin VB.Menu PopDo
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu PopDo
         Caption         =   "&Definition"
         Index           =   4
         Tag             =   "definition"
      End
      Begin VB.Menu PopDo
         Caption         =   "Last Positio&n"
         Index           =   5
         Tag             =   "lastplace"
      End
      Begin VB.Menu PopDo
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu PopDo
         Caption         =   "&Toggle Breakpoint"
         Index           =   7
         Tag             =   "breakpoint"
      End
      Begin VB.Menu PopDo
         Caption         =   "&Add Watch..."
         Index           =   8
         Tag             =   "addwatch"
      End
      Begin VB.Menu PopDo
         Caption         =   "&Quick Watch..."
         Index           =   9
         Tag             =   "quickwatch"
      End
      Begin VB.Menu PopDo
         Caption         =   "&Run To Cursor"
         Index           =   10
         Tag             =   "runto"
      End
      Begin VB.Menu PopDo
         Caption         =   "Set &Next Statement"
         Index           =   11
         Tag             =   "setnext"
      End
   End
   Begin VB.Menu MenuStage
      Caption         =   "Stage"
      Visible         =   0   'False
      Begin VB.Menu StageDo
         Caption         =   "View &Code"
         Index           =   0
         Tag             =   "code"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Menu Editor..."
         Index           =   1
         Tag             =   "menus"
      End
      Begin VB.Menu StageDo
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu StageDo
         Caption         =   "&Lock Controls"
         Index           =   3
         Tag             =   "lock"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Bring to Front"
         Index           =   4
         Tag             =   "tofront"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Send to Back"
         Index           =   5
         Tag             =   "toback"
      End
      Begin VB.Menu StageDo
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu StageDo
         Caption         =   "Cu&t"
         Index           =   7
         Tag             =   "cut"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Copy"
         Index           =   8
         Tag             =   "copy"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Paste"
         Index           =   9
         Tag             =   "paste"
      End
      Begin VB.Menu StageDo
         Caption         =   "&Delete"
         Index           =   10
         Tag             =   "delete"
      End
      Begin VB.Menu StageDo
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu StageDo
         Caption         =   "Propertie&s"
         Index           =   12
         Tag             =   "properties"
      End
   End
   Begin VB.Menu MenuList
      Caption         =   "List"
      Visible         =   0   'False
      Begin VB.Menu ListDo
         Caption         =   "View &Code"
         Index           =   0
         Tag             =   "code"
      End
      Begin VB.Menu ListDo
         Caption         =   "View &Object"
         Index           =   1
         Tag             =   "object"
      End
      Begin VB.Menu ListDo
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu ListDo
         Caption         =   "&Save"
         Index           =   3
         Tag             =   "savemodule"
      End
      Begin VB.Menu ListDo
         Caption         =   "Save &As..."
         Index           =   4
         Tag             =   "savemoduleas"
      End
      Begin VB.Menu ListDo
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu ListDo
         Caption         =   "Add &Form"
         Index           =   6
         Tag             =   "addform"
      End
      Begin VB.Menu ListDo
         Caption         =   "Add &Module"
         Index           =   7
         Tag             =   "addmodule"
      End
      Begin VB.Menu ListDo
         Caption         =   "Add &Class Module"
         Index           =   8
         Tag             =   "addclass"
      End
      Begin VB.Menu ListDo
         Caption         =   "&Add File..."
         Index           =   9
         Tag             =   "addfile"
      End
      Begin VB.Menu ListDo
         Caption         =   "&Remove"
         Index           =   10
         Tag             =   "remove"
      End
      Begin VB.Menu ListDo
         Caption         =   "-"
         Index           =   11
      End
      Begin VB.Menu ListDo
         Caption         =   "Set as Start &Up"
         Index           =   12
         Tag             =   "startup"
      End
      Begin VB.Menu ListDo
         Caption         =   "Propertie&s..."
         Index           =   13
         Tag             =   "settings"
      End
   End
   Begin VB.Menu MenuErrors
      Caption         =   "Errors"
      Visible         =   0   'False
      Begin VB.Menu ErrorsDo
         Caption         =   "&Clear"
         Index           =   0
         Tag             =   "clearerrors"
      End
   End
   Begin VB.Menu MenuWatch
      Caption         =   "Watch"
      Visible         =   0   'False
      Begin VB.Menu WatchDo
         Caption         =   "&Edit Watch..."
         Index           =   0
         Tag             =   "editwatch"
      End
      Begin VB.Menu WatchDo
         Caption         =   "&Delete Watch"
         Index           =   1
         Tag             =   "dropwatch"
      End
      Begin VB.Menu WatchDo
         Caption         =   "&Add Watch..."
         Index           =   2
         Tag             =   "addwatch"
      End
   End
End
Attribute VB_Name = "MainWindow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The main window (ide/DESIGN.md "The windows"): places everything, opens and saves, and does what menus, keys and buttons ask for.
Option Explicit
Private Const TAB_HINT As String = "Click the controls in the order that the Tab key shall go through them. Esc ends it."

Private mDocs(0 To 1) As Collection      ' the tabs of the two halves: DocView
Private mShown(0 To 1) As ModuleDoc
Private mForm(0 To 1) As Boolean         ' it is shown as the form that is drawn, not as its code
Private WithEvents mPlan As Designer     ' the form that the Properties window and the commands for forms are about
Private mPlanDoc As ModuleDoc
Private mPropsLate As Boolean
Private mPicFolder As String              ' where the last picture came from
Private mClipBin As FormBin              ' the pictures and lists of the controls that were copied last
Private mClipText As String
Private mToolsFor As String              ' what the toolbox was filled with
Private mFrames(1 To 5, 0 To 3) As Long  ' what the system's frame adds to a window: width, height, left, top, in twips
Private mNow As Long                     ' the half that is worked in
Private mBlank As TextBuffer             ' what an editor without a module shows
Private mSplit As Boolean

' sizes in pixels, and shares of the width
Private mDockWide As Long, mPropHigh As Long, mLowHigh As Long, mSplitPart As Single, mLowPart As Single
Private mSeeProject As Boolean, mSeeProps As Boolean, mSeeTools As Boolean, mSeeLow(0 To 1) As Boolean
Private mLowPick(0 To 1) As Long
Private mDrag As Long                    ' the gap that the mouse pulls: 1 dock, 2 project and properties, 3 low dock, 4 halves of the editor, 5 halves below
Private mGapA As Long, mGapX As Long, mGapY As Long     ' where the gaps are: the left end of the editor, the dock's, the low dock's (0: it is not there),
Private mGapP As Long, mGapH As Long, mGapL As Long     ' project and properties, the halves of the editor, the halves below (-1: it is not there)
Private mGapTop As Long, mGapEnd As Long                ' the gaps of the upper part lie between these two, those below end at the status line
Private mGapLast As Long
Private mReady As Boolean

Private mHelp As Assist
Private mDesk As RunDesk
Private mLives As Collection            ' LiveDesk: for each project whose designers show controls that are not VB's own
Private WithEvents mLiveSays As LiveDesk ' the one of the project that is worked on
Private mSay As String
Private mEditNo As Long, mEditAt As Double
Private mChecked As Long, mCheckedFor As ProjectDoc
Private mPartsSeen As String             ' the components of the group that the toolbox knows
Private mCheckNo As Long
Private mHeadsLate As Boolean, mTabsLate As Boolean, mListLate As Boolean
Private mKeepAt As Double
Private mTicking As Boolean
Private mWasFront As Boolean              ' the keys went to this window: when they come back, LookOutside
Private mLooking As Boolean
Private mStopped As Boolean               ' LookOutside before a save: Cancel
Private mAskedAt As Double                 ' when LookOutside had shown its last box
Private mKeepSaid As String               ' what was wrong with the recovery the last time
Private mUps As Long                     ' how many times Upper still looks
Private mClosedRows As String            ' the closed rows of the Project window
Private mRowDoc As Collection            ' its rows with a module
Private mPropDoc As ModuleDoc
Private mRunDoc As ModuleDoc, mRunLine As Long, mCallLine As Long
Private mBook As MistakeBook              ' what the Errors pane lists; the next ones are what is true now, for the underlines
Private mMistakes As Long, mMisPath() As String, mMisLine() As Long, mMisText() As String, mMisKind() As Long
Private mMisDoc() As ModuleDoc, mMisId() As Long     ' the module that it is in, and the line (TextBuffer.LineId; 0: the head)
Private mProblems As String              ' what the check has found that the program that is on cannot take (ChangeJudge.ChangeProblems),
Private mProblemsFor As Long             ' of the text with this number (mEditNo),
Private mProblemsOf As Long              ' and the program with this one (RunDesk.ProgramNo)
Private mCheckedOf As Long
Private mTakenBack As String             ' why the user was asked last, and chose Cancel
Private mCheckSoon As Boolean            ' a line was left: the next check does not wait
Private mTrail As Collection             ' where the cursor was before a jump: "path|line|column"
Private mAsked As Boolean                ' the question about a restart is on the screen
Private mRunFile As Long                 ' the running statement's or the call's line, as the program's file counts
Private mGoing As Boolean
Private mRuns As Long                    ' looks since the program runs
Private mLibrary As Collection           ' modules of std-lib that were looked at

#If Not Linux Then
Private Declare PtrSafe Function AdjustWindowRectEx Lib "user32" (ByRef Rect As Long, ByVal Style As Long, ByVal HasMenu As Long, ByVal ExStyle As Long) As Long
#End If

' ---------------------------------------------------------------- start and end

Private Sub Form_Load()
    Dim k As Long, s As String
    Set mHelp = New Assist
    Set mDesk = New RunDesk
    Set mLives = New Collection
    Set mBlank = New TextBuffer
    Set mTrail = New Collection
    Set mBook = New MistakeBook
    Set mRowDoc = New Collection
    Set mLibrary = New Collection
    mBlank.Take ""
    For k = 0 To 1
        Set mDocs(k) = New Collection
        Set Code(k).Buffer = mBlank
        Code(k).ReadOnly = True
        Code(k).ShowsHead = True: Code(k).ShowsMargin = True
        Tabs(k).CanClose = True
    Next
    With Tools1
        .AddButton "new", "new", "New Project (Ctrl+N)"
        .AddButton "open", "open", "Open Project (Ctrl+O)"
        .AddButton "save", "save", "Save Project"
        .AddButton ""
        .AddButton "cut", "cut", "Cut (Ctrl+X)"
        .AddButton "copy", "copy", "Copy (Ctrl+C)"
        .AddButton "paste", "paste", "Paste (Ctrl+V)"
        .AddButton "find", "find", "Find (Ctrl+F)"
        .AddButton ""
        .AddButton "undo", "undo", "Undo (Ctrl+Z)"
        .AddButton "redo", "redo", "Redo (Ctrl+Shift+Z)"
        .AddButton ""
        .AddButton "start", "run", "Start (F5)"
        .AddButton "break", "pause", "Break (Ctrl+Break)"
        .AddButton "end", "stop", "End"
        .AddButton ""
        .AddButton "breakpoint", "break", "Toggle Breakpoint (F9)"
        .AddButton "into", "into", "Step Into (F8)"
        .AddButton "over", "over", "Step Over (Shift+F8)"
        .AddButton "out", "out", "Step Out (Ctrl+Shift+F8)"
        .AddButton ""
        .AddButton "menus", "menus", "Menu Editor (Ctrl+E)"
        .AddButton "split", "split", "Two editors side by side"
    End With
    LowTabs(0).CanClose = False: LowTabs(1).CanClose = False
    LowTabs(0).Count = 2: LowTabs(0).SetTab 0, "Errors", False: LowTabs(0).SetTab 1, "Immediate", False
    LowTabs(1).Count = 3: LowTabs(1).SetTab 0, "Locals", False: LowTabs(1).SetTab 1, "Watches", False: LowTabs(1).SetTab 2, "Call Stack", False
    ProjectList.Title = "Project": ProjectList.CanClose = True: ProjectList.Empty1 = "No project is open"
    PropertyList.Categorized = (GetSetting("UBE", "Window", "Categorized", "0") = "1")
    ErrorList.SetColumns "Time|Description|File|Line", "16|58|18|8", True: ErrorList.Empty1 = "No errors"
    LocalList.SetColumns "Expression|Value|Type", "34|40|26", True: LocalList.EditColumn = 1: LocalList.Empty1 = "Shown in break mode"
    WatchList.SetColumns "Expression|Value|Type|Context", "28|34|18|20", True: WatchList.EditColumn = 1: WatchList.Empty1 = "No watches"
    CallList.SetColumns "Procedure|Line", "84|16", True: CallList.Empty1 = "Shown in break mode"
    Set Immediate.Buffer = New TextBuffer
    Immediate.Buffer.Take ""
    Immediate.ShowsHead = False: Immediate.ShowsNumbers = False: Immediate.ShowsMargin = False
    LowTabs(0).Chosen = 0: LowTabs(1).Chosen = 0
    mDockWide = Val(GetSetting("UBE", "Window", "Dock", CStr(Dp(260))))
    mPropHigh = Val(GetSetting("UBE", "Window", "Properties", CStr(Dp(330))))
    mLowHigh = Val(GetSetting("UBE", "Window", "Low", CStr(Dp(170))))
    mSplitPart = 0.5: mLowPart = 0.5
    s = GetSetting("UBE", "Window", "Seen", "1110")
    mSeeTools = Mid$(s & "1", 5, 1) = "1"
    mSeeProject = Mid$(s, 1, 1) = "1": mSeeProps = Mid$(s, 2, 1) = "1": mSeeLow(0) = Mid$(s, 3, 1) = "1": mSeeLow(1) = Mid$(s, 4, 1) = "1"
    MeasureFrames
    UseLooks
    ShowRecent
    PutBack
    mReady = True
    Arrange
End Sub

' The window as it was the last time; it is never larger than the screen.
Private Sub PutBack()
    Dim w() As String, x As Single, y As Single, wide As Single, high As Single
    w = Split(GetSetting("UBE", "Window", "Place", ""), " ")
    x = Left: y = Top: wide = Width: high = Height
    If UBound(w) = 4 Then x = Val(w(0)): y = Val(w(1)): wide = Val(w(2)): high = Val(w(3))
    If wide > Screen.Width Then wide = Screen.Width
    If high > Screen.Height * 0.95 Then high = Screen.Height * 0.95
    If x + wide > Screen.Width Then x = Screen.Width - wide
    If y + high > Screen.Height * 0.95 Then y = Screen.Height * 0.95 - high
    If x < 0 Then x = 0
    If y < 0 Then y = 0
    Move x, y, wide, high
    If UBound(w) = 4 Then If w(4) = "1" Then WindowState = vbMaximized
End Sub

Private Sub KeepPlace()
    Dim w() As String
    If WindowState = vbNormal Then
        SaveSetting "UBE", "Window", "Place", CLng(Left) & " " & CLng(Top) & " " & CLng(Width) & " " & CLng(Height) & " 0"
    Else
        w = Split(GetSetting("UBE", "Window", "Place", ""), " ")
        If UBound(w) <> 4 Then w = Split("900 900 15000 10500 0", " ")
        w(4) = IIf(WindowState = vbMaximized, "1", "0")
        SaveSetting "UBE", "Window", "Place", Join(w, " ")
    End If
End Sub

' After the options or the theme were changed.
Public Sub UseLooks()
    Dim k As Long, f As Form
    BackColor = cEdge
    WatchBar hWnd
    DressFrame hWnd
    ' (the only dialog that stays loaded)
    For Each f In Forms
        If TypeOf f Is FindBox Then Unload f
    Next
    For k = 0 To 1
        Code(k).UseFont OptFace, OptPoints
        Code(k).TabSize = OptTab
        Code(k).ShowsNumbers = OptNumbers
        Code(k).ShowsMap = OptMap
        Code(k).Looks
        Bare(k).BackColor = cFace
        If Not mShown(k) Is Nothing Then If Not mShown(k).Design Is Nothing Then GiveFrames mShown(k).Design
        Stage(k).ShowsGrid = OptGrid
        Stage(k).Looks
        Tools2.Draw
        Tabs(k).Draw
        LowTabs(k).Draw
    Next
    Immediate.UseFont OptFace, OptPoints
    Immediate.TabSize = OptTab
    Immediate.Looks
    ProjectList.Draw: PropertyList.Looks: ErrorList.Draw: LocalList.Draw: WatchList.Draw: CallList.Draw
    Tools1.Draw
    Status.Font.Name = UiFace: Status.Font.Size = UiPoints
    DrawStatus
    CheckMenu "View", "overview", OptMap
    CheckMenu "View", "dark", OptDark
    CheckMenu "View", "toolbox", mSeeTools
End Sub

' After Show: the texts of an IDE that is gone, a project from the command line, or else a new one.
Public Sub Begin1(ByVal Line As String)
    Dim f As String, s As String
    ' (the commands as they are without a project, also while the question is shown)
    StateChanged
    PortSweep
    SweepLeftovers
    f = Work.LeftBehind()
    If f <> "" Then
        If MsgBox("The IDE ended the last time without saving everything. Open the texts that were not saved?" & vbCrLf & vbCrLf & "(Nothing is written over your files until you save.)", vbQuestion + vbYesNo, IDE_NAME) = vbYes Then
            s = Work.Restore(f)
            If s <> "" Then MsgBox s, vbExclamation, IDE_NAME
            Edited1
            ' (they are in a folder of this IDE before the old one goes)
            KeepNow
            If mKeepSaid = "" Then Work.PutAside f
            ProjectOpened
        Else
            Work.PutAside f
        End If
    End If
    Line = Trim$(Line)
    If Left$(Line, 1) = """" Then Line = Mid$(Line, 2): If InStr(Line, """") > 0 Then Line = Left$(Line, InStr(Line, """") - 1)
    If Work.Projects.Count = 0 And Line <> "" Then OpenPath FullPath(CurDir$, Line)
    FillProject
    StateChanged
    FocusHalf
    If Work.Projects.Count = 0 And Line = "" Then NewProject False, True
    If Work.Projects.Count = 0 Then Say "Open a project (Ctrl+O) or begin a new one (Ctrl+N)."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not MayLoseTexts("") Then Cancel = True: Exit Sub
    mGoing = True
    Ticker.Enabled = False: Quick.Enabled = False
    mDesk.EndAndWait
    CheckWait
    Work.ForgetTextsKept
    SaveSetting "UBE", "Window", "Dock", CStr(mDockWide)
    SaveSetting "UBE", "Window", "Properties", CStr(mPropHigh)
    SaveSetting "UBE", "Window", "Categorized", IIf(PropertyList.Categorized, "1", "0")
    SaveSetting "UBE", "Window", "Low", CStr(mLowHigh)
    SaveSetting "UBE", "Window", "Seen", IIf(mSeeProject, "1", "0") & IIf(mSeeProps, "1", "0") & IIf(mSeeLow(0), "1", "0") & IIf(mSeeLow(1), "1", "0") & IIf(mSeeTools, "1", "0")
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim f As Form, live1 As LiveDesk
    KeepPlace
    For Each f In Forms
        If Not f Is Me Then Unload f
    Next
    ' (the program's file for debugging can be deleted only when its process is gone)
    For Each live1 In mLives: live1.Finish: Next
    PortSleep 50
    mDesk.Tick
    mDesk.Tidy
End Sub

' ---------------------------------------------------------------- placing

Private Sub Form_Resize()
    On Error GoTo Fault
    Arrange
    Exit Sub
Fault:
    Oops "Form_Resize"
End Sub

Private Sub Place(ByVal What As Object, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If W < 1 Or H < 1 Then
        What.Visible = False
    Else
        What.Move X, Y, W, H
        What.Visible = True
    End If
End Sub

Private Sub Arrange()
    Dim w As Long, h As Long, t As Long, b As Long, g As Long, x As Long, wide As Long, ph As Long, th As Long, lowTop As Long, k As Long, half As Long, y As Long, a As Long, isTwo As Boolean
    If Not mReady Or WindowState = vbMinimized Then Exit Sub
    w = ScaleWidth: h = ScaleHeight: g = Dp(4)
    t = Dp(31): th = Dp(27)
    Place Tools1, 0, 0, w, t
    b = h - Dp(22)
    Place Status, 0, b, w, Dp(22)
    mGapLast = b
    ' below: two halves
    mGapY = 0: mGapP = -1: mGapH = -1: mGapL = -1
    If mSeeLow(0) Or mSeeLow(1) Then
        If mLowHigh > b - t - Dp(120) Then k = b - t - Dp(120) Else k = mLowHigh
        If k < Dp(60) Then k = Dp(60)
        lowTop = b - k
        mGapY = lowTop - g
        If mSeeLow(0) And mSeeLow(1) Then half = CLng(w * mLowPart) Else half = IIf(mSeeLow(0), w + g, 0)
    Else
        lowTop = b + g
        half = 0
    End If
    If mSeeLow(0) And mSeeLow(1) Then mGapL = half - g
    y = b - lowTop - th
    If mSeeLow(0) Then
        Place LowTabs(0), 0, lowTop, half - g, th
        Place ErrorList, 0, lowTop + th, IIf(mLowPick(0) = 0, half - g, 0), y
        Place Immediate, 0, lowTop + th, IIf(mLowPick(0) = 1, half - g, 0), y
    Else
        LowTabs(0).Visible = False: ErrorList.Visible = False: Immediate.Visible = False
    End If
    If mSeeLow(1) Then
        Place LowTabs(1), half, lowTop, w - half, th
        Place LocalList, half, lowTop + th, IIf(mLowPick(1) = 0, w - half, 0), y
        Place WatchList, half, lowTop + th, IIf(mLowPick(1) = 1, w - half, 0), y
        Place CallList, half, lowTop + th, IIf(mLowPick(1) = 2, w - half, 0), y
    Else
        LowTabs(1).Visible = False: LocalList.Visible = False: WatchList.Visible = False: CallList.Visible = False
    End If
    b = lowTop - g
    mGapTop = t: mGapEnd = b
    ' on the right: the project over the properties
    wide = 0
    If mSeeProject Or mSeeProps Then
        wide = mDockWide
        If wide > w - Dp(200) Then wide = w - Dp(200)
        If wide < Dp(100) Then wide = Dp(100)
    End If
    x = w - wide
    If mSeeProject And mSeeProps Then
        ph = mPropHigh
        If ph > b - t - Dp(80) Then ph = b - t - Dp(80)
        If ph < Dp(40) Then ph = Dp(40)
        mGapP = b - ph - g
        Place ProjectList, x, t, wide, b - t - ph - g
        Place PropertyList, x, b - ph, wide, ph
    Else
        Place ProjectList, x, t, IIf(mSeeProject, wide, 0), b - t
        Place PropertyList, x, t, IIf(mSeeProps, wide, 0), b - t
    End If
    If wide > 0 Then x = x - g
    mGapX = x
    ' the toolbox on the left while a form is drawn
    If mSeeTools And (mForm(0) Or (mSplit And mForm(1))) Then a = Dp(71)
    Place Tools2, 0, t, a, b - t
    If a > 0 Then a = a + g
    mGapA = a
    ' the editors; a half without a module is empty, and when both are, they are one
    isTwo = mSplit And HasView()
    If isTwo Then half = a + CLng((x - g - a) * mSplitPart): mGapH = half Else half = x
    PlaceHalf 0, a, t, half - a, b - t, th
    PlaceHalf 1, half + g, t, IIf(isTwo, x - half - g, 0), b - t, th
End Sub

Private Sub PlaceHalf(ByVal K As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal TabsHigh As Long)
    Dim isOn As Boolean
    isOn = Not mShown(K) Is Nothing
    Place Bare(K), X, Y, IIf(isOn, 0, W), H
    Place Tabs(K), X, Y, IIf(isOn, W, 0), TabsHigh
    Place Code(K), X, Y + TabsHigh, IIf(isOn And Not mForm(K), W, 0), H - TabsHigh
    Place Stage(K), X, Y + TabsHigh, IIf(isOn And mForm(K), W, 0), H - TabsHigh
End Sub

' A module is shown, in one of the halves or in both.
Private Function HasView() As Boolean
    HasView = Not (mShown(0) Is Nothing And mShown(1) Is Nothing)
End Function

' Which gap is at X, Y; 0: none. A gap is only between the panes that it separates.
Private Function GapAt(ByVal X As Long, ByVal Y As Long) As Long
    If X < 0 Or X >= ScaleWidth Then Exit Function
    If mGapY > 0 And InGap(Y, mGapY) Then
        GapAt = 3
    ElseIf mGapY > 0 And Y > mGapY Then
        If Y < mGapLast And InGap(X, mGapL) Then GapAt = 5
    ElseIf Y >= mGapTop And Y < mGapEnd Then
        If InGap(X, mGapX) And (mSeeProject Or mSeeProps) Then
            GapAt = 1
        ElseIf X > mGapX Then
            If InGap(Y, mGapP) Then GapAt = 2
        ElseIf InGap(X, mGapH) Then
            GapAt = 4
        End If
    End If
End Function

Private Function InGap(ByVal At As Long, ByVal Gap As Long) As Boolean
    InGap = Gap >= 0 And At >= Gap - 1 And At <= Gap + Dp(5)
End Function

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim b As Long
    On Error GoTo Fault
    ' (the button went up where this window did not see it: another one had come up)
    If (Button And 1) = 0 Then mDrag = 0
    If mDrag = 0 Then
        ' (only for the gaps: every pane has a pointer of its own, so none takes this one)
        Select Case GapAt(X, Y)
        Case 1, 4, 5: MousePointer = vbSizeWE
        Case 2, 3: MousePointer = vbSizeNS
        Case Else: MousePointer = vbArrow
        End Select
        Exit Sub
    End If
    b = IIf(mGapY > 0, mGapY, ScaleHeight - Dp(22))
    Select Case mDrag
    Case 1: mDockWide = Largest(ScaleWidth - X, Dp(100))
    Case 2: mPropHigh = Largest(b - Y, Dp(40))
    Case 3: mLowHigh = Largest(ScaleHeight - Dp(22) - Y, Dp(60))
    Case 4: mSplitPart = Between((X - mGapA) / (mGapX - mGapA))
    Case 5: mLowPart = Between(X / ScaleWidth)
    End Select
    Arrange
    Exit Sub
Fault:
    Oops "Form_MouseMove"
End Sub

Private Function Largest(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then Largest = A Else Largest = B
End Function

Private Function Between(ByVal Part As Single) As Single
    Between = Part
    If Part < 0.1 Then Between = 0.1
    If Part > 0.9 Then Between = 0.9
End Function

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Button = 1 Then mDrag = GapAt(X, Y)
    Exit Sub
Fault:
    Oops "Form_MouseDown"
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    mDrag = 0
    Exit Sub
Fault:
    Oops "Form_MouseUp"
End Sub

' ---------------------------------------------------------------- the status line

Public Sub Say(ByVal Text As String)
    mSay = Text
    DrawStatus
End Sub

Private Sub DrawStatus()
    Dim s As String, t As String
    With Status
        .BackColor = cFace
        .Cls
        Status.Line (0, 0)-(.ScaleWidth, 0), cEdge
        .ForeColor = cInk
        .CurrentX = Dp(8): .CurrentY = (.ScaleHeight - .TextHeight("X")) \ 2
        Select Case mDesk.State
        Case dskCompiling: t = "[compile]"
        Case dskRunning: t = "[run]"
        Case dskBreak: t = "[break]"
        Case Else: t = "[design]"
        End Select
        Status.Print Split(mSay & vbCr, vbCr)(0)
        If Not CodeNow() Is Nothing Then
            s = "Ln " & Code(mNow).CaretL + 1 & "   Col " & Code(mNow).CaretC + 1 & IIf(Code(mNow).Overwrites, "   OVR", "   INS")
            s = s & "   " & Split("ANSI|UTF-8|UTF-8 BOM", "|")(mShown(mNow).Buffer.Encoding)
        End If
        s = s & "   " & t
        .CurrentX = .ScaleWidth - .TextWidth(s) - Dp(10): .CurrentY = (.ScaleHeight - .TextHeight("X")) \ 2
        Status.Line (.CurrentX - Dp(10), 1)-(.ScaleWidth, .ScaleHeight), cFace, BF
        .CurrentX = .ScaleWidth - .TextWidth(s) - Dp(10): .CurrentY = (.ScaleHeight - .TextHeight("X")) \ 2
        Status.Print s
    End With
End Sub

Private Sub Status_Resize()
    On Error GoTo Fault
    If mReady Then DrawStatus
    Exit Sub
Fault:
    Oops "Status_Resize"
End Sub

Private Sub Status_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mDesk.State = dskCompiling Then mDesk.CancelMake
    Exit Sub
Fault:
    Oops "Status_MouseDown"
End Sub

' ---------------------------------------------------------------- the open modules

' The module whose code is worked on; Nothing: none, or a form is drawn.
Private Function CodeNow() As ModuleDoc
    If Not mForm(mNow) Then Set CodeNow = mShown(mNow)
End Function

' The form that is worked on in the half with the focus.
Private Function PlanNow() As Designer
    If mForm(mNow) Then Set PlanNow = mShown(mNow).Design
End Function

Private Sub FocusHalf()
    If mShown(mNow) Is Nothing Then
        If Bare(mNow).Visible Then Bare(mNow).SetFocus
    ElseIf mForm(mNow) Then
        Stage(mNow).SetFocus
    Else
        Code(mNow).SetFocus
    End If
End Sub

' Shows Doc in the half that is worked in, its code or (AsForm) the form.
Private Sub ShowDoc(ByVal Doc As ModuleDoc, Optional ByVal Half As Long = -1, Optional ByVal AsForm As Boolean)
    Dim s As String, k As Long, found As Boolean, v As DocView
    If Doc Is Nothing Then Exit Sub
    If Half < 0 Then Half = mNow
    s = Doc.OpenText()
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: Exit Sub
    If AsForm Then
        s = Doc.OpenDesign()
        If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: AsForm = False
        If AsForm Then GiveFrames Doc.Design
        If AsForm And Doc.DesignFault <> "" Then s = Doc.DesignFault: Doc.DesignFault = "": MsgBox s, vbExclamation, IDE_NAME
    End If
    For Each v In mDocs(Half)
        If v.Doc Is Doc And v.AsForm = AsForm Then found = True
    Next
    If Not found Then
        Set v = New DocView
        Set v.Doc = Doc: v.AsForm = AsForm
        mDocs(Half).Add v
    End If
    PutInto Half, Doc, AsForm
    ShowTabs
End Sub

' The form of this half, with the looks that its program has.
Private Sub PutDesign(ByVal Half As Long)
    Dim p As ProjectDoc
    Set p = mShown(Half).Project
    Set mLiveSays = LiveFor(p)
    Set Stage(Half).Desk = mLiveSays
    If Not p Is Nothing Then Stage(Half).Classic = (Not p.SettingOn("VisualStyles", True) Or LCase$(p.Setting("Manifest")) = "none")
    Set Stage(Half).Design = mShown(Half).Design
End Sub

' Doc Nothing: the half is empty.
Private Sub PutInto(ByVal Half As Long, ByVal Doc As ModuleDoc, Optional ByVal AsForm As Boolean)
    Dim isOther As Boolean, hadFocus As Boolean
    If mShown(Half) Is Doc And mForm(Half) = AsForm Then
        If Not Doc Is Nothing Then Exit Sub
    End If
    If Not mShown(Half) Is Nothing And Not mForm(Half) Then
        Code(Half).Leave
        mShown(Half).CaretL = Code(Half).CaretL: mShown(Half).CaretC = Code(Half).CaretC: mShown(Half).TopLine = Code(Half).TopLine
    End If
    isOther = (mForm(Half) <> AsForm) Or (mShown(Half) Is Nothing) <> (Doc Is Nothing)
    hadFocus = ActiveControl Is Code(Half) Or ActiveControl Is Stage(Half)
    Set mShown(Half) = Doc
    If AsForm Then
        PutDesign Half
    Else
        Set Stage(Half).Design = Nothing
    End If
    If isOther Then
        mForm(Half) = AsForm
        If Not HasView() Then mNow = 0
        Arrange
        If Doc Is Nothing And hadFocus Then FocusHalf
    End If
    If AsForm Then FillTools Doc
    Code(Half).Hold
    If Doc Is Nothing Or AsForm Then
        Set Code(Half).Buffer = mBlank
        Code(Half).ReadOnly = True
        Code(Half).SetHeads "", ""
    Else
        Set Code(Half).Buffer = Doc.Buffer
        Code(Half).ReadOnly = False
        SetAsking Half
        Code(Half).GoToLine Doc.CaretL, Doc.CaretC
        Code(Half).TopLine = Doc.TopLine
    End If
    ShowRunningIn Half
    ShowWrongs Half
    Code(Half).Release
    mHeadsLate = True
    ShowCaption
    FillProperties
    UpdateCommands
    DrawStatus
End Sub

' The controls of the project that are not VB's own; Nothing: a file without a project.
Private Function LiveFor(ByVal Project As ProjectDoc) As LiveDesk
    Dim d As LiveDesk
    If Project Is Nothing Then Exit Function
    For Each d In mLives
        If d.Project Is Project Then Set LiveFor = d: Exit Function
    Next
    Set LiveFor = New LiveDesk
    Set LiveFor.Project = Project
    mLives.Add LiveFor
End Function

' Those of projects that are closed end.
Private Sub TidyLives()
    Dim k As Long, p As ProjectDoc, found As Boolean
    For k = mLives.Count To 1 Step -1
        found = False
        For Each p In Work.Projects
            If p Is mLives(k).Project Then found = True
        Next
        If Not found Then mLives(k).Finish: mLives.Remove k
    Next
End Sub

Private Sub Quick_Timer()
    Dim d As LiveDesk, some As Boolean, h As Long
    On Error GoTo Fault
    If mGoing Then Exit Sub
    For Each d In mLives
        d.Tick
        If d.Waits Then some = True
    Next
    h = IIf(some, 10, 100)
    If Quick.Interval <> h Then Quick.Interval = h
    Exit Sub
Fault:
    Oops "Quick_Timer"
End Sub

Private Sub mLiveSays_Said(ByVal Text As String)
    On Error GoTo Fault
    Say Text
    Exit Sub
Fault:
    Oops "mLiveSays_Said"
End Sub

' The own properties of a control for the Properties window.
Private Sub Stage_SheetAsked(Index As Integer, ByVal Class As String)
    On Error GoTo Fault
    PutSheetOf Class
    Exit Sub
Fault:
    Oops "Stage_SheetAsked"
End Sub

Private Sub PutSheetOf(ByVal Class As String)
    Dim d As ModuleDoc, p As ProjectDoc, s As String, rows As String
    If Not mHelp.Model.Ready Then Exit Sub
    If Not mPlanDoc Is Nothing Then Set p = mPlanDoc.Project
    If Not mShown(mNow) Is Nothing Then Set p = mShown(mNow).Project
    If p Is Nothing Then Exit Sub
    If LCase$(Left$(Class, InStr(Class & ".", ".") - 1)) = LCase$(p.Name) Then Set d = Work.DocNamed(p, Mid$(Class, InStr(Class, ".") + 1))
    If Not d Is Nothing Then
        If d.OpenText() <> "" Then Exit Sub
        s = Replace(d.FileText(), vbCrLf, vbLf)
        If InStr(1, d.Buffer.Head, "PropertyPages ", vbTextCompare) > 0 Then rows = "(Custom)" & vbTab & PK_CUSTOM & vbLf
    Else
        rows = "(Custom)" & vbTab & PK_CUSTOM & vbLf
    End If
    PutSheet Class, rows & mHelp.Model.SheetOf(Class, s)
End Sub

Private Sub Stage_LiveChanged(Index As Integer, ByVal It As FormItem)
    On Error GoTo Fault
    If Not mPlan Is Nothing Then If mPlan.IsPicked(It) Then mPropsLate = True
    Exit Sub
Fault:
    Oops "Stage_LiveChanged"
End Sub

' A control's own property: the live control gets it.
Private Sub mPlan_OwnSet(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant, Taken As Boolean, Problem As String)
    Dim h As Long
    On Error GoTo Fault
    For h = 0 To 1
        If mForm(h) And Not Taken And Problem = "" Then If Stage(h).Design Is mPlan Then Taken = Stage(h).SetOwn(It, Name, Value, Problem)
    Next
    Exit Sub
Fault:
    Oops "mPlan_OwnSet"
End Sub

Private Sub PropertyList_CustomAsked()
    Dim h As Long, s As String, t As Single, l As Single
    On Error GoTo Fault
    If mPlan Is Nothing Then Exit Sub
    s = "The form is not shown"
    For h = 0 To 1
        If mForm(h) Then
            If Stage(h).Design Is mPlan Then
                LetToFront LiveFor(mPlanDoc.Project).ProcessId
                Me.Enabled = False
                l = Me.Left / Screen.TwipsPerPixelX: t = Me.Top / Screen.TwipsPerPixelY
                s = Stage(h).OpenPages(mPlan.Lead, l, t, l + Me.Width / Screen.TwipsPerPixelX, t + Me.Height / Screen.TwipsPerPixelY, OwnerFor(Me.hWnd))
                Me.Enabled = True
                Me.SetFocus
                Exit For
            End If
        End If
    Next
    If s <> "" Then MsgBox s, vbInformation, IDE_NAME
    Exit Sub
Fault:
    Me.Enabled = True
    Oops "PropertyList_CustomAsked"
End Sub

Private Sub ShowTabs()
    Dim h As Long, k As Long, d As ModuleDoc, v As DocView
    For h = 0 To 1
        Tabs(h).Count = mDocs(h).Count
        For k = 1 To mDocs(h).Count
            Set v = mDocs(h)(k)
            Set d = v.Doc
            Tabs(h).SetTab k - 1, d.Name & IIf(d.HasForm, IIf(v.AsForm, " (Form)", " (Code)"), "") & IIf(d.IsLibrary, " (library)", IIf(d.CopyOf <> "", " (copy)", "")), d.Dirty And Not d.IsLibrary
            If d Is mShown(h) And v.AsForm = mForm(h) Then Tabs(h).Chosen = k - 1
        Next
        Tabs(h).Active = (h = mNow)
        Tabs(h).Draw
    Next
End Sub

Private Sub Tabs_Picked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    mNow = Index
    PutView Index, Which + 1
    ShowTabs
    FocusHalf
    Exit Sub
Fault:
    Oops "Tabs_Picked"
End Sub

Private Sub Tabs_CloseAsked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    CloseTab Index, Which + 1
    Exit Sub
Fault:
    Oops "Tabs_CloseAsked"
End Sub

Private Sub Tabs_MenuAsked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    PopupMenu MenuWindow
    Exit Sub
Fault:
    Oops "Tabs_MenuAsked"
End Sub

Private Sub PutView(ByVal Half As Long, ByVal K As Long)
    Dim v As DocView
    Set v = mDocs(Half)(K)
    PutInto Half, v.Doc, v.AsForm
End Sub

' A closed tab keeps its text: nothing is lost by it.
Private Sub CloseTab(ByVal Half As Long, ByVal K As Long)
    Dim v As DocView
    If K < 1 Or K > mDocs(Half).Count Then Exit Sub
    Set v = mDocs(Half)(K)
    mDocs(Half).Remove K
    If v.Doc Is mShown(Half) And v.AsForm = mForm(Half) Then
        If K > mDocs(Half).Count Then K = mDocs(Half).Count
        If K > 0 Then PutView Half, K Else PutInto Half, Nothing
    End If
    ShowTabs
End Sub

Private Sub ForgetDoc(ByVal Doc As ModuleDoc)
    Dim h As Long, k As Long
    For h = 0 To 1
        For k = mDocs(h).Count To 1 Step -1
            If mDocs(h)(k).Doc Is Doc Then CloseTab h, k
        Next
    Next
    If mRunDoc Is Doc Then Set mRunDoc = Nothing
    If mPlanDoc Is Doc Then Set mPlanDoc = Nothing: Set mPlan = Nothing
End Sub

Private Sub SplitView(ByVal Yes As Boolean)
    mSplit = Yes
    If Yes Then
        ' (a form stands beside its code)
        If mDocs(1).Count = 0 And Not mShown(0) Is Nothing Then ShowDoc mShown(0), 1, mShown(0).HasForm And Not mForm(0)
    Else
        mNow = 0
    End If
    CheckMenu "View", "split", Yes
    Arrange
    ShowTabs
    UpdateCommands
End Sub

' Goes to a line (from 0) of a module, and remembers where the cursor was.
Private Sub GoTo1(ByVal Doc As ModuleDoc, ByVal L As Long, ByVal C As Long)
    If Doc Is Nothing Then Exit Sub
    Remember
    ShowDoc Doc
    If Not mShown(mNow) Is Doc Then Exit Sub
    Code(mNow).GoToLine L, C
    Code(mNow).SetFocus
End Sub

Private Sub Remember()
    If CodeNow() Is Nothing Then Exit Sub
    mTrail.Add mShown(mNow).Path & "|" & Code(mNow).CaretL & "|" & Code(mNow).CaretC
    If mTrail.Count > 50 Then mTrail.Remove 1
End Sub

Private Sub GoBack()
    Dim w() As String, d As ModuleDoc
    If mTrail.Count = 0 Then Exit Sub
    w = Split(mTrail(mTrail.Count), "|")
    mTrail.Remove mTrail.Count
    Set d = Work.DocAt(w(0))
    If d Is Nothing Then Set d = LibraryOpen(w(0))
    If d Is Nothing Then Exit Sub
    ShowDoc d
    Code(mNow).GoToLine Val(w(1)), Val(w(2))
End Sub

Private Function ProjectNow() As ProjectDoc
    Dim d As ModuleDoc, w() As String
    If Not mPropDoc Is Nothing And ActiveControl Is ProjectList Then Set ProjectNow = mPropDoc.Project: Exit Function
    w = Split(ProjectList.RowKey(ProjectList.Chosen) & ":", ":")
    If Left$(w(0), 1) = "p" And w(1) = "" And ActiveControl Is ProjectList Then If Val(Mid$(w(0), 2)) <= Work.Projects.Count Then Set ProjectNow = Work.Projects(Val(Mid$(w(0), 2))): Exit Function
    If Not mShown(mNow) Is Nothing Then
        Set ProjectNow = mShown(mNow).Project
        If mShown(mNow).FromLibrary Then Set ProjectNow = mShown(mNow).ForProject
    ElseIf Not mPropDoc Is Nothing Then
        Set ProjectNow = mPropDoc.Project
    End If
    If ProjectNow Is Nothing Then Set ProjectNow = Work.Startup
End Function

Private Sub ShowCaption()
    Dim s As String, p As ProjectDoc
    If Work Is Nothing Then Exit Sub
    Set p = Work.Startup
    s = IDE_NAME
    If Not p Is Nothing Then
        s = p.Name & " - " & IDE_NAME & " ["
        Select Case mDesk.State
        Case dskCompiling: s = s & "compiling]"
        Case dskRunning: s = s & "run]"
        Case dskBreak: s = s & "break]"
        Case Else: s = s & "design]"
        End Select
    End If
    If Not mShown(mNow) Is Nothing Then s = s & " - [" & mShown(mNow).Name & IIf(mForm(mNow), " (Form)]", " (Code)]")
    If Caption <> s Then Caption = s
End Sub

' Shift+F2: shows where a name is declared, in std-lib too.
Private Sub GoToDefinition(ByVal Doc As ModuleDoc, ByVal L As Long, ByVal C As Long)
    Dim chain As String, path As String, line As Long, note As String, d As ModuleDoc, s As String
    chain = ChainAt(Doc.Buffer, L, C)
    If chain = "" Then
        chain = Code(mNow).NameAt(L, C, line, line)
        Say IIf(chain = "", "There is no name at the cursor.", "'" & chain & "' is a part of the language itself: there is no source to show.")
        Exit Sub
    End If
    mHelp.Model.Stand Doc, L
    If mHelp.Model.DefinitionOf(chain, L, C, path, line, note) Then
        Set d = Work.DocAt(path)
        If d Is Nothing Then
            Set d = LibraryDoc(path)
            Set d.ForProject = IIf(Doc.FromLibrary, Doc.ForProject, Doc.Project)
        End If
        s = d.OpenText()
        If s = "" And Not Doc.IsLibrary Then ToCopy d, Doc.Project, line
        If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: Exit Sub
        line = d.Buffer.LineAt(line)
        If line < 0 Then line = 0
        GoTo1 d, line, 0
        If note = "" And d.IsLibrary Then note = d.Name & " belongs to the standard library (" & d.Path & "): it can be read here, not changed."
    End If
    Say note
End Sub

' D and FileLine are a procedure of the library: where Project has a changed copy of it, that is what its code calls, so they become the copy.
Private Sub ToCopy(ByRef D As ModuleDoc, ByVal Project As ProjectDoc, ByRef FileLine As Long)
    Dim f As String, c As ModuleDoc, kind As String, top As Long, name As String, s As String
    If Not D.IsLibrary Or Project Is Nothing Then Exit Sub
    f = NameInLibrary(Project, D.Path)
    If f = "" Then Exit Sub
    Set c = CopyDocOf(Project, f)
    If c Is Nothing Then Exit Sub
    If c.OpenText() <> "" Then Exit Sub
    name = ProcedureAt(D.Buffer, D.Buffer.LineAt(FileLine), kind, top)
    If name = "" Then Exit Sub
    s = RowOf(CompareCopy(D.FileText(), c.FileText()), kind, name)
    If Left$(s, 8) <> "changed " Then Exit Sub
    FileLine = Val(Split(s, " ")(3))
    Set D = c
End Sub

Private Function LibraryOpen(ByVal Path As String) As ModuleDoc
    Dim d As ModuleDoc
    For Each d In mLibrary
        If FileKey(d.Path) = FileKey(Path) Then Set LibraryOpen = d: Exit Function
    Next
End Function

' A module of std-lib, to look at.
Private Function LibraryDoc(ByVal Path As String) As ModuleDoc
    Dim d As ModuleDoc
    Path = FullPath("", Path)
    Set LibraryDoc = LibraryOpen(Path)
    If Not LibraryDoc Is Nothing Then Exit Function
    Set d = New ModuleDoc
    d.FromLibrary = True
    d.Path = Path
    d.Kind = KindOfFile(Path)
    d.Name = NameInFile(Path)
    mLibrary.Add d
    Set LibraryDoc = d
End Function

Private Function KindOfFile(ByVal Path As String) As String
    Select Case Extension(Path)
    Case "bas": KindOfFile = "module"
    Case "cls": KindOfFile = "class"
    Case "frm": KindOfFile = "form"
    Case "ctl": KindOfFile = "usercontrol"
    Case "pag": KindOfFile = "propertypage"
    Case "dob": KindOfFile = "userdocument"
    End Select
End Function

' The user begins to change a module of the library in another project: the one place that is called for it (ide/DESIGN.md "Changing the library").
' The change goes into a copy, so what was typed is not put in here: always False.
Private Function MayChangeLibrary(ByVal Doc As ModuleDoc) As Boolean
    Dim p As ProjectDoc, f As String, name As String, kind As String, top As Long, why As String, needs As String, w() As String, k As Long, n As Long, c As ModuleDoc, l As Long, own As String, folder As String, answer As Long, row As Long, took As String
    If mAsked Then Exit Function
    If mDesk.State <> dskDesign Then Say Doc.Name & " belongs to the standard library: a copy of it for the project can be made in design mode.": Exit Function
    If Doc.FromLibrary Then Set p = Doc.ForProject Else Set p = Doc.Project
    If p Is Nothing Then Set p = Work.Startup
    f = NameInLibrary(p, Doc.Path)
    If f = "" Then Say Doc.Path & " belongs to a library that " & p.Name & " does not use: it is not changed from here.": Exit Function
    If mShown(mNow) Is Doc And Not mForm(mNow) Then row = Code(mNow).CaretL: name = ProcedureAt(Doc.Buffer, row, kind, top)
    ' it is in the project already
    Set c = CopyDocOf(p, f)
    If Not c Is Nothing And name <> "" Then
        If c.OpenText() = "" Then
            l = LineOfPart(c, Doc.FileText(), kind, name)
            If l >= 0 Then GoTo1 c, l + IIf(row > top, row - top, 0), 0: Say name & " is in the project already (" & FilePart(c.Path) & "): change it here.": Exit Function
        End If
    End If
    If name = "" Then
        why = "The cursor is in no procedure. Only procedures can be changed in a project's own copy; declarations need a copy of the library."
    ElseIf Doc.HasForm Then
        why = Doc.Name & " is a form of the library: only procedures of its modules and classes can be copied one by one."
    Else
        why = CopyRefusal(Doc.Name, name)
        If why <> "" Then why = why & "."
    End If
    If why = "" Then
        w = Split(CopyNeeds(Doc.FileText(), Doc.Name, name, kind), vbLf)
        For k = 0 To UBound(w)
            If w(k) <> "" And LCase$(w(k)) <> LCase$(kind & " " & name) Then
                n = n + 1
                If n <= 12 Then needs = needs & IIf(needs = "", "", ", ") & Mid$(w(k), InStr(w(k), " ") + 1)
            End If
        Next
        If n > 12 Then needs = needs & " and " & n - 12 & " more"
    End If
    If FileKey(FullPath("", LibraryOf(p))) <> FileKey(FullPath("", LibraryFolder())) Then own = LibraryOf(p)
    folder = JoinPath(FolderForNew(p), "std-lib")
    mAsked = True
    answer = CopyBox.Ask(name, why, needs, own, folder)
    Unload CopyBox
    If answer > 0 And p.Path = "" Then
        If MsgBox("The copy stands beside the project, which has no file yet. Save the project now?", vbQuestion + vbOKCancel, IDE_NAME) <> vbOK Then answer = 0
        If answer > 0 Then If Not SaveProject(p, False) Then answer = 0
    End If
    If answer = 1 Then
        why = TakeCopy(p, f, Doc.FileText(), Doc.Name, name, kind, c, l, took)
        If why <> "" Then
            MsgBox why, vbExclamation, IDE_NAME
        Else
            Edited1
            FillProject
            GoTo1 c, l + IIf(row > top, row - top, 0), 0
            Say name & " is the project's own now (" & FilePart(c.Path) & "): change it here. The library keeps its original."
        End If
    ElseIf answer = 2 Then
        OwnLibrary p, Doc.Path, f, IIf(own = "", folder, ""), row
    End If
    mAsked = False
End Function

' Project gets a library of its own, a copy in Folder ("": it has one), and that is opened where the cursor was: line Row of the file Path, which is File in it.
Private Sub OwnLibrary(ByVal Project As ProjectDoc, ByVal Path As String, ByVal File As String, ByVal Folder As String, ByVal Row As Long)
    Dim s As String, missing As String, d As ModuleDoc
    If Folder <> "" Then
        Folder = FullPath(Project.Folder, Folder)
        Screen.MousePointer = vbHourglass
        s = CopyFolder(LibraryOf(Project), Folder)
        Screen.MousePointer = vbDefault
        If s <> "" Then MsgBox "The library was not copied: " & s, vbExclamation, IDE_NAME: Exit Sub
        Project.PutSetting "Library", WrittenPath(Project.Folder, Folder), True
        Path = FullPath(Folder, Replace(File, "/", PathSeparator()))
    End If
    s = LibraryProject(Path)
    If s <> "" Then s = Work.OpenFile(s, missing) Else s = "There is no project file beside " & Path & "."
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: Exit Sub
    TidyLives
    Edited1
    FillProject
    ShowCaption
    Set d = Work.DocAt(Path)
    If Not d Is Nothing Then GoTo1 d, Row, 0
    Say FilePart(Path) & " belongs to " & Project.Name & "'s own library now, and can be changed here."
End Sub

' For CompareBox.
Public Function MayChangeCopy(ByVal Doc As ModuleDoc) As Boolean
    MayChangeCopy = MayChange(Doc)
End Function

Public Sub CopyChanged()
    Code(0).Draw: Code(1).Draw
    Edited1
    mListLate = True: mTabsLate = True
End Sub

Private Sub CompareCopies(ByVal Project As ProjectDoc, ByVal Newest As Boolean)
    Dim d As ModuleDoc, name As String, kind As String, top As Long
    If Not Newest Then Set d = mShown(mNow)
    If Not d Is Nothing Then If d.CopyOf = "" Or Not d.Project Is Project Then Set d = Nothing
    If Not d Is Nothing Then name = ProcedureAt(d.Buffer, Code(mNow).CaretL, kind, top)
    If Not CompareBox.Look(Project, d, name) Then Say "The project has no changed copy of a procedure of the library." Else Unload CompareBox
End Sub

' A project was opened: are there copies whose original in the library is another one now?
Private Sub LookForNewer()
    Dim p As ProjectDoc, s As String, w() As String, k As Long, t As String
    For Each p In Work.Projects
        s = NewerIn(p)
        If s <> "" Then
            w = Split(s, vbLf)
            t = ""
            For k = 0 To UBound(w) - 1
                If k < 15 Then t = t & vbCrLf & "    " & Mid$(Split(w(k), vbTab)(0), InStr(w(k), " ") + 1) & "  (" & Split(w(k), vbTab)(1) & ")"
            Next
            If UBound(w) > 15 Then t = t & vbCrLf & "    and " & UBound(w) - 15 & " more"
            If MsgBox("The library has a new version of procedures that " & p.Name & " has its own copy of:" & vbCrLf & t & vbCrLf & vbCrLf & "The program goes on using your copies. Compare them now?", vbQuestion + vbYesNo, IDE_NAME) = vbYes Then CompareCopies p, True
        End If
    Next
End Sub

' ---------------------------------------------------------------- the editors' events

Private Sub Code_Entered(Index As Integer)
    On Error GoTo Fault
    If mNow <> Index Then
        mNow = Index
        ShowTabs
        ShowCaption
        FillProperties
        UpdateCommands
        DrawStatus
    End If
    Exit Sub
Fault:
    Oops "Code_Entered"
End Sub

' The empty half was clicked: what is opened next comes here.
Private Sub Bare_GotFocus(Index As Integer)
    On Error GoTo Fault
    Code_Entered Index
    Exit Sub
Fault:
    Oops "Bare_GotFocus"
End Sub

Private Sub Code_CaretMoved(Index As Integer)
    On Error GoTo Fault
    mHeadsLate = True
    If Index = mNow Then DrawStatus
    Exit Sub
Fault:
    Oops "Code_CaretMoved"
End Sub

' One Undo takes back a name's capitals in every module that got them with it.
Private Sub Code_Repeated(Index As Integer, ByVal Back As Boolean, ByVal Link As Long)
    Dim d As ModuleDoc
    On Error GoTo Fault
    If mShown(Index) Is Nothing Then Exit Sub
    If mShown(Index).Buffer.WasWhole Then
        Set d = mShown(Index)
        d.CaretL = Code(Index).CaretL: d.CaretC = Code(Index).CaretC: d.TopLine = Code(Index).TopLine
        AllShown d
    End If
    If Link = 0 Then Exit Sub
    If mShown(Index).Project Is Nothing Then Exit Sub
    HoldCode True
    RepeatOthers mShown(Index).Project.Docs, mShown(Index).Buffer, Back, Link
    HoldCode False
    Exit Sub
Fault:
    HoldCode False
    Oops "Code_Repeated"
End Sub

Private Sub Code_Edited(Index As Integer)
    On Error GoTo Fault
    Edited1
    If Not mRunDoc Is Nothing Then If mShown(Index) Is mRunDoc Then PlaceRunning
    Exit Sub
Fault:
    Oops "Code_Edited"
End Sub

' Tools > Procedure Attributes, for the procedure that the caret is in.
Private Sub EditNotes()
    Dim b As TextBuffer, k As Long, name As String, pages As String, d As ModuleDoc, p As ProjectDoc, s As String
    Set b = mShown(mNow).Buffer
    Set p = mShown(mNow).Project
    k = mHelp.Model.ProcTop(b, Code(mNow).CaretL)
    If k >= 0 Then ProcStart b.Item(k), name
    If Not p Is Nothing Then
        For Each d In p.Docs
            If d.Kind = "propertypage" Then pages = pages & "|" & d.Name
        Next
        s = p.Setting("HelpFile")
    End If
    If Not MayChange(mShown(mNow), "the attributes of procedures are part of its classes") Then Exit Sub
    If NotesBox.Edit(b, name, pages, s) Then
        k = Code(mNow).CaretL
        Code(mNow).GoToLine IIf(k < b.Count, k, b.Count - 1), 0
        Edited1
    End If
    Unload NotesBox
End Sub

Private Sub Edited1()
    mEditNo = mEditNo + 1
    mEditAt = Timer
    mTabsLate = True
End Sub

Private Sub Code_LinesDone(Index As Integer, ByVal First As Long, ByVal Last As Long)
    Dim k As Long, b As TextBuffer, wrong As String, t As String, j As Long, d As ModuleDoc, said() As SaidName, inLine() As Long, count As Long
    On Error GoTo Fault
    Set d = mShown(Index)
    If d Is Nothing Then Exit Sub
    Set b = d.Buffer
    If Last >= b.Count Then Last = b.Count - 1
    TidyLines d, First, Last, said, inLine, count
    If OptSyntaxBox And First = Last And Not mTicking Then
        ' (all lines of the statement)
        k = First
        Do While k > 0
            If Not GoesOn(b.Item(k - 1)) Then Exit Do
            k = k - 1
        Loop
        t = b.Item(k): j = k
        If GoesOn(b.Item(Last)) Then Exit Sub
        Do While GoesOn(b.Item(j)) And j < b.Count - 1
            j = j + 1
            t = t & vbCrLf & b.Item(j)
        Loop
        wrong = LineProblem(t, mHelp.Model.ProcTop(b, k) >= 0)
        If wrong <> "" Then MsgBox "Compile error:" & vbCrLf & vbCrLf & wrong, vbExclamation, IDE_NAME
    End If
    j = b.StepsDone
    mCheckSoon = True
    If wrong = "" And count > 0 And b.StepsDone >= j Then SpreadNames d, said, inLine, count
    Exit Sub
Fault:
    Oops "Code_LinesDone"
End Sub

' Writes the lines as VB6 does. Said: the names that they declare, which keep the capitals that were typed; InLine: the first line of each one's statement.
Private Sub TidyLines(ByVal D As ModuleDoc, ByVal First As Long, ByVal Last As Long, ByRef Said() As SaidName, ByRef InLine() As Long, ByRef Count As Long)
    Dim b As TextBuffer, near As NameBook, own As NameBook, k As Long, j As Long, past As Long, n As Long, s As String, t As String, inProc As Boolean, isComment As Boolean
    Dim block As String, hidden As Boolean, a() As SaidName, nm As String, head As String, w As String, p() As Piece, m As Long
    Set b = D.Buffer
    ReDim Said(0 To 15): ReDim InLine(0 To 15)
    Count = 0
    k = First
    Do While k > 0
        If Not GoesOn(b.Item(k - 1)) Then Exit Do
        k = k - 1
    Loop
    mHelp.Model.Stand D, k
    Set near = mHelp.Model.NearNames
    j = mHelp.Model.ProcTop(b, k)
    inProc = (j >= 0 And j < k)
    If Not inProc Then block = BlockAt(b, k, hidden)
    Do While k <= Last
        t = Joined(b, k, False, past)
        nm = "": head = ""
        If ProcStart(t, nm) <> "" Then
            If k > First Then mHelp.Model.Stand D, k, True: Set near = mHelp.Model.NearNames
            inProc = False: block = ""
            nm = mHelp.Model.HandlerSpelled(nm, head)
        ElseIf block <> "" Then
            If LCase$(LTrim$(t)) Like "end *" Then block = ""
        End If
        Set own = near
        n = NamesSaid(t, inProc, block, hidden, a)
        If n > 0 Then
            Set own = New NameBook
            Set own.Under = near: Set own.Members = near.Members
            If Count + n > UBound(Said) Then ReDim Preserve Said(0 To 2 * (Count + n)): ReDim Preserve InLine(0 To 2 * (Count + n))
            For j = 0 To n - 1
                If a(j).IsProc And nm <> "" Then a(j).Name = nm
                If a(j).Seen = IN_PROC And head <> "" Then a(j).Name = ParameterIn(head, a(j).Name)
                own.Add a(j).Name
                Said(Count) = a(j): InLine(Count) = k
                Count = Count + 1
                mHelp.Model.Declares a(j)
            Next
        End If
        isComment = False
        For j = k To past
            s = b.Item(j)
            If j >= First And j <= Last Then
                s = TidyLine(s, own, isComment, j > k)
                If Last - First < 100 And Not isComment Then s = MembersSpelled(s, near.Members, j > k)
                If s <> b.Item(j) Then b.Change j, 0, j, Len(b.Item(j)), s
            End If
            If Not isComment Then isComment = EndsInComment(s)
        Next
        If nm <> "" Or ProcStart(t) <> "" Then inProc = Not (LCase$(t) Like "*: end *")
        If inProc Then If IsProcEnd(t) Then inProc = False
        If Not inProc And block = "" Then
            w = StartWords(t, 1)
            If w = "type" Or w = "enum" Then block = w: hidden = LCase$(LTrim$(t)) Like "private*"
        End If
        k = past + 1
    Loop
End Sub

' A parameter of a handler is written as the event declares it.
Private Function ParameterIn(ByVal Header As String, ByVal Name As String) As String
    Dim a() As SaidName, n As Long, k As Long
    ParameterIn = Name
    n = NamesSaid(Header, False, "", False, a)
    For k = 1 To n - 1
        If LCase$(a(k).Name) = LCase$(Name) Then ParameterIn = a(k).Name: Exit Function
    Next
End Function

' Names after a dot that several things have, written in different ways: the object before the dot says which one it is.
Private Function MembersSpelled(ByVal Text As String, ByVal Book As NameBook, ByVal GoesOnHere As Boolean) As String
    Dim p() As Piece, n As Long, k As Long, s As String, w As String, chain As String
    MembersSpelled = Text
    If InStr(Text, ".") + InStr(Text, "!") = 0 Or Book Is Nothing Then Exit Function
    n = Pieces(Text, p)
    For k = 1 To n - 1
        If p(k).Kind = PC_NAME Then
            s = Mid$(Text, p(k - 1).At, 1)
            w = Mid$(Text, p(k).At, p(k).Size)
            If (s = "." Or s = "!") And Book.IsTwice(w) Then
                chain = ChainTo(Text, p, k)
                s = mHelp.Model.MemberSpelled(chain)
                If Len(s) = Len(w) And LCase$(s) = LCase$(w) Then Mid$(MembersSpelled, p(k).At, Len(s)) = s
            End If
        End If
    Next
End Function

' The capitals of declarations that were typed go to every place that means them, in all modules of the project (Spelling).
Public Sub SpreadNames(ByVal D As ModuleDoc, ByRef Said() As SaidName, ByRef InLine() As Long, ByVal Count As Long, Optional ByVal IsTyped As Boolean = True)
    Dim docs As Collection, doubts() As DoubtfulPlace, n As Long, k As Long, changed As Long, path As String, line As Long, note As String, last As Long, lastDoc As ModuleDoc, c As Long, own As String, isWide As Boolean, were() As Long, all As Collection
    If Not D.Project Is Nothing And D.CopyOf = "" Then Set docs = D.Project.Docs
    ' (of a whole module that was pasted, only what is in it)
    If Count > 40 Then Set docs = Nothing
    For k = 0 To Count - 1
        If Said(k).Seen = IN_PROJECT Then isWide = True
    Next
    HoldCode True
    If isWide Then Set all = docs
    were = BeginTogether(all, D, IsTyped)
    changed = SpreadCapitals(docs, D, Said, InLine, Count, mHelp.Model.LibraryNames, doubts, n)
    own = FileKey(FullPath("", D.PlaceForCompiler))
    last = -1
    For k = 0 To n - 1
        If Not doubts(k).Doc Is lastDoc Or doubts(k).Line <> last Then
            Set lastDoc = doubts(k).Doc: last = doubts(k).Line
            mHelp.Model.Stand lastDoc, last
        End If
        c = doubts(k).At
        If mHelp.Model.DefinitionOf(ChainAt(lastDoc.Buffer, last, c), last, c, path, line, note) Then
            If FileKey(FullPath("", path)) = own Then lastDoc.Buffer.Change last, c, last, c + Len(doubts(k).Name), doubts(k).Name: changed = changed + 1
        End If
    Next
    EndTogether all, D, were
    HoldCode False
    If changed = 0 Then Exit Sub
    Edited1
End Sub

Private Sub HoldCode(ByVal IsHeld As Boolean)
    Dim h As Long
    For h = 0 To 1
        If Not mShown(h) Is Nothing And Not mForm(h) Then If IsHeld Then Code(h).Hold Else Code(h).Release
    Next
End Sub

' The same for a module or a control that got other capitals in its properties.
Private Sub SpreadOne(ByVal D As ModuleDoc, ByVal Name As String)
    Dim a(0 To 0) As SaidName, at(0 To 0) As Long
    If D.OpenText() <> "" Then Exit Sub
    a(0).Name = Name
    a(0).Seen = IN_PROJECT
    If LCase$(Name) = LCase$(D.Name) Then a(0).IsType = True: a(0).IsWide = True Else a(0).IsObject = True
    mHelp.Model.Declares a(0)
    SpreadNames D, a, at, 1, False
End Sub

' The check has found that the program that is on cannot take a change: the user is asked, as in VB6, once its line was left and nobody types. AtOnce: the
' program is to go on now. True: the user was asked.
Private Function AskRestart(ByVal AtOnce As Boolean) As Boolean
    Dim d As ModuleDoc, rows() As String, w() As String, k As Long, h As Long, now1 As String, v As Variant, l As Long, isIn As Boolean
    If mProblems = "" Or mProblemsFor <> mEditNo Or mProblemsOf <> mDesk.ProgramNo Or mAsked Then Exit Function
    If mDesk.State <> dskBreak And mDesk.State <> dskRunning Then Exit Function
    If Not AtOnce Then If Abs(Timer - mEditAt) < 0.5 Or Not Screen.ActiveForm Is Me Or Not IsInFront() Then Exit Function
    rows = Split(mProblems, vbLf)
    For k = 0 To UBound(rows) - 1
        w = Split(rows(k), vbTab)
        Set d = Work.DocAt(w(0))
        If Not d Is Nothing Then If Not mDesk.IsOf(d) Or d.Buffer Is Nothing Then Set d = Nothing
        If Not d Is Nothing And w(3) <> "" Then If Not mDesk.IsRunning(d, w(3)) Then Set d = Nothing
        If w(4) = mTakenBack And Not AtOnce Then Set d = Nothing
        If Not d Is Nothing Then
            now1 = "": isIn = False
            For Each v In Split(w(1), ",")
                l = d.Buffer.LineOf(d.LineMeant(Val(v), True))
                If l >= 0 Then
                    now1 = now1 & IIf(now1 = "", "", ",") & l
                    For h = 0 To 1
                        If mShown(h) Is d And Not mForm(h) Then If Code(h).ListOpen Or Code(h).HasCaret And d.Buffer.IsInOne(l, Code(h).CaretL) Then isIn = True
                    Next
                End If
            Next
            If AtOnce Or Not isIn Then Exit For
        End If
    Next
    If k >= UBound(rows) Then Exit Function
    AskRestart = True
    mAsked = True
    If MsgBox("This change needs a restart: " & w(4) & "." & vbCrLf & vbCrLf & "OK ends the program and keeps the change: F5 starts it again. Cancel takes the change back.", vbExclamation + vbOKCancel, IDE_NAME) = vbOK Then
        mDesk.EndAndWait
    Else
        mTakenBack = w(4)
        d.Buffer.PutLinesBack now1, w(2)
        TextsPutBack
    End If
    mAsked = False
End Function

' Before the stopped program goes on: the lines that were changed are done. False: it does not.
Private Function BeforeGoingOn() As Boolean
    LookOutside True, Nothing
    LeaveEditors
    BeforeGoingOn = Not AskRestart(True)
End Function

Private Sub Code_Typed(Index As Integer, ByVal Letter As String)
    On Error GoTo Fault
    If Not mShown(Index) Is Nothing Then mHelp.Typed Code(Index), mShown(Index), Letter
    Exit Sub
Fault:
    Oops "Code_Typed"
End Sub

Private Sub Code_BeforeChange(Index As Integer, Cancel As Boolean)
    On Error GoTo Fault
    Cancel = Not MayChange(mShown(Index), "")
    Exit Sub
Fault:
    Oops "Code_BeforeChange"
End Sub

' The user begins to change Doc. Why: why a program that is on cannot take that, "" for code, which it can. False: it stays as it is.
Private Function MayChange(ByVal Doc As ModuleDoc, Optional ByVal Why As String = "the design of a form cannot change while the program runs") As Boolean
    If Not Doc Is Nothing Then If Doc.IsLibrary Then MayChange = MayChangeLibrary(Doc): Exit Function
    If mDesk.State = dskDesign Then MayChange = True: Exit Function
    If mAsked Then Exit Function
    If mDesk.IsMaking Then MayChange = True: Exit Function
    If mDesk.State = dskCompiling Then
        ' (when that was for the stopped program, it is still there)
        mDesk.CancelMake
        If mDesk.State = dskDesign Then MayChange = True: Exit Function
    End If
    If Why = "" Then MayChange = True: Exit Function
    mAsked = True
    If MsgBox("This change needs a restart: " & Why & "." & vbCrLf & vbCrLf & "OK ends the program, and your change is made: F5 starts it again.", vbExclamation + vbOKCancel, IDE_NAME) = vbOK Then
        mDesk.EndAndWait
        MayChange = True
    End If
    mAsked = False
End Function

Private Sub Code_HeadAsked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    If Not mShown(Index) Is Nothing Then mHelp.ListHead Code(Index), mShown(Index), Which
    Exit Sub
Fault:
    Oops "Code_HeadAsked"
End Sub

Private Sub Code_ListTaken(Index As Integer, ByVal Purpose As Long, ByVal Which As Long, ByVal Text As String)
    On Error GoTo Fault
    If Purpose > 1 And Not mShown(Index) Is Nothing Then mHelp.TakeHead Code(Index), mShown(Index), Purpose - 1, Text
    Exit Sub
Fault:
    Oops "Code_ListTaken"
End Sub

Private Sub Code_MarginClicked(Index As Integer, ByVal Line As Long)
    On Error GoTo Fault
    If mShown(Index) Is Nothing Then Exit Sub
    ToggleBreakpoint mShown(Index), Line
    Exit Sub
Fault:
    Oops "Code_MarginClicked"
End Sub

Private Sub Code_Hovered(Index As Integer, ByVal L As Long, ByVal C As Long)
    Dim s As String, chain As String, a As Long
    On Error GoTo Fault
    If mShown(Index) Is Nothing Then Exit Sub
    a = C
    s = Code(Index).WrongAt(L, C)
    If s = "" And OptTips And mDesk.State = dskBreak Then
        If Code(Index).HasSelection And InStr(Code(Index).SelText, vbCr) = 0 And Code(Index).CaretL = L Then
            chain = Code(Index).SelText
        Else
            chain = ChainAt(Code(Index).Buffer, L, a)
        End If
        If chain <> "" Then s = mDesk.ValueTip(chain)
    End If
    If s <> "" Then Code(Index).ShowTip s, L, a, True, ByMouse:=True
    Exit Sub
Fault:
    Oops "Code_Hovered"
End Sub

Private Sub Code_MenuAsked(Index As Integer)
    On Error GoTo Fault
    UpdateCommands
    PopupMenu MenuPop
    Exit Sub
Fault:
    Oops "Code_MenuAsked"
End Sub

Private Sub Code_KeyAsked(Index As Integer, KeyCode As Integer, ByVal Shift As Integer)
    On Error GoTo Fault
    If Shift = 2 And KeyCode = vbKeySpace Then
        KeyCode = 0
        Do1 "complete"
    ElseIf Shift = 3 And KeyCode = vbKeyI Then
        KeyCode = 0
        Do1 "params"
    ElseIf Shift = 3 And KeyCode = vbKeyF2 Then
        KeyCode = 0
        Do1 "lastplace"
    End If
    Exit Sub
Fault:
    Oops "Code_KeyAsked"
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim s As String
    On Error GoTo Fault
    If KeyCode = vbKeyCancel Or (KeyCode = vbKeyPause And Shift = 2) Then
        s = "break"
    ElseIf KeyCode = vbKeyF5 And Shift = 2 Then
        s = "start"
    ElseIf KeyCode = vbKeyF4 And Shift = 2 Then
        s = "closetab"
    ElseIf KeyCode = vbKeyTab And (Shift = 2 Or Shift = 3) Then
        s = IIf(Shift = 2, "nexttab", "backtab")
    ElseIf KeyCode = vbKeyQ And Shift = 4 Then
        s = "exit"
    End If
    If s <> "" Then KeyCode = 0: Do1 s
    Exit Sub
Fault:
    Oops "Form_KeyDown"
End Sub

' ---------------------------------------------------------------- the forms that are drawn

' What the system's frame adds to the inside of a window, for each BorderStyle.
Private Sub MeasureFrames()
    Dim k As Long, r(0 To 3) As Long, dot As Double, style As Long, ex As Long
    dot = Screen.TwipsPerPixelX
#If Linux Then
    ' (the window manager gives all of them the same frame; this one has no menu)
    Load ErrorBox
    For k = 1 To 5
        mFrames(k, 0) = ErrorBox.Width - ErrorBox.ScaleX(ErrorBox.ScaleWidth, ErrorBox.ScaleMode, vbTwips)
        mFrames(k, 1) = ErrorBox.Height - ErrorBox.ScaleY(ErrorBox.ScaleHeight, ErrorBox.ScaleMode, vbTwips)
        mFrames(k, 2) = mFrames(k, 0) \ 2: mFrames(k, 3) = mFrames(k, 1) - mFrames(k, 2)
    Next
    Unload ErrorBox
#Else
    For k = 1 To 5
        style = Choose(k, &HC80000, &HCF0000, &HC80000, &HC80000, &HCC0000)
        ex = Choose(k, &H100, &H100, &H101, &H180, &H180)
        r(0) = 0: r(1) = 0: r(2) = 100: r(3) = 100
        AdjustWindowRectEx r(0), style, 0, ex
        mFrames(k, 0) = (r(2) - r(0) - 100) * dot: mFrames(k, 1) = (r(3) - r(1) - 100) * dot
        mFrames(k, 2) = -r(0) * dot: mFrames(k, 3) = -r(1) * dot
    Next
#End If
End Sub

Private Sub GiveFrames(ByVal Plan As Designer)
    Dim k As Long
    For k = 1 To 5
        Plan.PutFrame k, mFrames(k, 0), mFrames(k, 1), mFrames(k, 2), mFrames(k, 3)
    Next
    Plan.GridX = OptGridX: Plan.GridY = OptGridY: Plan.ToGrid = OptAlign
End Sub

' The commands for forms and the Properties window are about Doc now.
Private Sub LookAtPlan(ByVal Doc As ModuleDoc)
    If mPlanDoc Is Doc Then Exit Sub
    Set mPlanDoc = Doc
    Set mPlan = Nothing
    If Not Doc.HasForm Then Exit Sub
    If Doc.OpenDesign() = "" Then GiveFrames Doc.Design: Set mPlan = Doc.Design
End Sub

Private Sub mPlan_Changed()
    Dim s As String
    On Error GoTo Fault
    ' (Undo can give the form its old name back)
    If mPlan.Root.Name <> mPlanDoc.Name And Not mPlanDoc.Project Is Nothing Then
        mPlanDoc.Project.DocMoved mPlanDoc, mPlan.Root.Name, mPlanDoc.Path
        ShowCaption
        mListLate = True
    End If
    If mPlan.Respelled <> "" Then s = mPlan.Respelled: mPlan.Respelled = "": SpreadOne mPlanDoc, s
    Edited1
    mPropsLate = True
    Exit Sub
Fault:
    Oops "mPlan_Changed"
End Sub

Private Sub mPlan_Picked()
    On Error GoTo Fault
    mPropsLate = True
    Exit Sub
Fault:
    Oops "mPlan_Picked"
End Sub

Private Sub mPlan_Asking(ByVal Name As String, Yes As Boolean)
    On Error GoTo Fault
    Yes = (MsgBox("You already have a control named '" & Name & "'. Do you want to create a control array?", vbQuestion + vbYesNo, IDE_NAME) = vbYes)
    Exit Sub
Fault:
    Oops "mPlan_Asking"
End Sub

' A command while a form is drawn. False: it is not one for forms.
Private Function DoOnForm(ByVal Key As String) As Boolean
    Dim d As Designer, s As String, w() As String, l As Long, c As Long
    Set d = PlanNow()
    DoOnForm = True
    Select Case Key
    Case "copy": CopyControls d: Exit Function
    Case "selectall": d.PickAll: Exit Function
    Case "taborder"
        Stage(mNow).TabOrder = Not Stage(mNow).TabOrder
        If Stage(mNow).TabOrder Then Say TAB_HINT
        Exit Function
    Case "undo", "redo", "cut", "delete", "paste", "tofront", "toback", "lock"
    Case Else
        If InStr("align |size |across |down |center |", Left$(Key, InStr(Key & " ", " ")) & "|") = 0 Then DoOnForm = False: Exit Function
    End Select
    If Not MayChange(mShown(mNow)) Then Exit Function
    w = Split(Key & " ", " ")
    Select Case w(0)
    Case "undo", "redo"
        ' (the form that was there before the file was read again is the step before the first one)
        If IIf(w(0) = "undo", d.UndoLabel, d.RedoLabel) <> "" Then
            If w(0) = "undo" Then d.Undo Else d.Redo
        ElseIf mShown(mNow).Buffer.NextIsWhole(w(0) = "undo") Then
            If w(0) = "undo" Then mShown(mNow).Buffer.Undo l, c Else mShown(mNow).Buffer.Redo l, c
            mShown(mNow).CaretL = l: mShown(mNow).CaretC = c
            AllShown mShown(mNow)
            Edited1
        End If
    Case "cut": CopyControls d: d.Delete
    Case "delete": d.Delete
    Case "paste"
        s = Clipboard.GetText(vbCFText)
        If Left$(s, 6) <> "Begin " Then Say "There are no controls on the clipboard.": Exit Function
        ' (their pictures are known only when they were copied here)
        If s = mClipText Then s = d.Paste(s, mClipBin) Else s = d.Paste(s, Nothing)
        If s <> "" Then Say s
    Case "tofront": d.PutOrder True
    Case "toback": d.PutOrder False
    Case "lock": d.PutLocked Not d.Locked
    Case "align": d.AlignTo w(1)
    Case "size": d.SameSize w(1)
    Case "across": d.PutGaps False, w(1)
    Case "down": d.PutGaps True, w(1)
    Case "center": d.Center w(1) = "down"
    End Select
    UpdateCommands
End Function

' The tools for the forms of a project: VB's own controls, the project's, and those of the libraries that it names.
Private Sub FillTools(ByVal Doc As ModuleDoc)
    Dim d As ModuleDoc, own As String, s As String, maps As String, n As Long
    If Not Doc.Project Is Nothing Then
        own = OwnTools(Doc)
        s = HostTools(Doc.Project)
        For Each d In Doc.Project.Docs
            If d.Kind = "usercontrol" Then
                n = n + 1
                If d.OpenText() = "" Then maps = maps & "/" & BitmapLine(d.Buffer.Head) & n
            End If
        Next
    End If
    If own & "/" & s & maps & (Doc.Kind = "form") = mToolsFor Then Exit Sub
    mToolsFor = own & "/" & s & maps & (Doc.Kind = "form")
    Tools2.SetTools own, s, Doc.Kind = "form"
    If Doc.Project Is Nothing Then Exit Sub
    For Each d In Doc.Project.Docs
        If d.Kind = "usercontrol" Then Tools2.SetColors Doc.Project.Name & "." & d.Name, ToolColors(d, ToolPad)
    Next
End Sub

Private Function BitmapLine(ByVal Head As String) As String
    Dim p As Long
    p = InStr(Head, "   ToolboxBitmap ")
    If p > 0 Then BitmapLine = Mid$(Head, p + 17, InStr(p, Head & vbLf, vbLf) - p - 17)
End Function

Private Sub Tools2_ToolPicked(ByVal Class As String, ByVal Keep As Boolean)
    On Error GoTo Fault
    UseTool Class, Keep
    Exit Sub
Fault:
    Oops "Tools2_ToolPicked"
End Sub

Private Sub UseTool(ByVal Class As String, ByVal Keep As Boolean)
    Dim h As Long
    For h = 0 To 1
        Stage(h).UseTool Class, Keep
    Next
End Sub

Private Sub Tools2_ToolPut(ByVal Class As String)
    On Error GoTo Fault
    UseTool "", False
    Tools2.Choose1 ""
    If mForm(mNow) Then Stage(mNow).PutInMiddle Class: Stage(mNow).SetFocus
    Exit Sub
Fault:
    Oops "Tools2_ToolPut"
End Sub

Private Sub Tools2_CloseAsked()
    On Error GoTo Fault
    Do1 "toolbox"
    Exit Sub
Fault:
    Oops "Tools2_CloseAsked"
End Sub

Private Sub Stage_ToolDone(Index As Integer)
    On Error GoTo Fault
    UseTool "", False
    Tools2.Choose1 ""
    If mSay = TAB_HINT And Not Stage(Index).TabOrder Then Say ""
    UpdateCommands
    Exit Sub
Fault:
    Oops "Stage_ToolDone"
End Sub

' A new control of a library: the form names the library at its top.
Private Sub Stage_ControlNew(Index As Integer, ByVal Class As String)
    Dim s As String
    On Error GoTo Fault
    If Not mShown(Index).Project Is Nothing Then s = HostLine(mShown(Index).Project, Class)
    If s <> "" Then mShown(Index).Design.UseLibrary s
    Exit Sub
Fault:
    Oops "Stage_ControlNew"
End Sub

Private Sub CopyControls(ByVal Plan As Designer)
    mClipText = Plan.CopyText()
    Set mClipBin = Plan.Bin
    Clipboard.Clear
    Clipboard.SetText mClipText, vbCFText
End Sub

Private Sub Stage_Entered(Index As Integer)
    On Error GoTo Fault
    If mNow <> Index Or Not mPropDoc Is mShown(Index) Then
        mNow = Index
        ShowTabs
        ShowCaption
        FillProperties
        UpdateCommands
        DrawStatus
    End If
    Exit Sub
Fault:
    Oops "Stage_Entered"
End Sub

Private Sub Stage_BeforeChange(Index As Integer, Cancel As Boolean)
    On Error GoTo Fault
    Cancel = Not MayChange(mShown(Index))
    Exit Sub
Fault:
    Oops "Stage_BeforeChange"
End Sub

Private Sub Stage_Noted(Index As Integer, ByVal Text As String)
    On Error GoTo Fault
    If Index = mNow Then Tools1.Note = Text
    Exit Sub
Fault:
    Oops "Stage_Noted"
End Sub

Private Sub Stage_Said(Index As Integer, ByVal Text As String)
    On Error GoTo Fault
    Say Text
    Exit Sub
Fault:
    Oops "Stage_Said"
End Sub

Private Sub Stage_MenuAsked(Index As Integer)
    On Error GoTo Fault
    UpdateCommands
    PopupMenu MenuStage
    Exit Sub
Fault:
    Oops "Stage_MenuAsked"
End Sub

Private Sub Stage_KeyAsked(Index As Integer, KeyCode As Integer, ByVal Shift As Integer)
    Dim s As String
    On Error GoTo Fault
    Select Case Shift * 1000& + KeyCode
    Case 2000 + vbKeyZ: s = "undo"
    Case 3000 + vbKeyZ: s = "redo"
    Case 2000 + vbKeyX, 1000 + vbKeyDelete: s = "cut"
    Case 2000 + vbKeyC, 2000 + vbKeyInsert: s = "copy"
    Case 2000 + vbKeyV, 1000 + vbKeyInsert: s = "paste"
    Case 2000 + vbKeyA: s = "selectall"
    Case vbKeyDelete: s = "delete"
    Case 3000 + vbKeyA To 3000 + vbKeyY
        ' (VB6: Ctrl+Shift and a letter choose a property)
        If mSeeProps Then PropertyList.JumpTo Chr$(KeyCode)
        KeyCode = 0
    End Select
    If s <> "" Then KeyCode = 0: Do1 s
    Exit Sub
Fault:
    Oops "Stage_KeyAsked"
End Sub

' A double click: the procedure of the event that the control is mostly used for.
Private Sub Stage_Opened(Index As Integer, ByVal It As FormItem)
    Dim d As ModuleDoc, cls As String, ev As String, nm As String, k As Long
    On Error GoTo Fault
    Set d = mShown(Index)
    If It.OwnClass1 = "" Then cls = Mid$(It.Class, InStrRev(It.Class, ".") + 1) Else cls = It.OwnClass1
    ev = DefaultEvent(cls)
    If ev = "" Then Exit Sub
    If It Is d.Design.Root Then nm = It.OwnClass1 Else nm = It.Name
    ShowDoc d
    FocusHalf
    k = mHelp.FindProc(d.Buffer, nm & "_" & ev)
    If k >= 0 Then Code(mNow).GoToLine k + 1, 0: Exit Sub
    If Not MayChange(d, "") Then Exit Sub
    mHelp.WriteEvent Code(mNow), d, nm, ev, cls, It.Has("Index")
    Edited1
    Exit Sub
Fault:
    Oops "Stage_Opened"
End Sub

' ---------------------------------------------------------------- every now and then

' The texts that are not saved go into the folder for recovery now.
Public Sub KeepNow()
    Dim s As String
    s = Work.KeepTexts(mEditNo)
    If s <> "" And s <> mKeepSaid Then Say "The texts that are not saved cannot be kept for a recovery: " & s
    mKeepSaid = s
End Sub

Private Sub Ticker_Timer()
    Dim said As String, mark As Long, found As Compilation, h As Long, p As ProjectDoc, problems As String
    On Error GoTo Fault
    If mTicking Or mGoing Then Exit Sub
    mTicking = True
    If mDesk.Tick() Then UpdateCommands
    ' (a step comes back at once: only a program that goes on running empties the panes)
    If mDesk.State = dskRunning And LocalList.Count > 0 Then
        mRuns = mRuns + 1
        If mRuns > 10 Then LocalList.BeginRows: LocalList.EndRows: CallList.BeginRows: CallList.EndRows
    Else
        mRuns = 0
    End If
    If mGoing Then mTicking = False: Exit Sub
    If mHeadsLate Then
        mHeadsLate = False
        For h = 0 To 1
            If Not mShown(h) Is Nothing And Not mForm(h) Then If Not Code(h).ListOpen Then mHelp.ShowHeads Code(h), mShown(h)
        Next
    End If
    If mTabsLate Then mTabsLate = False: ShowTabs: UpdateCommands
    If mListLate Then
        mListLate = False
        FillProject
        If mForm(mNow) Then FillTools mShown(mNow)
    End If
    If mPropsLate Then mPropsLate = False: FillProperties: UpdateCommands
    ' the check
    If CheckDone(said, mark, found, problems) Then
        mProblems = problems: mProblemsFor = mChecked: mProblemsOf = mCheckedOf
        If mTakenBack <> "" And InStr(problems & vbLf, vbTab & mTakenBack & vbLf) = 0 Then mTakenBack = ""
        If Not found Is Nothing Then
            Set mHelp.Model.Compiled = found
            ForgetSheets
            For h = 0 To 1
                If mForm(h) Then Stage(h).SheetsChanged
            Next
            If mForm(mNow) Then mPropsLate = True
        End If
        If PartsKnown() <> mPartsSeen Then mPartsSeen = PartsKnown(): If mForm(mNow) Then FillTools mShown(mNow)
        If mark = mCheckNo Then
            If mDesk.State <> dskCompiling Then If TakeMessages(said, False, mCheckedFor) = 0 And Left$(mSay, 12) = "Not compiled" Then Say ""
            mHeadsLate = True
        End If
    End If
    If mBook.HasMoved() Then FillErrors
    Set p = ProjectNow()
    If Not p Is Nothing And Not CheckRuns And mDesk.State <> dskCompiling Then
        If Not p Is mCheckedFor Or mChecked <> mEditNo And (mCheckSoon Or Abs(Timer - mEditAt) > 0.7) Then
            mChecked = mEditNo
            mCheckSoon = False
            Set mCheckedFor = p
            mCheckNo = mCheckNo + 1
            mCheckedOf = mDesk.ProgramNo
            mHelp.Model.CheckBegins
            If Not CheckBegin(p, mCheckNo, mDesk.DeclaresOf(p)) Then mChecked = -1
        End If
    End If
    If AskRestart(False) Then mTicking = False: Exit Sub
    ' the texts that are not saved
    If Abs(Timer - mKeepAt) > 4 Then
        mKeepAt = Timer
        KeepNow
    End If
    ' files that were changed while the user was elsewhere
    If Not IsInFront() Then
        mWasFront = False
    ElseIf Not mWasFront And Screen.ActiveForm Is Me And mDesk.State <> dskCompiling Then
        mWasFront = True
        ' (the keys that come back from a box of LookOutside's own are no return: it would ask the same again at once)
        If Abs(Timer - mAskedAt) > 1 Then LookOutside False, Nothing
    End If
    mTicking = False
    Exit Sub
Fault:
    mTicking = False
    Oops "Ticker_Timer"
End Sub

' ---------------------------------------------------------------- files that other programs change (ide/DESIGN.md)

' Takes what other programs have changed on the disk, and asks about what is changed here too. Fully: the bytes are compared (before something is read or
' written); Only: this module alone; ForSave: the user can also cancel (mStopped), and nothing is written then. True: something here is another one now.
Private Function LookOutside(ByVal Fully As Boolean, ByVal Only As ModuleDoc, Optional ByVal ForSave As Boolean) As Boolean
    Dim again As Collection, both As Collection, gone As Collection, broken As Collection, said As String, v As Object, d As ModuleDoc, h As Long, s As String, lacks As String
    If mLooking Then Exit Function
    mLooking = True: mStopped = False
    Set again = New Collection: Set both = New Collection: Set gone = New Collection: Set broken = New Collection
    For h = 0 To 1
        If Not mShown(h) Is Nothing And Not mForm(h) Then mShown(h).CaretL = Code(h).CaretL: mShown(h).CaretC = Code(h).CaretC: mShown(h).TopLine = Code(h).TopLine
    Next
    Work.LookOutside Fully, Only, again, both, gone, broken, said
    s = ""
    For Each v In broken: s = s & v.Path & vbCrLf: Next
    If broken.Count > 0 Then
        Edited1
        If broken.Count = 1 Then
            s = broken(1).Path & " was changed by another program and is empty or incomplete now, so it was not loaded." & vbCrLf & vbCrLf & "The text here is kept. Save writes it to the disk again."
        Else
            s = "These files were changed by another program and are empty or incomplete now, so they were not loaded:" & vbCrLf & vbCrLf & s & vbCrLf & "The texts here are kept. Save writes them to the disk again."
        End If
        MsgBox s, vbExclamation, IDE_NAME
    End If
    For Each v In both
        If TypeOf v Is ModuleDoc Then
            s = v.OutsideSays(ForSave)
        Else
            s = v.Path & " was changed by another program, and it has changes here that are not saved." & vbCrLf & vbCrLf & "Load it from the disk and give up the changes made here?"
        End If
        Select Case MsgBox(s, vbExclamation + IIf(ForSave, vbYesNoCancel, vbYesNo) + vbDefaultButton2, IDE_NAME)
        Case vbCancel
            mStopped = True
        Case vbYes
            If TypeOf v Is ProjectDoc Then s = v.ReadAgain(said) Else s = v.ReadAgain()
            If s = "" Then again.Add v Else said = said & s & vbCrLf
        Case Else
            v.KeepMine
            Edited1
        End Select
        mAskedAt = Timer
    Next
    For Each v In gone
        Say v.Path & " is not on the disk any more. Its text is still here; Save writes it again."
        Edited1
    Next
    For Each v In again
        If TypeOf v Is ModuleDoc Then
            ShowAgain v
            If Not v.Design Is Nothing And v.DesignFault <> "" Then lacks = lacks & vbCrLf & vbCrLf & v.DesignFault: v.DesignFault = ""
        Else
            DropStrays v
        End If
    Next
    If again.Count > 0 Then
        LookOutside = True
        If again.Count = 1 Then Say again(1).Path & " was changed by another program and has been loaded again." Else Say again.Count & " files were changed by another program and have been loaded again."
        If Not mRunDoc Is Nothing Then PlaceRunning
        Edited1
        mListLate = True: mTabsLate = True: mPropsLate = True
        ShowCaption
    End If
    mLooking = False
    If lacks <> "" Then MsgBox Mid$(lacks, 5), vbExclamation, IDE_NAME
    If said <> "" Then MsgBox "These files could not be read:" & vbCrLf & vbCrLf & said, vbExclamation, IDE_NAME
End Function

' Undo or Redo went over a ReadAgain: head, form and name are others too.
Private Sub AllShown(ByVal Doc As ModuleDoc)
    ShowAgain Doc
    mListLate = True: mTabsLate = True: mPropsLate = True
    ShowCaption
End Sub

' The views of a module that was read again.
Private Sub ShowAgain(ByVal Doc As ModuleDoc)
    Dim h As Long
    If mPlanDoc Is Doc Then Set mPlanDoc = Nothing: Set mPlan = Nothing
    For h = 0 To 1
        If mShown(h) Is Doc Then
            If Not mForm(h) Then
                Code(h).TextTaken Doc.CaretL, Doc.CaretC, Doc.TopLine
            ElseIf Doc.OpenDesign() = "" Then
                GiveFrames Doc.Design
                ' (drawn anew, also when only the file beside it is another one)
                Set Stage(h).Design = Nothing
                PutDesign h
            Else
                ' (it cannot be drawn any more: its code)
                PutInto h, Doc
            End If
        End If
    Next
End Sub

' Modules that the project does not have any more have no views.
Private Sub DropStrays(ByVal Project As ProjectDoc)
    Dim h As Long, k As Long, d As ModuleDoc, e As ModuleDoc, isThere As Boolean
    For h = 0 To 1
        For k = mDocs(h).Count To 1 Step -1
            If k <= mDocs(h).Count Then
                Set d = mDocs(h)(k).Doc
                If d.Project Is Project Then
                    isThere = False
                    For Each e In Project.Docs
                        If e Is d Then isThere = True
                    Next
                    If Not isThere Then ForgetDoc d: If mPropDoc Is d Then Set mPropDoc = Nothing
                End If
            End If
        Next
    Next
    ' (the one that is chosen in the Project window has no view perhaps)
    If mPropDoc Is Nothing Then Exit Sub
    If Not mPropDoc.Project Is Project Then Exit Sub
    For Each e In Project.Docs
        If e Is mPropDoc Then Exit Sub
    Next
    Set mPropDoc = Nothing
End Sub

' ---------------------------------------------------------------- mistakes

' Lists the messages of the compiler (a line for each); how many errors there are. Show: they are of a compilation, not of the check behind the editor.
' Note: what is listed when there is no error.
Public Function TakeMessages(ByVal Said As String, ByVal Show As Boolean, ByVal ForProject As ProjectDoc, Optional ByVal Note As String) As Long
    Dim rows() As String, k As Long, s As String, p As Long, q As Long, kind As Long, h As Long, d As ModuleDoc, w As String
    rows = Split(Replace(Said, vbCr, ""), vbLf)
    ReDim mMisPath(0 To UBound(rows) + 1): ReDim mMisLine(0 To UBound(rows) + 1): ReDim mMisText(0 To UBound(rows) + 1): ReDim mMisKind(0 To UBound(rows) + 1)
    ReDim mMisDoc(0 To UBound(rows) + 1): ReDim mMisId(0 To UBound(rows) + 1)
    mMistakes = 0
    For k = 0 To UBound(rows)
        s = rows(k)
        kind = 0
        p = InStr(s, ": error: ")
        If p > 0 Then kind = 1 Else p = InStr(s, ": warning: "): If p > 0 Then kind = 2
        If kind = 0 And InStr(s, "internal error") > 0 Then kind = 1: p = 0
        If kind > 0 Then
            If p > 0 Then mMisText(mMistakes) = Mid$(s, p + IIf(kind = 1, 9, 11)) Else mMisText(mMistakes) = s
            mMisKind(mMistakes) = kind
            mMisPath(mMistakes) = "": mMisLine(mMistakes) = 0
            If p > 1 Then
                w = Left$(s, p - 1)
                q = InStrRev(w, "(")
                If q > 0 And Right$(w, 1) = ")" Then mMisLine(mMistakes) = Val(Mid$(w, q + 1)): w = Left$(w, q - 1)
                If w <> "ube" Then mMisPath(mMistakes) = w
            End If
            mMistakes = mMistakes + 1
            If kind = 1 Then TakeMessages = TakeMessages + 1
        End If
    Next
    s = ""
    If Not ForProject Is Nothing Then s = ForProject.Path & ForProject.Name
    mBook.Begin Not Show, s
    For k = 0 To mMistakes - 1
        Set d = Nothing
        If mMisPath(k) <> "" Then Set d = MistakeDoc(mMisPath(k), mMisLine(k))
        If Not d Is Nothing Then If d.OpenText() <> "" Then Set d = Nothing
        If d Is Nothing Then
            mBook.Add mMisKind(k), mMisText(k), mMisPath(k), FilePart(mMisPath(k)), mMisLine(k), Nothing, 0
        Else
            Set mMisDoc(k) = d
            mMisId(k) = d.LineMeant(mMisLine(k), Not Show)
            mBook.Add mMisKind(k), mMisText(k), mMisPath(k), d.Name, IIf(mMisId(k) = 0, 0, mMisLine(k)), d.Buffer, mMisId(k)
        End If
    Next
    If mBook.Finish(Format$(Now, "hh:nn:ss"), Note) Then
        FillErrors
        If Show Then ErrorList.Chosen = -1               ' (a chosen row of before would draw the eye away from the new ones)
        If Show Or TakeMessages > 0 Then ErrorList.ShowFrom mBook.FirstNew
    End If
    LowTabs(0).SetTab 0, "Errors" & IIf(TakeMessages > 0, " (" & TakeMessages & ")", ""), False
    LowTabs(0).Draw
    For h = 0 To 1
        ShowWrongs h
    Next
    If Show And TakeMessages > 0 Then SeeLow 0, 0
End Function

' The rows of the Errors pane. What is new stands out: bold, its icon in colour.
Private Sub FillErrors()
    Dim k As Long, line As String
    ErrorList.BeginRows
    For k = 0 To mBook.Count - 1
        line = ""
        If mBook.InFile(k) > 0 Then
            If mBook.LineNow(k) >= 0 Then line = CStr(mBook.LineNow(k) + 1) Else line = CStr(mBook.InFile(k))
        End If
        ErrorList.AddRow mBook.Stamp(k) & vbTab & mBook.Text(k) & vbTab & mBook.File(k) & vbTab & line, 0, 0, Choose(mBook.Kind(k) + 1, "right", "wrong", "warning"), _
            "e" & mBook.Id(k), IIf(mBook.IsNew(k), -1, cSoft), IIf(mBook.IsNew(k), RB_BOLD, RB_PALE)
    Next
    ErrorList.EndRows
End Sub

Private Sub ClearErrors()
    mBook.Clear
    FillErrors
    ErrorList.Chosen = -1
    LowTabs(0).SetTab 0, "Errors", False: LowTabs(0).Draw
End Sub

' The first mistake when it is not in a file (a missing tool), else nothing.
Public Property Get MistakeAtLarge() As String
    If mMistakes > 0 Then If mMisPath(0) = "" Then MistakeAtLarge = mMisText(0)
End Property

Private Sub ShowWrongs(ByVal Half As Long)
    Dim k As Long, l As Long, at As Long, size As Long
    Code(Half).Hold
    Code(Half).ClearWrongs
    If Not mShown(Half) Is Nothing And Not mForm(Half) Then
        For k = 0 To mMistakes - 1
            If mMisKind(k) = 1 And mMisDoc(k) Is mShown(Half) Then
                l = mShown(Half).Buffer.LineOf(mMisId(k))
                If l >= 0 Then
                    WrongPlace mShown(Half).Buffer.Item(l), mMisText(k), at, size
                    Code(Half).AddWrong l, at, size, mMisText(k)
                End If
            End If
        Next
    End If
    Code(Half).Release
End Sub

' What is underlined: the name that the message names, else the line.
Private Sub WrongPlace(ByVal Text As String, ByVal Message As String, ByRef At As Long, ByRef Size As Long)
    Dim p() As Piece, n As Long, k As Long, w As String
    n = Pieces(Text, p)
    For k = 0 To n - 1
        If p(k).Kind = PC_NAME Then
            w = Mid$(Text, p(k).At, p(k).Size)
            If InStr(1, " " & Replace(Replace(Replace(Replace(Message, "'", " "), """", " "), ":", " "), ".", " ") & " ", " " & w & " ", vbTextCompare) > 0 Then At = p(k).At - 1: Size = p(k).Size: Exit Sub
        End If
    Next
    At = Len(Text) - Len(LTrim$(Text))
    Size = Len(RTrim$(Text)) - At
    If Size < 1 Then Size = 1
End Sub

Public Sub FirstMistake()
    Dim k As Long
    k = mBook.FirstError
    If k >= 0 Then ErrorList.Chosen = k: ErrorList.ShowFrom k: GoToMistake k
End Sub

' The module that a mistake is in: one of a project, or of a copy of std-lib (Library=). Nothing: not in a module's file.
Private Function MistakeDoc(ByVal Path As String, ByVal Line As Long) As ModuleDoc
    Set MistakeDoc = Work.DocAt(Path)
    If Not MistakeDoc Is Nothing Then Exit Function
    If Line > 0 And KindOfFile(Path) <> "" And FileExists(Path) Then Set MistakeDoc = LibraryDoc(Path)
End Function

' K: the row of the Errors pane.
Private Sub GoToMistake(ByVal K As Long)
    Dim d As ModuleDoc, l As Long, at As Long, size As Long
    If K < 0 Or K >= mBook.Count Then Exit Sub
    If mBook.Kind(K) = 0 Then Exit Sub
    If mBook.Path(K) = "" Then MsgBox mBook.Text(K), vbExclamation, IDE_NAME: Exit Sub        ' (not in a file: a missing tool or library)
    Set d = MistakeDoc(mBook.Path(K), mBook.InFile(K))
    If d Is Nothing Then Exit Sub
    If d.OpenText() <> "" Then Exit Sub
    If mBook.Buffer(K) Is d.Buffer Then l = mBook.LineNow(K) Else l = d.Buffer.LineAt(mBook.InFile(K))
    If l < 0 Then l = 0
    If l < d.Buffer.Count Then WrongPlace d.Buffer.Item(l), mBook.Text(K), at, size
    GoTo1 d, l, at
End Sub

Private Sub ErrorList_MenuAsked(ByVal Index As Long)
    On Error GoTo Fault
    ErrorsDo(0).Enabled = (mBook.Count > 0)
    PopupMenu MenuErrors
    Exit Sub
Fault:
    Oops "ErrorList_MenuAsked"
End Sub

Private Sub ErrorList_RowOpened(ByVal Index As Long)
    On Error GoTo Fault
    GoToMistake Index
    Exit Sub
Fault:
    Oops "ErrorList_RowOpened"
End Sub

' ---------------------------------------------------------------- the low dock

Private Sub SeeLow(ByVal Half As Long, ByVal Which As Long)
    mSeeLow(Half) = True
    mLowPick(Half) = Which
    LowTabs(Half).Chosen = Which
    LowTabs(Half).Draw
    Arrange
End Sub

Private Sub LowTabs_Picked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    SeeLow Index, Which
    If Index = 0 And Which = 1 Then Immediate.SetFocus
    Exit Sub
Fault:
    Oops "LowTabs_Picked"
End Sub

Private Sub LowTabs_MenuAsked(Index As Integer, ByVal Which As Long)
    On Error GoTo Fault
    mSeeLow(Index) = False
    Arrange
    Exit Sub
Fault:
    Oops "LowTabs_MenuAsked"
End Sub

' View, a window: shows it, or closes it when it is the one that is seen.
Private Sub ToggleLow(ByVal Half As Long, ByVal Which As Long, ByVal What As Object)
    If mSeeLow(Half) And mLowPick(Half) = Which And (ActiveControl Is What Or Half = 1 Or Which = 0) Then
        mSeeLow(Half) = False
        Arrange
        FocusHalf
    Else
        SeeLow Half, Which
        What.SetFocus
    End If
End Sub

Public Sub ClearImmediate()
    ' (VB6 keeps what was printed; so does this. Only a very long text is cut)
    If Immediate.Buffer.Count > 5000 Then Immediate.Buffer.Take ""
End Sub

' Text at the end of the Immediate window. WholeLine: it stands in lines of its own.
Public Sub PrintImmediate(ByVal Text As String, ByVal WholeLine As Boolean)
    Dim b As TextBuffer, n As Long, l As Long
    Set b = Immediate.Buffer
    If WholeLine And Right$(Text, 1) <> vbLf Then Text = Text & vbCrLf
    Text = Replace(Replace(Text, vbCrLf, vbLf), vbLf, vbCrLf)
    Immediate.Hold
    If b.Count > 5000 Then b.Change 0, 0, 1000, 0, ""
    n = b.Count - 1
    b.Change n, Len(b.Item(n)), n, Len(b.Item(n)), Text
    n = b.Count - 1
    Immediate.GoToLine n, Len(b.Item(n))
    Immediate.Release
End Sub

Private Sub Immediate_Typed(ByVal Letter As String)
    Dim l As Long
    On Error GoTo Fault
    If Letter <> vbCr Then Exit Sub
    l = Immediate.CaretL - 1
    If l >= 0 Then If BeforeGoingOn() Then mDesk.Execute Immediate.Buffer.Item(l)
    Exit Sub
Fault:
    Oops "Immediate_Typed"
End Sub

Private Sub LocalList_RowToggled(ByVal Index As Long)
    On Error GoTo Fault
    mDesk.Toggled LocalList.RowKey(Index)
    Exit Sub
Fault:
    Oops "LocalList_RowToggled"
End Sub

Private Sub LocalList_RowEdited(ByVal Index As Long, ByVal Text As String)
    On Error GoTo Fault
    mDesk.PutValue LocalList.RowKey(Index), Text
    Exit Sub
Fault:
    Oops "LocalList_RowEdited"
End Sub

Private Sub WatchList_RowToggled(ByVal Index As Long)
    On Error GoTo Fault
    mDesk.Toggled WatchList.RowKey(Index)
    Exit Sub
Fault:
    Oops "WatchList_RowToggled"
End Sub

Private Sub WatchList_RowEdited(ByVal Index As Long, ByVal Text As String)
    Dim k As String
    On Error GoTo Fault
    k = WatchList.RowKey(Index)
    If Left$(k, 1) = "w" Then k = "v" & WatchList.RowText(Index, 0)
    mDesk.PutValue k, Text
    Exit Sub
Fault:
    Oops "WatchList_RowEdited"
End Sub

Private Sub WatchList_MenuAsked(ByVal Index As Long)
    On Error GoTo Fault
    PopupMenu MenuWatch
    Exit Sub
Fault:
    Oops "WatchList_MenuAsked"
End Sub

Private Sub WatchList_KeyAsked(KeyCode As Integer, ByVal Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyDelete Then KeyCode = 0: Do1 "dropwatch"
    Exit Sub
Fault:
    Oops "WatchList_KeyAsked"
End Sub

Private Sub CallList_RowOpened(ByVal Index As Long)
    On Error GoTo Fault
    mDesk.PickFrame CallList.RowKey(Index)
    Exit Sub
Fault:
    Oops "CallList_RowOpened"
End Sub

Private Sub CallList_RowToggled(ByVal Index As Long)
    On Error GoTo Fault
    mDesk.Toggled CallList.RowKey(Index)
    Exit Sub
Fault:
    Oops "CallList_RowToggled"
End Sub

' ---------------------------------------------------------------- break mode

' The state of the program or the compiler is another one.
Public Sub StateChanged()
    Dim k As Long
    For k = 0 To 1
        SetAsking k
    Next
    ShowCaption
    UpdateCommands
    DrawStatus
    If mDesk.State = dskDesign Then
        LocalList.BeginRows: LocalList.EndRows
        CallList.BeginRows: CallList.EndRows
        mDesk.FillWatches
    End If
End Sub

' Whether the first letter asks (Code_BeforeChange).
Private Sub SetAsking(ByVal Half As Long)
    Dim yes As Boolean
    ' (a program that is on takes changed code when it goes on; only a compiler that works is stopped)
    yes = (mDesk.State = dskCompiling)
    If Not mShown(Half) Is Nothing Then If mShown(Half).IsLibrary Then yes = True
    Code(Half).AsksFirst = yes
End Sub

' The window of a console program that was started just now opens later than the program stops, and comes to the front then:
' for three seconds the IDE looks whether it lost the focus, and takes it back once.
Public Sub StayUp()
    mUps = 15
    Upper.Enabled = True
End Sub

Private Sub Upper_Timer()
    mUps = mUps - 1
    If mUps <= 0 Or mDesk.State <> dskBreak Then Upper.Enabled = False: Exit Sub
    If IsInFront() Then Exit Sub
    On Error Resume Next
    AppActivate Caption
End Sub

Public Sub ComeUp()
    If WindowState = vbMinimized Then WindowState = vbNormal
    AppActivate Caption
    SetFocus
    If Not mSeeLow(1) Then SeeLow 1, 0
End Sub

' The statement (a line of the file) that runs next, or that waits for a call.
Public Sub ShowRunning(ByVal Doc As ModuleDoc, ByVal FileLine As Long, ByVal IsNext As Boolean)
    Dim k As Long
    If Doc Is Nothing Then Exit Sub
    If Doc.OpenText() <> "" Then Exit Sub
    Set mRunDoc = Doc
    k = Doc.Buffer.LineShown(FileLine)
    mRunFile = FileLine
    mRunLine = IIf(IsNext, k, -1)
    mCallLine = IIf(IsNext, -1, k)
    ShowDoc Doc
    Code(mNow).GoToLine k, 0
    ShowRunningIn 0: ShowRunningIn 1
    Code(mNow).SetFocus
End Sub

' The mark of the running line stays with its statement when the text changes.
Private Sub PlaceRunning()
    Dim k As Long
    k = mRunDoc.Buffer.LineShown(mRunFile)
    If mRunLine >= 0 Then mRunLine = k Else mCallLine = k
    ShowRunningIn 0: ShowRunningIn 1
End Sub

' For RunDesk: the box when a stopped program cannot take the changes (1 restart, 2 without them, 3 neither), and when the texts are as before.
Public Function AskChange(ByVal Reason As String) As Long
    AskChange = ChangeBox.Ask(Reason)
    Unload ChangeBox
End Function

Public Sub TextsPutBack()
    Dim h As Long
    Edited1
    ' (the cursor may have been in a line that is gone)
    For h = 0 To 1
        If Not mShown(h) Is Nothing And Not mForm(h) Then Code(h).Hold: Code(h).Release
    Next
    If Not mRunDoc Is Nothing Then PlaceRunning
End Sub

Private Sub ShowRunningIn(ByVal Half As Long)
    If Not mRunDoc Is Nothing And mShown(Half) Is mRunDoc And Not mForm(Half) Then Code(Half).SetRunning mRunLine, mCallLine Else Code(Half).SetRunning -1, -1
End Sub

Public Sub LeaveBreak()
    Set mRunDoc = Nothing
    ShowRunningIn 0: ShowRunningIn 1
    Code(0).HideTip: Code(1).HideTip
    Say "Running."
End Sub

' The box for a run-time error: 1 End, 2 Debug.
Public Function AskError(ByVal Number As Long, ByVal Text As String) As Long
    AskError = ErrorBox.Ask(Number, Text)
    Unload ErrorBox
End Function

Private Sub ToggleBreakpoint(ByVal Doc As ModuleDoc, ByVal L As Long)
    Dim b As TextBuffer, w As String, isOn As Boolean
    Set b = Doc.Buffer
    Do While L > 0
        If Not GoesOn(b.Item(L - 1)) Then Exit Do
        L = L - 1
    Loop
    isOn = (b.Mark(L) And 2) = 0
    If isOn Then
        w = StartWords(b.Item(L), 1)
        If w = "" And InStr(Trim$(b.Item(L)), ".") <> 1 Or InStr(" dim const declare type enum option implements event deftype attribute withevents ", " " & w & " ") > 0 And w <> "" Or mHelp.Model.ProcTop(b, L) < 0 Then
            Say "A breakpoint needs a line with a statement."
            Exit Sub
        End If
    End If
    If Not mDesk.Breakpoint(Doc, L, isOn) And isOn Then Say "A breakpoint needs a line with a statement.": Exit Sub
    b.Mark(L) = b.Mark(L) Xor 2
End Sub

Private Sub ClearMarks(ByVal Bit As Long)
    Dim p As ProjectDoc, d As ModuleDoc, k As Long
    For Each p In Work.Projects
        For Each d In p.Docs
            If Not d.Buffer Is Nothing Then
                For k = 0 To d.Buffer.Count - 1
                    If (d.Buffer.Mark(k) And Bit) <> 0 Then d.Buffer.Mark(k) = d.Buffer.Mark(k) And Not Bit
                Next
                d.Buffer.ForgetLost Bit
            End If
        Next
    Next
End Sub

Private Sub NextMark(ByVal Back As Boolean)
    Dim b As TextBuffer, k As Long, n As Long, l As Long
    If CodeNow() Is Nothing Then Exit Sub
    Set b = mShown(mNow).Buffer
    l = Code(mNow).CaretL
    For n = 1 To b.Count
        k = (l + IIf(Back, b.Count - n, n)) Mod b.Count
        If (b.Mark(k) And 1) <> 0 Then Code(mNow).GoToLine k, 0: Exit Sub
    Next
End Sub

' The expression at the cursor, for the watches.
Private Function ExpressionNow() As String
    Dim c As Long
    If CodeNow() Is Nothing Then Exit Function
    If Code(mNow).HasSelection Then
        ExpressionNow = Code(mNow).SelText
        If InStr(ExpressionNow, vbCr) > 0 Then ExpressionNow = ""
    Else
        c = Code(mNow).CaretC
        ExpressionNow = ChainAt(mShown(mNow).Buffer, Code(mNow).CaretL, c)
    End If
End Function

Private Sub AskWatch(ByVal Key As String)
    Dim w() As String, m As String, p As String, top As Long, s As String
    If Key <> "" Then
        s = mDesk.WatchAt(Key)
        If s = "" Then Exit Sub
        w = Split(s, vbTab)
    Else
        If Not CodeNow() Is Nothing Then
            m = mShown(mNow).Name
            top = mHelp.Model.ProcTop(mShown(mNow).Buffer, Code(mNow).CaretL)
            If top >= 0 Then s = ProcStart(mShown(mNow).Buffer.Item(top), p)
        End If
        If m = "" Then m = "*"
        If p = "" Then p = "*"
        w = Split(ExpressionNow() & vbTab & "0" & vbTab & m & vbTab & p, vbTab)
    End If
    If WatchBox.Ask(w, Key <> "") Then
        If Key <> "" Then mDesk.RemoveWatch Key
        mDesk.AddWatch w(0), Val(w(1)), w(2), w(3)
        SeeLow 1, 1
    End If
    Unload WatchBox
End Sub

' ---------------------------------------------------------------- the Project window

Private Function GroupOf(ByVal Doc As ModuleDoc) As Long
    If Doc.CopyOf <> "" Then GroupOf = 6: Exit Function
    Select Case Doc.Kind
    Case "form": GroupOf = 0
    Case "module": GroupOf = 1
    Case "class": GroupOf = 2
    Case "usercontrol": GroupOf = 3
    Case "propertypage": GroupOf = 4
    Case Else: GroupOf = 5
    End Select
End Function

Private Sub FillProject()
    Dim p As ProjectDoc, d As ModuleDoc, n As Long, g As Long, names() As String, icons() As String, key As String, has As Boolean, k As Long, shut As Boolean, list() As ModuleDoc, m As Long, j As Long
    names = Split("Forms|Modules|Class Modules|User Controls|Property Pages|User Documents|Library Copies", "|")
    icons = Split("form|module|class|control|page|page|module", "|")
    Set mRowDoc = New Collection
    ProjectList.BeginRows
    For Each p In Work.Projects
        n = n + 1
        key = "p" & n
        shut = InStr(mClosedRows, "|" & key & "|") > 0
        ProjectList.AddRow p.Name & " (" & IIf(p.Path = "", "new", FilePart(p.Path)) & ")" & IIf(p.Dirty, " *", "") & IIf(Work.Projects.Count > 1 And p Is Work.Startup, "  - starts", ""), 0, IIf(shut, 1, 2), "project", key
        If Not shut Then
            For g = 0 To 6
                m = 0
                ReDim list(0 To p.Docs.Count)
                For Each d In p.Docs
                    If GroupOf(d) = g Then
                        j = m
                        Do While j > 0
                            If LCase$(list(j - 1).Name) <= LCase$(d.Name) Then Exit Do
                            Set list(j) = list(j - 1)
                            j = j - 1
                        Loop
                        Set list(j) = d
                        m = m + 1
                    End If
                Next
                If m > 0 Then
                    key = "p" & n & ":" & g
                    shut = InStr(mClosedRows, "|" & key & "|") > 0
                    ProjectList.AddRow names(g), 1, IIf(shut, 1, 2), "folder", key
                    If Not shut Then
                        For k = 0 To m - 1
                            Set d = list(k)
                            key = "d" & n & ":" & LCase$(d.Name) & IIf(g = 6, ":" & LCase$(d.CopyOf), "")
                            mRowDoc.Add d, key
                            ProjectList.AddRow d.Name & " (" & FilePart(d.Path) & ")" & IIf(d.Dirty, " *", ""), 2, 0, icons(g), key
                        Next
                    End If
                End If
            Next
        End If
    Next
    ProjectList.EndRows
End Sub

Private Function DocOfRow(ByVal Index As Long) As ModuleDoc
    Dim k As String
    k = ProjectList.RowKey(Index)
    If Left$(k, 1) = "d" Then Set DocOfRow = mRowDoc(k)
End Function

Private Sub ProjectList_RowPicked(ByVal Index As Long)
    On Error GoTo Fault
    Set mPropDoc = DocOfRow(Index)
    FillProperties
    UpdateCommands
    Exit Sub
Fault:
    Oops "ProjectList_RowPicked"
End Sub

Private Sub ProjectList_RowOpened(ByVal Index As Long)
    Dim d As ModuleDoc
    On Error GoTo Fault
    Set d = DocOfRow(Index)
    If d Is Nothing Then ProjectList_RowToggled Index: Exit Sub
    ShowDoc d, , d.HasForm
    FocusHalf
    Exit Sub
Fault:
    Oops "ProjectList_RowOpened"
End Sub

Private Sub ProjectList_RowToggled(ByVal Index As Long)
    Dim k As String
    On Error GoTo Fault
    k = "|" & ProjectList.RowKey(Index) & "|"
    If ProjectList.RowState(Index) = 2 Then mClosedRows = mClosedRows & k Else mClosedRows = Replace(mClosedRows, k, "")
    FillProject
    Exit Sub
Fault:
    Oops "ProjectList_RowToggled"
End Sub

Private Sub ProjectList_MenuAsked(ByVal Index As Long)
    On Error GoTo Fault
    UpdateCommands
    PopupMenu MenuList
    Exit Sub
Fault:
    Oops "ProjectList_MenuAsked"
End Sub

Private Sub ProjectList_CloseAsked()
    On Error GoTo Fault
    mSeeProject = False: Arrange
    Exit Sub
Fault:
    Oops "ProjectList_CloseAsked"
End Sub

Private Sub PropertyList_CloseAsked()
    On Error GoTo Fault
    mSeeProps = False: Arrange
    Exit Sub
Fault:
    Oops "PropertyList_CloseAsked"
End Sub

' The module that commands of the Project menu are about: the one that is worked on, and where none is shown the one that was chosen last.
Private Function DocNow() As ModuleDoc
    If ActiveControl Is ProjectList Or ActiveControl Is PropertyList Then Set DocNow = mPropDoc
    If DocNow Is Nothing Then Set DocNow = mShown(mNow)
    If DocNow Is Nothing Then Set DocNow = mPropDoc
End Function

' ---------------------------------------------------------------- the Properties window

Private Sub FillProperties()
    Dim d As ModuleDoc, s As String, plan As Designer, k As Long
    Set d = mPropDoc
    If d Is Nothing Or Not ActiveControl Is ProjectList Then If Not mShown(mNow) Is Nothing Then Set d = mShown(mNow)
    If d Is Nothing Then PropertyList.ShowPlan Nothing, "": Exit Sub
    If d.OpenText() <> "" Then PropertyList.ShowPlan Nothing, "": Exit Sub
    Set mPropDoc = d
    LookAtPlan d
    If mPlanDoc Is d Then Set plan = mPlan
    If Not plan Is Nothing Then
        For k = 1 To plan.PickedCount
            If plan.PickedAt(k).OwnClass1 = "" Then If Not HasSheet(plan.PickedAt(k).Class) Then PutSheetOf plan.PickedAt(k).Class
        Next
    End If
    s = vbTab & d.KindShown & vbCrLf & "(Name)" & vbTab & d.Name
    If d.Kind = "class" Then
        s = s & vbCrLf & "Instancing" & vbTab & InstancingOf(d) & vbTab & InstancingFor(d)
    ElseIf d.Kind = "usercontrol" Then
        s = s & vbCrLf & "Public" & vbTab & InstancingOf(d) & vbTab & "True|False"
    End If
    PropertyList.ShowPlan plan, s
End Sub

' As VB6: what a class may be depends on the project's kind.
Private Function InstancingFor(ByVal Doc As ModuleDoc) As String
    Dim t As String
    If Not Doc.Project Is Nothing Then t = LCase$(Doc.Project.Setting("Type"))
    Select Case t
    Case "oledll": InstancingFor = "1 - Private|2 - PublicNotCreatable|5 - MultiUse|6 - GlobalMultiUse"
    Case "oleexe": InstancingFor = "1 - Private|2 - PublicNotCreatable|3 - SingleUse|4 - GlobalSingleUse|5 - MultiUse|6 - GlobalMultiUse"
    Case "control": InstancingFor = "1 - Private|2 - PublicNotCreatable"
    Case Else: InstancingFor = "1 - Private"
    End Select
End Function

Private Function InstancingOf(ByVal Doc As ModuleDoc) As String
    Dim made As Boolean, seen As Boolean
    made = AttributeOf(Doc.Buffer.Head, "VB_Creatable") = "True": seen = AttributeOf(Doc.Buffer.Head, "VB_Exposed") = "True"
    If Doc.Kind = "usercontrol" Then InstancingOf = IIf(seen, "True", "False"): Exit Function
    If Not seen Then
        InstancingOf = "1 - Private"
    ElseIf Not made Then
        InstancingOf = "2 - PublicNotCreatable"
    ElseIf AttributeOf(Doc.Buffer.Head, "VB_GlobalNameSpace") = "True" Then
        InstancingOf = IIf(InStr(1, Doc.Buffer.Head, "MultiUse = 0", vbTextCompare) > 0, "4 - GlobalSingleUse", "6 - GlobalMultiUse")
    Else
        InstancingOf = IIf(InStr(1, Doc.Buffer.Head, "MultiUse = 0", vbTextCompare) > 0, "3 - SingleUse", "5 - MultiUse")
    End If
End Function

Private Sub PropertyList_PlainEdited(ByVal Key As String, ByVal Text As String)
    Dim d As ModuleDoc, n As Long, h As String, s As String
    On Error GoTo Fault
    Set d = mPropDoc
    If d Is Nothing Then Exit Sub
    If d.CopyOf <> "" Then Say "The file has the name of the library's module, " & d.Name & ".": FillProperties: Exit Sub
    If Not MayChange(d) Then FillProperties: Exit Sub
    Select Case Key
    Case "(Name)"
        Text = Trim$(Text)
        If Not IsGoodName(Text) Then
            MsgBox "'" & Text & "' is not a name: a name begins with a letter and has only letters, digits and _.", vbExclamation, IDE_NAME
        ElseIf LCase$(Text) <> LCase$(d.Name) And Not Work.DocNamed(d.Project, Text) Is Nothing Then
            MsgBox "The project has a module with the name " & Text & " already.", vbExclamation, IDE_NAME
        Else
            d.Rename Text
            s = d.Name
            If d.Name <> Text Then d.Project.DocMoved d, Text, d.Path
            If s <> Text And LCase$(s) = LCase$(Text) Then SpreadOne d, Text
            Edited1
            ShowCaption
            mListLate = True
        End If
    Case "Instancing", "Public"
        h = d.Buffer.Head
        If d.Kind = "usercontrol" Then
            h = PutAttribute(PutAttribute(h, "VB_Exposed", Left$(LCase$(Text), 1) = "t"), "VB_Creatable", True)
        Else
            n = Val(Text)
            If n < 1 Or n > 6 Then
                MsgBox "Instancing is 1 Private, 2 PublicNotCreatable, 3 SingleUse, 4 GlobalSingleUse, 5 MultiUse or 6 GlobalMultiUse.", vbExclamation, IDE_NAME
                FillProperties
                Exit Sub
            End If
            h = PutAttribute(PutAttribute(PutAttribute(h, "VB_Exposed", n > 1), "VB_Creatable", n <> 2), "VB_GlobalNameSpace", n = 4 Or n = 6)
            If n = 3 Or n = 4 Then
                h = Replace(h, "MultiUse = -1  'True", "MultiUse = 0   'False")
            Else
                h = Replace(h, "MultiUse = 0   'False", "MultiUse = -1  'True")
            End If
        End If
        If h <> d.Buffer.Head Then d.PutLines h: Edited1: mListLate = True
    End Select
    FillProperties
    Exit Sub
Fault:
    Oops "PropertyList_PlainEdited"
End Sub

Private Sub PropertyList_Said(ByVal Text As String)
    On Error GoTo Fault
    MsgBox Text, vbExclamation, IDE_NAME
    Exit Sub
Fault:
    Oops "PropertyList_Said"
End Sub

Private Sub PropertyList_BeforeChange(Cancel As Boolean)
    On Error GoTo Fault
    Cancel = Not MayChange(mPlanDoc)
    Exit Sub
Fault:
    Oops "PropertyList_BeforeChange"
End Sub

' The form gets the name Text: "" or why it cannot.
Private Sub PropertyList_FormNaming(ByVal Text As String, Problem As String)
    Dim d As ModuleDoc
    On Error GoTo Fault
    If mPlanDoc.Project Is Nothing Then Exit Sub
    Set d = Work.DocNamed(mPlanDoc.Project, Text)
    If Not d Is Nothing Then If Not d Is mPlanDoc Then Problem = "Name conflicts with existing module, project, or object library"
    If LCase$(Text) = LCase$(mPlanDoc.Project.Name) Then Problem = "Name conflicts with existing module, project, or object library"
    Exit Sub
Fault:
    Oops "PropertyList_FormNaming"
End Sub

Private Sub PropertyList_UndoAsked(ByVal Again As Boolean)
    On Error GoTo Fault
    If mPlan Is Nothing Then Exit Sub
    If Not MayChange(mPlanDoc) Then Exit Sub
    If Again Then mPlan.Redo Else mPlan.Undo
    Exit Sub
Fault:
    Oops "PropertyList_UndoAsked"
End Sub

Private Sub PropertyList_FontAsked(ByVal Name As String)
    Dim problem As String, it As FormItem, n As String, s As Double, w As Long, u As Boolean, i As Boolean, k As Boolean, c As Long, f As StdFont
    On Error GoTo Fault
    Set it = mPlan.Lead
    n = mPlan.Shown(it, Name)
    Set f = mPlan.OwnFont(it, Name)
    If Not f Is Nothing Then
        s = f.Size: w = f.Weight: c = f.Charset: u = f.Underline: i = f.Italic: k = f.Strikethrough
    Else
        s = Val(it.Part(Name, "Size")): If s = 0 Then s = 8.25
        w = Val(it.Part(Name, "Weight")): c = Val(it.Part(Name, "Charset"))
        u = Val(it.Part(Name, "Underline")) <> 0: i = Val(it.Part(Name, "Italic")) <> 0: k = Val(it.Part(Name, "Strikethrough")) <> 0
    End If
    If FontBox.Ask(n, s, w, u, i, k) Then mPlan.SetFont n, s, c, w, u, i, k, Name, problem
    If problem <> "" Then MsgBox problem, vbExclamation, IDE_NAME
    Unload FontBox
    Exit Sub
Fault:
    Oops "PropertyList_FontAsked"
End Sub

Private Sub PropertyList_PictureAsked(ByVal Name As String)
    Dim f As String, b() As Byte, n As Long, s As String, k As Long, isIcon As Boolean, p As StdPicture, s2 As String
    On Error GoTo Fault
    isIcon = (Name = "Icon" Or Name = "MouseIcon" Or Name = "DragIcon")
    If isIcon Then s = "Icons and Cursors|*.ico;*.cur;*.png;*.bmp;*.icns" Else s = "Pictures|*.bmp;*.dib;*.gif;*.jpg;*.jpeg;*.png;*.wmf;*.emf;*.ico;*.cur"
    If mPicFolder = "" Then mPicFolder = FolderForNew(mPlanDoc.Project)
    f = AskFile("Load " & IIf(isIcon, "Icon", "Picture"), False, s & "|All Files|*.*", mPicFolder, "")
    If f = "" Then Exit Sub
    mPicFolder = FolderPart(f)
    n = ReadBytesFile(f, b)
    s = ""
    If isIcon Then
        s = MakeIcon(b, n)
        If s <> "" Then s = FilePart(f) & " " & s
    Else
        On Error Resume Next
        Set p = LoadPicture(f)
        If Err.Number <> 0 Or n = 0 Then s = "Invalid picture"
        On Error GoTo Fault
    End If
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: Exit Sub
    s = String$(n, 32)
    For k = 1 To n: Mid$(s, k, 1) = ChrW$(b(k - 1)): Next
    mPlan.SetPicture Name, s, s2
    If s2 <> "" Then MsgBox s2, vbExclamation, IDE_NAME
    Exit Sub
Fault:
    Oops "PropertyList_PictureAsked"
End Sub

' The standard page for data formats, as VB6 has it; every OK or Apply is a step of Undo.
Private Sub PropertyList_FormatAsked()
    On Error GoTo Fault
    Formats.Take mPlan.FormatOf(mPlan.Lead)
    [@DarkPages] PageColors()
    Formats.ShowPropertyPages
    Exit Sub
Fault:
    Oops "PropertyList_FormatAsked"
End Sub

Private Sub Formats_Applied()
    On Error GoTo Fault
    mPlan.SetFormat Formats.DataFormat
    Exit Sub
Fault:
    Oops "Formats_Applied"
End Sub

Private Sub PropertyList_PagesAsked()
    Dim s As String, d As ModuleDoc, own As String
    On Error GoTo Fault
    If Not mPlanDoc.Project Is Nothing Then
        For Each d In mPlanDoc.Project.Docs
            If d.Kind = "propertypage" Then own = own & "|" & d.Name
        Next
    End If
    s = mPlan.Pages
    If PagesBox.Ask(s, "StandardFont|StandardColor|StandardPicture|StandardDataFormat" & own) Then mPlan.PutPages s
    Unload PagesBox
    Exit Sub
Fault:
    Oops "PropertyList_PagesAsked"
End Sub

' Letters typed on the form go to the property that was chosen last.
Private Sub Stage_LetterAsked(Index As Integer, ByVal Letter As String)
    On Error GoTo Fault
    If mPropsLate Then mPropsLate = False: FillProperties
    If mSeeProps And mPlanDoc Is mShown(Index) Then PropertyList.TypeLetter Letter
    Exit Sub
Fault:
    Oops "Stage_LetterAsked"
End Sub

Private Function PutAttribute(ByVal Head As String, ByVal Name As String, ByVal Yes As Boolean) As String
    PutAttribute = Replace(Head, "Attribute " & Name & " = " & IIf(Yes, "False", "True"), "Attribute " & Name & " = " & IIf(Yes, "True", "False"))
End Function

Public Function IsGoodName(ByVal Text As String) As Boolean
    Dim k As Long
    If Text = "" Or Len(Text) > 255 Then Exit Function
    If Not IsNameStart(AscW(Text)) Or Left$(Text, 1) = "_" Then Exit Function
    For k = 1 To Len(Text)
        If Not IsNameChar(AscW(Mid$(Text, k, 1))) Then Exit Function
    Next
    IsGoodName = InStr(1, LanguageWords(), " " & Text & " ", vbTextCompare) = 0
End Function

' ---------------------------------------------------------------- projects

' Opens a project or a group in place of what is open.
Private Sub OpenPath(ByVal Path As String)
    Dim missing As String, s As String
    s = Work.OpenFile(Path, missing)
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME
    If missing <> "" Then MsgBox "These files were not found:" & vbCrLf & vbCrLf & missing, vbExclamation, IDE_NAME
    If Work.Projects.Count = 0 Then Exit Sub
    KeepRecent Path
    ProjectOpened
End Sub

Private Sub ProjectOpened()
    Dim d As ModuleDoc, first As ModuleDoc
    FillProject
    Set mCheckedFor = Nothing
    ' the module that has Sub Main, or the first one
    If Not Work.Startup Is Nothing Then
        For Each d In Work.Startup.Docs
            If first Is Nothing Then Set first = d
            If d.Dirty Then Set first = d: Exit For
        Next
    End If
    If Not first Is Nothing Then ShowDoc first, , first.HasForm
    StateChanged
    Say ""
    FocusHalf
    LookForNewer
End Sub

Private Function CloseProjects() As Boolean
    Dim h As Long
    If Not MayLoseTexts("") Then Exit Function
    mDesk.EndAndWait
    CheckWait
    For h = 0 To 1
        PutInto h, Nothing
        Set mDocs(h) = New Collection
    Next
    Set mPropDoc = Nothing: Set mRunDoc = Nothing: Set mCheckedFor = Nothing
    Set mPlan = Nothing: Set mPlanDoc = Nothing
    Set mTrail = New Collection
    Set mLibrary = New Collection
    mMistakes = 0
    ClearErrors
    mDesk.ForgetWatches
    mHelp.Model.Forget
    Work.CloseAll
    TidyLives
    Edited1
    ShowTabs
    FillProject
    FillProperties
    StateChanged
    Say ""
    CloseProjects = True
End Function

' Asks about what is not saved. False: the user wants to go on working.
Private Function MayLoseTexts(ByVal Only As String) As Boolean
    Dim s As String
    LeaveEditors
    s = Work.Unsaved()
    If s = "" Then MayLoseTexts = True: Exit Function
    Select Case MsgBox("Save changes to the following files?" & vbCrLf & vbCrLf & s, vbQuestion + vbYesNoCancel, IDE_NAME)
    Case vbYes: MayLoseTexts = SaveAll()
    Case vbNo: MayLoseTexts = True
    End Select
End Function

Private Sub LeaveEditors()
    Code(0).Leave: Code(1).Leave
End Sub

Private Function FilterOf(ByVal Doc As ModuleDoc) As String
    FilterOf = Split("Form Files|Basic Files|Class Files|User Control Files|Property Page Files|User Document Files|Library Copies", "|")(GroupOf(Doc)) & "|*." & EndingOf(Doc.Kind) & "|All Files|*.*"
End Function

Private Function EndingOf(ByVal Kind As String) As String
    Select Case Kind
    Case "module": EndingOf = "bas"
    Case "class": EndingOf = "cls"
    Case "form": EndingOf = "frm"
    Case "usercontrol": EndingOf = "ctl"
    Case "propertypage": EndingOf = "pag"
    Case Else: EndingOf = "dob"
    End Select
End Function

Private Function SaveDoc(ByVal Doc As ModuleDoc, ByVal AsAnother As Boolean) As Boolean
    Dim s As String, enc As Long, was As String, other As ModuleDoc
    LeaveEditors
    mStopped = False
    If Doc.OpenText() <> "" Then Exit Function
    If Doc.IsLibrary Then Say Doc.Name & " belongs to the standard library: it is not saved from here.": Exit Function
    If Doc.IsNew And Doc.CopyOf = "" Or AsAnother Then
        s = AskFile("Save " & Doc.Name & " As", True, FilterOf(Doc), IIf(Doc.IsNew, FolderForNew(Doc.Project), FolderPart(Doc.Path)), Doc.Name & "." & EndingOf(Doc.Kind))
        If s = "" Then Exit Function
        Set other = Work.DocAt(s)
        If Not other Is Nothing And Not other Is Doc Then MsgBox s & " is the file of the module " & other.Name & ", which is open: choose another name.", vbExclamation, IDE_NAME: Exit Function
        If Doc.LacksParts Then If LookOutside(True, Doc, True) Then ShowCaption
        If mStopped Then Exit Function
    ElseIf LookOutside(True, Doc, True) And Not Doc.Dirty Then
        SaveDoc = True
        Exit Function
    ElseIf mStopped Then
        Exit Function
    End If
    was = s
    s = Doc.LossToTell(was <> "")
    If s <> "" Then
        If MsgBox(s, vbExclamation + vbOKCancel + vbDefaultButton2, IDE_NAME) <> vbOK Then Exit Function
        Doc.DesignFault = ""
    End If
    enc = Doc.Buffer.Encoding
    s = Doc.Save(was)
    If s <> "" Then MsgBox "Not saved: " & s, vbExclamation, IDE_NAME: Exit Function
    If was <> "" Then Doc.Project.DocMoved Doc, Doc.Name, was, True
    If enc = ENC_ANSI And Doc.Buffer.Encoding <> ENC_ANSI Then Say Doc.Name & " has letters outside this system's ANSI code page and was saved as UTF-8 (VB6 does not read that)." Else Say Doc.Path & " was saved."
    SaveDoc = True
    mTabsLate = True: mListLate = True
    Edited1
End Function

Private Function FolderForNew(ByVal Project As ProjectDoc) As String
    Dim d As ModuleDoc
    If Not Project Is Nothing Then
        If Project.Path <> "" Then FolderForNew = FolderPart(Project.Path): Exit Function
        ' (one of a new project was saved already: next to it)
        For Each d In Project.Docs
            If Not d.IsNew Then FolderForNew = FolderPart(d.Path): Exit Function
        Next
    End If
    FolderForNew = GetSetting("UBE", "Window", "Folder", UserFolder())
End Function

Private Function UserFolder() As String
    UserFolder = Environ$(IIf(PathSeparator() = "\", "USERPROFILE", "HOME"))
    If FolderExists(JoinPath(UserFolder, "Documents")) Then UserFolder = JoinPath(UserFolder, "Documents")
End Function

Private Function SaveProject(ByVal Project As ProjectDoc, ByVal AsAnother As Boolean) As Boolean
    Dim d As ModuleDoc, s As String, q As ProjectDoc, place As String
    If Project Is Nothing Then Exit Function
    LeaveEditors
    LookOutside True, Nothing, True
    If mStopped Then Exit Function
    For Each d In Project.Docs
        If d.IsNew And Project.Path = "" Then
            If Not SaveDoc(d, False) Then Exit Function
            SaveSetting "UBE", "Window", "Folder", FolderPart(d.Path)
        ElseIf d.Dirty Then
            If Not SaveDoc(d, False) Then Exit Function
        End If
    Next
    If Project.Path = "" Or AsAnother Then
        s = AskFile("Save " & Project.Name & " As", True, "UBE Projects|*.ube|VB6 Projects|*.vbp|All Files|*.*", FolderForNew(Project), IIf(Project.Path = "", Project.Name & ".ube", FilePart(Project.Path)))
        If s = "" Then Exit Function
        For Each q In Work.Projects
            If Not q Is Project And FileKey(q.Path) = FileKey(s) Then MsgBox s & " is the file of the project " & q.Name & ", which is open: choose another name.", vbExclamation, IDE_NAME: Exit Function
        Next
        place = s
        s = Project.SaveAs(place)
        If s <> "" Then MsgBox "Not saved: " & s, vbExclamation, IDE_NAME: Exit Function
        KeepRecent place
        Say Project.Path & " was saved."
    ElseIf Project.Dirty Then
        s = Project.Save()
        If s <> "" Then MsgBox "Not saved: " & s, vbExclamation, IDE_NAME: Exit Function
        Say Project.Path & " was saved."
    End If
    SaveProject = True
    mListLate = True
    Edited1
    ShowCaption
End Function

Private Function SaveAll() As Boolean
    Dim p As ProjectDoc, s As String
    For Each p In Work.Projects
        If Not SaveProject(p, False) Then Exit Function
    Next
    If Work.Projects.Count > 1 And Work.GroupDirty Then
        If Work.GroupPath = "" Then Work.GroupPath = AskFile("Save Group As", True, "Project Groups|*.vbg|All Files|*.*", FolderPart(Work.Startup.Path), "Group1.vbg")
        If Work.GroupPath = "" Then Exit Function
        If Work.GroupIsOutside Then If MsgBox(Work.GroupPath & " was changed by another program. Replace it with the group as it is here?", vbExclamation + vbYesNo + vbDefaultButton2, IDE_NAME) <> vbYes Then Exit Function
        s = Work.SaveGroup()
        If s <> "" Then MsgBox "Not saved: " & s, vbExclamation, IDE_NAME: Exit Function
        KeepRecent Work.GroupPath
    End If
    SaveAll = True
End Function

' AtStart: the IDE has just been started, and nothing is open.
Private Sub NewProject(ByVal Beside As Boolean, Optional ByVal AtStart As Boolean)
    Dim kind As Long, p As ProjectDoc, d As ModuleDoc, nm As String, n As Long, q As ProjectDoc, used As Boolean
    kind = 1
    If OptPrompt Or Not AtStart Then kind = NewBox.Ask(AtStart): Unload NewBox
    If kind = 0 Then Exit Sub
    If Not Beside Then If Not CloseProjects() Then Exit Sub
    Do
        n = n + 1
        nm = "Project" & n
        used = False
        For Each q In Work.Projects
            If LCase$(q.Name) = LCase$(nm) Then used = True
        Next
    Loop While used
    Set p = New ProjectDoc
    p.Make Split("|Exe|Exe|OleDll|OleExe|Control", "|")(kind), nm, NewFolder(nm), kind = 2
    Work.AddProject p
    Select Case kind
    Case 1: AddNew p, "form": AddNew p, "module": StartsForm p
    Case 2: AddNew p, "module": StartsConsole p
    Case 3, 4: AddNew p, "class": SeenOutside p
    Case 5: AddNew p, "usercontrol": SeenOutside p
    End Select
    ProjectOpened
End Sub

Private Function NewFolder(ByVal Name As String) As String
    NewFolder = JoinPath(StateFolder(), "new")
    MakeFolder NewFolder
End Function

' A program starts in Sub Main: a new one shows its form there.
Private Sub StartsForm(ByVal Project As ProjectDoc)
    Dim b As TextBuffer
    Set b = Project.Docs(2).Buffer
    b.Take IIf(OptDeclare, "Option Explicit" & vbCrLf & vbCrLf, "") & "Public Sub Main()" & vbCrLf & "    " & Project.Docs(1).Name & ".Show" & vbCrLf & "End Sub" & vbCrLf
End Sub

Private Sub StartsConsole(ByVal Project As ProjectDoc)
    Dim b As TextBuffer
    Set b = Project.Docs(1).Buffer
    b.Take IIf(OptDeclare, "Option Explicit" & vbCrLf & vbCrLf, "") & "Public Sub Main()" & vbCrLf & "    " & vbCrLf & "End Sub" & vbCrLf
    Project.Docs(1).CaretL = IIf(OptDeclare, 3, 1): Project.Docs(1).CaretC = 4
End Sub

Private Sub SeenOutside(ByVal Project As ProjectDoc)
    With Project.Docs(1).Buffer
        .Head = PutAttribute(PutAttribute(.Head, "VB_Exposed", True), "VB_Creatable", True)
    End With
End Sub

' Adds a new module with the next free name.
Private Function AddNew(ByVal Project As ProjectDoc, ByVal Kind As String) As ModuleDoc
    Dim d As ModuleDoc, n As Long, nm As String, t As String
    Set d = New ModuleDoc
    d.Kind = IIf(Kind = "mdiform", "form", Kind)
    Do
        n = n + 1
        nm = IIf(Kind = "mdiform", "MDIForm", d.KindShown) & n
    Loop Until Work.DocNamed(Project, nm) Is Nothing
    d.Name = nm
    d.Path = JoinPath(Project.Folder, nm & "." & EndingOf(d.Kind))
    t = NewModuleText(Kind, nm)
    If Not OptDeclare Then t = Replace(t, "Option Explicit" & vbCrLf & vbCrLf, "")
    d.TakeText t, ENC_ANSI
    d.IsNew = True
    ' (VB6: a control of a control project is Public)
    If Kind = "usercontrol" And LCase$(Project.Setting("Type")) = "control" Then d.Buffer.Head = PutAttribute(d.Buffer.Head, "VB_Exposed", True)
    Project.AddDoc d
    d.CaretL = d.Buffer.Count - 1
    Set AddNew = d
End Function

Private Sub AddKind(ByVal Kind As String)
    Dim p As ProjectDoc, d As ModuleDoc
    Set p = ProjectNow()
    If p Is Nothing Then Exit Sub
    If mDesk.State <> dskDesign Then Say "Modules are added in design mode.": Exit Sub
    If Kind = "mdiform" Then
        For Each d In p.Docs
            If d.Kind = "form" Then If d.OpenText() = "" Then If InStr(d.Buffer.Head, "Begin VB.MDIForm ") > 0 Then MsgBox "A project can have one MDI form, and " & d.Name & " is it already.", vbExclamation, IDE_NAME: Exit Sub
        Next
    End If
    Set d = AddNew(p, Kind)
    FillProject
    ShowDoc d, , d.HasForm
    Edited1
    FocusHalf
End Sub

Private Sub AddFile()
    Dim p As ProjectDoc, d As ModuleDoc, f As String, s As String
    Set p = ProjectNow()
    If p Is Nothing Or mDesk.State <> dskDesign Then Exit Sub
    f = AskFile("Add File", False, "Basic Files|*.frm;*.bas;*.cls;*.ctl;*.pag;*.dob|All Files|*.*", FolderForNew(p), "")
    If f = "" Then Exit Sub
    Set d = New ModuleDoc
    d.Kind = KindOfFile(f)
    If d.Kind = "" Then MsgBox FilePart(f) & " is no module of a project.", vbExclamation, IDE_NAME: Exit Sub
    d.Path = f
    s = d.OpenText()
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME: Exit Sub
    d.Name = NameInFile(f)
    If Not Work.DocNamed(p, d.Name) Is Nothing Then MsgBox "The project has a module with the name " & d.Name & " already.", vbExclamation, IDE_NAME: Exit Sub
    p.AddDoc d
    FillProject
    ShowDoc d, , d.HasForm
    Edited1
End Sub

Private Sub RemoveModule()
    Dim d As ModuleDoc
    Set d = DocNow()
    If d Is Nothing Or mDesk.State <> dskDesign Then Exit Sub
    If d.Project Is Nothing Then Exit Sub
    If d.Dirty Then
        Select Case MsgBox("Save changes to " & d.Name & " before it is removed?", vbQuestion + vbYesNoCancel, IDE_NAME)
        Case vbYes: If Not SaveDoc(d, False) Then Exit Sub
        Case vbCancel: Exit Sub
        End Select
    End If
    ForgetDoc d
    d.Project.RemoveDoc d
    If mPropDoc Is d Then Set mPropDoc = Nothing
    FillProject
    FillProperties
    Edited1
End Sub

Private Sub RemoveProject()
    Dim p As ProjectDoc, d As ModuleDoc
    Set p = ProjectNow()
    If p Is Nothing Or mDesk.State <> dskDesign Then Exit Sub
    If Work.Projects.Count = 1 Then CloseProjects: Exit Sub
    If Not MayLoseTexts("") Then Exit Sub
    For Each d In p.Docs
        ForgetDoc d
    Next
    Set mPropDoc = Nothing
    CheckWait
    Work.RemoveProject p
    TidyLives
    FillProject
    FillProperties
    Set mCheckedFor = Nothing
    ShowCaption
    UpdateCommands
End Sub

Private Sub KeepRecent(ByVal Path As String)
    Dim k As Long, s As String, list As String, n As Long
    list = Path & "|"
    n = 1
    For k = 0 To 3
        s = GetSetting("UBE", "Recent", "File" & k, "")
        If s <> "" And FileKey(s) <> FileKey(Path) And n < 4 Then list = list & s & "|": n = n + 1
    Next
    For k = 0 To 3
        SaveSetting "UBE", "Recent", "File" & k, Split(list & "||||", "|")(k)
    Next
    ShowRecent
End Sub

Private Sub ShowRecent()
    Dim k As Long, s As String, m As Menu
    For Each m In FileDo
        If Left$(m.Tag, 6) = "recent" Then
            k = Val(Mid$(m.Tag, 7))
            s = GetSetting("UBE", "Recent", "File" & k, "")
            m.Visible = (s <> "") Or k = 0
            m.Caption = IIf(s = "", "(no recent projects)", "&" & k + 1 & " " & Replace(s, "&", "&&"))
            m.Enabled = (s <> "")
        End If
    Next
End Sub

' ---------------------------------------------------------------- Make

Private Sub MakeProgram(ByVal Other As Boolean)
    Dim p As ProjectDoc, linux As Boolean, nm As String, e As String, f As String, files As String, folder As String
    Set p = ProjectNow()
    If p Is Nothing Or mDesk.State <> dskDesign Then Exit Sub
    LeaveEditors
    LookOutside True, Nothing
    If p.IsBare Then MakeBare p: Exit Sub
    linux = (PathSeparator() = "/") Xor Other
    Select Case LCase$(p.Setting("Type"))
    Case "oledll": e = "dll"
    Case "control": e = "ocx"
    Case Else: e = "exe"
    End Select
    nm = p.Setting("ExeName32")
    If nm = "" Then nm = p.Name
    If LCase$(Extension(nm)) = "exe" Or LCase$(Extension(nm)) = "dll" Or LCase$(Extension(nm)) = "ocx" Then nm = Left$(nm, Len(nm) - 4)
    If linux Then
        If e <> "exe" Then nm = nm & ".so"
        files = "Linux Programs|*.*"
    Else
        nm = nm & "." & e
        files = "Windows Programs|*." & e & "|All Files|*.*"
    End If
    folder = p.Setting("Path32")
    If folder <> "" And p.Path <> "" Then folder = FullPath(p.Folder, folder) Else folder = FolderForNew(p)
    f = AskFile("Make " & p.Name & IIf(linux, " for Linux", " for Windows"), True, files, folder, nm)
    If f <> "" Then mDesk.Make p, f, linux
End Sub

' A program without an operating system: the name of the file says which kind it is, and it is the same on every system.
Private Sub MakeBare(ByVal P As ProjectDoc)
    Dim nm As String, f As String, folder As String
    nm = P.Setting("ExeName32")
    If nm = "" Then nm = P.Name
    If LCase$(Extension(nm)) = "exe" Then nm = Left$(nm, Len(nm) - 4)
    If Extension(nm) = "" Then nm = nm & ".bin"
    folder = P.Setting("Path32")
    If folder <> "" And P.Path <> "" Then folder = FullPath(P.Folder, folder) Else folder = FolderForNew(P)
    f = AskFile("Make " & P.Name & " (no operating system)", True, IIf(LCase$(Extension(nm)) = "efi", "UEFI Programs|*.efi|Raw Files|*.bin", "Raw Files|*.bin|UEFI Programs|*.efi") & "|All Files|*.*", folder, nm)
    If f <> "" Then mDesk.Make P, f, False
End Sub

' ---------------------------------------------------------------- looking for text

' The lines that are searched: Scope 0 the procedure, 1 the module, 2 the project, 3 the selection.
Public Sub FindNow(ByVal Back As Boolean, ByVal Scope As Long)
    Dim box As CodeBox, l As Long, c As Long, n As Long, l1 As Long, c1 As Long, first As Long, last As Long, d As ModuleDoc, k As Long, at As Long, docs As Collection
    If FindWhat = "" Or CodeNow() Is Nothing Then Exit Sub
    Set box = Code(mNow)
    Set d = mShown(mNow)
    box.Range l, c, l1, c1
    If Not Back Then l = l1: c = c1
    ScopeLines Scope, first, last
    If l < first Then l = first: c = 0
    If l > last Then l = last: c = Len(d.Buffer.Item(last))
    If FindFrom(d.Buffer, l, c, Back, first, last, n) Then ShowFound d, l, c, n: Exit Sub
    If Scope = 2 Then
        Set docs = ProjectNow().Docs
        For at = 1 To docs.Count
            If docs(at) Is d Then Exit For
        Next
        For k = 1 To docs.Count - 1
            Set d = docs((at - 1 + IIf(Back, docs.Count - k, k)) Mod docs.Count + 1)
            If d.OpenText() = "" Then
                l = IIf(Back, d.Buffer.Count - 1, 0)
                c = IIf(Back, Len(d.Buffer.Item(l)), 0)
                If FindFrom(d.Buffer, l, c, Back, 0, d.Buffer.Count - 1, n) Then ShowFound d, l, c, n: Exit Sub
            End If
        Next
        Set d = mShown(mNow)
    End If
    ' from the other end
    l = IIf(Back, last, first)
    c = IIf(Back, Len(d.Buffer.Item(l)), 0)
    If FindFrom(d.Buffer, l, c, Back, first, last, n) Then
        ShowFound d, l, c, n
        Say "The search went on from the other end."
    Else
        MsgBox "'" & FindWhat & "' was not found.", vbInformation, IDE_NAME
    End If
End Sub

Private Sub ShowFound(ByVal Doc As ModuleDoc, ByVal L As Long, ByVal C As Long, ByVal Size As Long)
    ShowDoc Doc
    Code(mNow).GoToLine L, C
    Code(mNow).SelectRange L, C, L, C + Size
    Say ""
End Sub

Private Sub ScopeLines(ByVal Scope As Long, ByRef First As Long, ByRef Last As Long)
    Dim b As TextBuffer, c As Long, c1 As Long
    Set b = mShown(mNow).Buffer
    First = 0: Last = b.Count - 1
    If Scope = 3 Then
        Code(mNow).Range First, c, Last, c1
    ElseIf Scope = 0 Then
        c = mHelp.Model.ProcTop(b, Code(mNow).CaretL)
        If c >= 0 Then
            First = c
            For Last = c To b.Count - 2
                If IsProcEnd(b.Item(Last)) Then Exit For
            Next
        Else
            For Last = 0 To b.Count - 2
                If ProcStart(b.Item(Last)) <> "" Then Last = Last - 1: Exit For
            Next
        End If
    End If
End Sub

' Replaces what is selected when it is what is looked for, and goes to the next one.
Public Sub ReplaceNow(ByVal Text As String, ByVal Back As Boolean, ByVal Scope As Long)
    Dim s As String, n As Long
    If CodeNow() Is Nothing Then Exit Sub
    s = Code(mNow).SelText
    If s <> "" And InStr(s, vbCr) = 0 Then
        If PlaceIn(s, 0, False, n) = 0 And n = Len(s) Then
            If Not MayEdit() Then Exit Sub
            Code(mNow).SelText = Text
            Edited1
        End If
    End If
    FindNow Back, Scope
End Sub

Public Sub ReplaceEverywhere(ByVal Text As String, ByVal Scope As Long)
    Dim n As Long, first As Long, last As Long, d As ModuleDoc, docs As Collection, home As ModuleDoc, were() As Long
    If CodeNow() Is Nothing Or FindWhat = "" Then Exit Sub
    If Not MayEdit() Then Exit Sub
    If Scope = 2 Then
        ' (one step for Undo in all modules)
        Set docs = ProjectNow().Docs: Set home = CodeNow()
        were = BeginTogether(docs, home, False)
        For Each d In docs
            If d.OpenText() = "" And Not d.IsLibrary Then n = n + ReplaceAll(d.Buffer, 0, d.Buffer.Count - 1, Text)
        Next
        EndTogether docs, home, were
    Else
        ScopeLines Scope, first, last
        n = ReplaceAll(mShown(mNow).Buffer, first, last, Text)
    End If
    Code(0).Draw: Code(1).Draw
    Edited1
    MsgBox n & IIf(n = 1, " place was changed.", " places were changed."), vbInformation, IDE_NAME
End Sub

Private Function MayEdit() As Boolean
    Dim no As Boolean
    Code_BeforeChange CInt(mNow), no
    MayEdit = Not no
End Function

' ---------------------------------------------------------------- the commands

Private Sub FileDo_Click(Index As Integer): Do1 FileDo(Index).Tag: End Sub
Private Sub EditDo_Click(Index As Integer): Do1 EditDo(Index).Tag: End Sub
Private Sub ViewDo_Click(Index As Integer): Do1 ViewDo(Index).Tag: End Sub
Private Sub ProjectDo_Click(Index As Integer): Do1 ProjectDo(Index).Tag: End Sub
Private Sub DebugDo_Click(Index As Integer): Do1 DebugDo(Index).Tag: End Sub
Private Sub RunDo_Click(Index As Integer): Do1 RunDo(Index).Tag: End Sub
Private Sub ToolsDo_Click(Index As Integer): Do1 ToolsDo(Index).Tag: End Sub
Private Sub WindowDo_Click(Index As Integer): Do1 WindowDo(Index).Tag: End Sub
Private Sub HelpDo_Click(Index As Integer): Do1 HelpDo(Index).Tag: End Sub
Private Sub PopDo_Click(Index As Integer): Do1 PopDo(Index).Tag: End Sub
Private Sub ListDo_Click(Index As Integer): Do1 ListDo(Index).Tag: End Sub
Private Sub ErrorsDo_Click(Index As Integer): Do1 ErrorsDo(Index).Tag: End Sub
Private Sub WatchDo_Click(Index As Integer): Do1 WatchDo(Index).Tag: End Sub
Private Sub AlignDo_Click(Index As Integer): Do1 AlignDo(Index).Tag: End Sub
Private Sub SizeDo_Click(Index As Integer): Do1 SizeDo(Index).Tag: End Sub
Private Sub FormatGrid_Click(): Do1 FormatGrid.Tag: End Sub
Private Sub AcrossDo_Click(Index As Integer): Do1 AcrossDo(Index).Tag: End Sub
Private Sub DownDo_Click(Index As Integer): Do1 DownDo(Index).Tag: End Sub
Private Sub CenterDo_Click(Index As Integer): Do1 CenterDo(Index).Tag: End Sub
Private Sub OrderDo_Click(Index As Integer): Do1 OrderDo(Index).Tag: End Sub
Private Sub FormatLock_Click(): Do1 FormatLock.Tag: End Sub
Private Sub FormatTabs_Click(): Do1 FormatTabs.Tag: End Sub
Private Sub StageDo_Click(Index As Integer): Do1 StageDo(Index).Tag: End Sub

Private Sub Tools1_Clicked(ByVal Key As String)
    On Error GoTo Fault
    Do1 Key
    Exit Sub
Fault:
    Oops "Tools1_Clicked"
End Sub

' The editor that Edit's commands are for.
Private Function EditNow() As CodeBox
    If ActiveControl Is Immediate Then Set EditNow = Immediate Else If Not CodeNow() Is Nothing Then Set EditNow = Code(mNow)
End Function

Private Sub CheckMenu(ByVal Name As String, ByVal Tag As String, ByVal Yes As Boolean)
    Dim m As Menu
    For Each m In ViewDo
        If m.Tag = Tag Then m.Checked = Yes
    Next
End Sub

Private Sub Enable(ByVal Items As Object)
    Dim m As Menu, yes As Boolean
    For Each m In Items
        If m.Tag <> "" And Left$(m.Tag, 6) <> "recent" Then
            yes = CanDo(m.Tag)
            If m.Enabled <> yes Then m.Enabled = yes
        End If
    Next
End Sub

Private Sub UpdateCommands()
    Dim k As Variant, s As String
    If Not mReady Or mGoing Then Exit Sub
    Enable FileDo: Enable EditDo: Enable ViewDo: Enable ProjectDo: Enable DebugDo: Enable RunDo: Enable ToolsDo: Enable WindowDo: Enable PopDo: Enable ListDo: Enable WatchDo
    Enable AlignDo: Enable SizeDo: Enable AcrossDo: Enable DownDo: Enable CenterDo: Enable OrderDo: Enable StageDo
    FormatGrid.Enabled = CanDo("size grid"): FormatLock.Enabled = CanDo("lock"): FormatTabs.Enabled = CanDo("taborder")
    If Not PlanNow() Is Nothing Then FormatLock.Checked = PlanNow().Locked: StageDo(3).Checked = PlanNow().Locked
    If Not PlanNow() Is Nothing Then FormatTabs.Checked = Stage(mNow).TabOrder
    If PlanNow() Is Nothing Then Tools1.Note = ""
    For Each k In Array("save", "cut", "copy", "paste", "find", "undo", "redo", "start", "break", "end", "breakpoint", "into", "over", "out", "menus")
        Tools1.SetButton CStr(k), CanDo(CStr(k))
    Next
    Tools1.SetButton "split", CanDo("split"), mSplit
    s = IIf(mDesk.State = dskBreak, "Continue", "Start")
    If RunDo(0).Caption <> IIf(s = "Start", "&Start", "&Continue") Then RunDo(0).Caption = IIf(s = "Start", "&Start", "&Continue")
    Tools1.SetHint "start", s & " (F5)"
    FileDo(4).Caption = IIf(Work.Projects.Count > 1 Or Work.GroupPath <> "", "&Close Project Group", "&Close Project")
    ' (as VB6: Save Form1, Remove Form1)
    Dim d As ModuleDoc, nm As String
    Set d = DocNow()
    If d Is Nothing Then nm = "Module" Else nm = d.Name
    If FileDo(8).Caption = "&Save " & nm Then Exit Sub
    FileDo(8).Caption = "&Save " & nm
    FileDo(9).Caption = "Save " & nm & " &As..."
    ProjectDo(8).Caption = "&Remove " & nm
    ListDo(10).Caption = "&Remove " & nm
End Sub

Private Function CanDo(ByVal Key As String) As Boolean
    Dim s As DeskState, isDoc As Boolean, isCode As Boolean, isProject As Boolean, d As Designer, n As Long
    s = mDesk.State
    isDoc = Not mShown(mNow) Is Nothing
    isCode = Not CodeNow() Is Nothing
    If Not ActiveControl Is Immediate Then Set d = PlanNow()
    If Not d Is Nothing Then If Not d.MenuPicked Then n = d.PickedCount
    isProject = Work.Projects.Count > 0
    Select Case Key
    Case "new", "open", "addproject", "removeproject", "closeproject", "make", "makeother", "addform", "addmdi", "addmodule", "addclass", "addcontrol", "addpage", "adddoc", "addfile", "remove", "settings", "startup"
        CanDo = s = dskDesign And (isProject Or Key = "new" Or Key = "open")
        If CanDo And Key = "makeother" Then CanDo = Not ProjectNow().IsBare
        If CanDo And Key = "remove" Then CanDo = Not DocNow() Is Nothing
    Case "compare"
        If isProject And s = dskDesign Then CanDo = (ProjectNow().Setting("LibraryCopy") <> "")
    Case "save", "saveas": CanDo = isProject
    Case "savemodule", "savemoduleas", "code": CanDo = Not DocNow() Is Nothing
    Case "object"
        If Not DocNow() Is Nothing Then CanDo = DocNow().HasForm
    Case "undo"
        If Not d Is Nothing Then CanDo = (d.UndoLabel <> "" Or mShown(mNow).Buffer.NextIsWhole(True)) Else If isCode Then CanDo = mShown(mNow).Buffer.CanUndo
    Case "redo"
        If Not d Is Nothing Then CanDo = (d.RedoLabel <> "" Or mShown(mNow).Buffer.NextIsWhole(False)) Else If isCode Then CanDo = mShown(mNow).Buffer.CanRedo
    Case "cut", "copy", "delete": If d Is Nothing Then CanDo = Not EditNow() Is Nothing Else CanDo = n > 0
    Case "paste", "selectall": CanDo = Not d Is Nothing Or Not EditNow() Is Nothing
    Case "align lefts", "align centers", "align rights", "align tops", "align middles", "align bottoms", "size width", "size height", "size both", _
        "across more", "across less", "across none", "down more", "down less", "down none"
        If n > 1 Then CanDo = Not d.Locked
    Case "across equal", "down equal": If n > 2 Then CanDo = Not d.Locked
    Case "align grid", "size grid", "center across", "center down": If n > 0 Then CanDo = Not d.Locked
    Case "tofront", "toback": CanDo = n > 0
    Case "lock", "taborder": CanDo = Not d Is Nothing
    Case "menus": If isDoc Then If s = dskDesign Then If mShown(mNow).HasForm Then CanDo = (mShown(mNow).Kind <> "propertypage")
    Case "find", "findnext", "findback", "replace", "goto", "indent", "outdent", "comment", "uncomment", "insertfile", "members", "info", "params", "complete", "mark", "marknext", "markback", "markclear", _
        "definition", "breakpoint", "addproc", "notes": CanDo = isCode
    Case "closetab", "nexttab", "closeall": CanDo = isDoc
    Case "split", "splitw": CanDo = HasView()
    Case "lastplace": CanDo = mTrail.Count > 0
    Case "start": CanDo = isProject And (s = dskDesign Or s = dskBreak)
    Case "break": CanDo = s = dskRunning Or s = dskCompiling
    Case "end": CanDo = s <> dskDesign
    Case "restart": CanDo = s = dskBreak Or s = dskRunning
    Case "into", "over": CanDo = isProject And (s = dskDesign Or s = dskBreak)
    Case "runto": CanDo = isCode And (s = dskDesign Or s = dskBreak)
    Case "out", "setnext", "shownext", "quickwatch": CanDo = s = dskBreak
    Case "addwatch", "editwatch", "dropwatch": CanDo = isProject And s <> dskRunning
    Case "clearbreaks": CanDo = isProject
    Case Else: CanDo = True
    End Select
End Function

Private Sub Do1(ByVal Key As String)
    Dim box As CodeBox, d As ModuleDoc, s As String, c As Long, l As Long, k As Long
    ' (Ctrl+J is a command of both)
    If Key = "members" And mForm(mNow) Then Key = "tofront"
    If Not CanDo(Key) Then Exit Sub
    If Not PlanNow() Is Nothing And Not ActiveControl Is Immediate Then If DoOnForm(Key) Then Exit Sub
    Set box = EditNow()
    Set d = mShown(mNow)
    Code(mNow).HideTip
    Select Case Key
    ' ---- File
    Case "new": NewProject False
    Case "open"
        s = AskFile("Open Project", False, "Project Files|*.ube;*.vbp;*.vbg|All Files|*.*", FolderForNew(ProjectNow()), "")
        If s <> "" Then If CloseProjects() Then SaveSetting "UBE", "Window", "Folder", FolderPart(s): OpenPath s
    Case "addproject"
        s = AskFile("Add Project", False, "Project Files|*.ube;*.vbp|All Files|*.*", FolderForNew(Work.Startup), "")
        If s <> "" Then OpenPath s
    Case "removeproject": RemoveProject
    Case "closeproject": If CloseProjects() Then FocusHalf
    Case "save": SaveAll
    Case "saveas": SaveProject ProjectNow(), True
    Case "savemodule": SaveDoc DocNow(), False
    Case "savemoduleas": SaveDoc DocNow(), True
    Case "make": MakeProgram False
    Case "makeother": MakeProgram True
    Case "recent0", "recent1", "recent2", "recent3"
        If mDesk.State <> dskDesign Then Exit Sub
        s = GetSetting("UBE", "Recent", "File" & Right$(Key, 1), "")
        If s <> "" Then If CloseProjects() Then OpenPath s
    Case "exit": Unload Me
    ' ---- Edit
    Case "undo": box.UndoLast
    Case "redo": box.RedoNext
    Case "cut": box.Cut
    Case "copy": box.Copy
    Case "paste": box.Paste
    Case "delete": box.DeleteSelection
    Case "selectall": box.SelectAll
    Case "find", "replace"
        If Code(mNow).HasSelection And InStr(Code(mNow).SelText, vbCr) = 0 Then
            FindWhat = Code(mNow).SelText
        Else
            s = Code(mNow).NameAt(Code(mNow).CaretL, Code(mNow).CaretC, c, l)
            If s <> "" Then FindWhat = s
        End If
        FindBox.Open1 Key = "replace"
    Case "findnext": FindNow False, 1
    Case "findback": FindNow True, 1
    Case "goto"
        s = InputBox("Line number (1 to " & d.Buffer.Count & "):", "Go To Line", CStr(Code(mNow).CaretL + 1))
        If Val(s) > 0 Then GoTo1 d, Val(s) - 1, 0
    Case "indent": box.ShiftLines False
    Case "outdent": box.ShiftLines True
    Case "comment": box.CommentLines False
    Case "uncomment": box.CommentLines True
    Case "insertfile"
        s = AskFile("Insert File", False, "Basic Files|*.bas;*.cls;*.frm;*.txt|All Files|*.*", FolderForNew(ProjectNow()), "")
        If s <> "" Then If MayEdit() Then InsertFile s
    Case "members": mHelp.ShowMembers Code(mNow), d, False
    Case "complete": mHelp.ShowMembers Code(mNow), d, True
    Case "params": mHelp.ShowCall Code(mNow), d, True
    Case "info"
        c = Code(mNow).CaretC: l = Code(mNow).CaretL
        s = ChainAt(d.Buffer, l, c)
        If s <> "" Then
             
            mHelp.Model.Stand d, l
            s = mHelp.Model.Declared(s)
            If s <> "" Then Code(mNow).ShowTip s, l, c, True
        End If
    Case "mark": l = Code(mNow).CaretL: d.Buffer.Mark(l) = d.Buffer.Mark(l) Xor 1
    Case "marknext": NextMark False
    Case "markback": NextMark True
    Case "markclear": ClearMarks 1
    ' ---- View
    Case "code": ShowDoc DocNow(): FocusHalf
    Case "object": ShowDoc DocNow(), , True: FocusHalf
    Case "definition"
        c = Code(mNow).CaretC: l = Code(mNow).CaretL
        GoToDefinition d, l, c
    Case "lastplace": GoBack
    Case "errors": ToggleLow 0, 0, ErrorList
    Case "immediate": ToggleLow 0, 1, Immediate
    Case "locals": ToggleLow 1, 0, LocalList
    Case "watches": ToggleLow 1, 1, WatchList
    Case "calls": ToggleLow 1, 2, CallList
    Case "toolbox": mSeeTools = Not mSeeTools: Arrange: CheckMenu "View", "toolbox", mSeeTools
    Case "project": mSeeProject = True: Arrange: ProjectList.SetFocus
    Case "properties": mSeeProps = True: Arrange: PropertyList.SetFocus
    Case "split", "splitw": SplitView Not mSplit
    Case "overview": OptMap = Not OptMap: SaveOptions: UseLooks
    Case "dark": OptDark = Not OptDark: SaveOptions: PickTheme OptDark: UseLooks
    ' ---- Project
    Case "addform": AddKind "form"
    Case "addmdi": AddKind "mdiform"
    Case "addmodule": AddKind "module"
    Case "addclass": AddKind "class"
    Case "addcontrol": AddKind "usercontrol"
    Case "addpage": AddKind "propertypage"
    Case "adddoc": AddKind "userdocument"
    Case "addfile": AddFile
    Case "remove": RemoveModule
    Case "compare": CompareCopies ProjectNow(), False
    Case "settings"
        If ProjectBox.Ask(ProjectNow()) Then
            mListLate = True: Edited1: ShowCaption
            For k = 0 To 1
                If mForm(k) Then PutDesign k
            Next
        End If
        Unload ProjectBox
    Case "startup"
        Set Work.Startup = ProjectNow()
        Work.GroupDirty = True
        mListLate = True
        ShowCaption
    ' ---- Debug
    Case "into", "over", "out"
        If mDesk.State = dskDesign Then
            If BeforeRun() Then mDesk.GoOn Key
        ElseIf BeforeGoingOn() Then
            mDesk.GoOn Key
        End If
    Case "start"
        If mDesk.State = dskDesign Then
            If BeforeRun() Then mDesk.GoOn "go"
        ElseIf BeforeGoingOn() Then
            mDesk.GoOn "go"
        End If
    Case "runto"
        If mDesk.State = dskDesign Then
            If Not BeforeRun() Then Exit Sub
        ElseIf Not BeforeGoingOn() Then
            Exit Sub
        End If
        mDesk.RunTo d, Code(mNow).CaretL
    Case "clearerrors": ClearErrors
    Case "addwatch": AskWatch ""
    Case "editwatch": AskWatch WatchList.RowKey(WatchList.Chosen)
    Case "dropwatch": mDesk.RemoveWatch WatchList.RowKey(WatchList.Chosen)
    Case "quickwatch"
        s = ExpressionNow()
        If s = "" Then Say "There is no expression at the cursor.": Exit Sub
        If MsgBox(s & vbCrLf & vbCrLf & mDesk.ValueOf(s) & vbCrLf & vbCrLf & "Add it to the watches?", vbQuestion + vbYesNo, "Quick Watch") = vbYes Then mDesk.AddWatch s, 0, "*", "*": SeeLow 1, 1
    Case "breakpoint": ToggleBreakpoint d, Code(mNow).CaretL
    Case "clearbreaks": ClearMarks 2: mDesk.ForgetBreakpoints
    Case "setnext": If BeforeGoingOn() Then mDesk.SetNext d, Code(mNow).CaretL
    Case "shownext": mDesk.PickFrame "f0"
    ' ---- Run
    Case "break": mDesk.BreakNow
    Case "end": mDesk.EndRun
    Case "restart": LeaveEditors: mDesk.Restart
    ' ---- Tools, Window, Help
    Case "addproc"
        s = ProcBox.Ask()
        Unload ProcBox
        If s <> "" Then If MayEdit() Then mHelp.WriteProc Code(mNow), Split(s, vbLf)(0), Split(s, vbLf)(1): Edited1
    Case "notes": EditNotes
    Case "menus"
        If mShown(mNow).Design Is Nothing Then ShowDoc mShown(mNow), , True
        If Not mShown(mNow).Design Is Nothing Then If MayChange(mShown(mNow)) Then MenuBox.Edit mShown(mNow).Design: Unload MenuBox
    Case "options"
        If OptionsBox.Ask() Then SaveOptions: PickTheme OptDark: UseLooks
        Unload OptionsBox
    Case "closetab": CloseTab mNow, Tabs(mNow).Chosen + 1
    Case "closeall"
        Do While mDocs(mNow).Count > 0
            CloseTab mNow, 1
        Loop
    Case "nexttab", "backtab"
        k = mDocs(mNow).Count
        If k > 1 Then PutView mNow, (Tabs(mNow).Chosen + IIf(Key = "nexttab", 1, k - 1)) Mod k + 1: ShowTabs: FocusHalf
    Case "about": MsgBox "UBE - Ube's Basic Experiment" & vbCrLf & vbCrLf & "The language of Visual Basic 6 for 64-bit Windows and Linux.", vbInformation, "About UBE"
    End Select
End Sub

' Leaves the editors, and saves first if the user wants that. False: do not start.
Private Function BeforeRun() As Boolean
    LeaveEditors
    LookOutside True, Nothing
    BeforeRun = True
    If OptSaveFirst = 0 Or Work.Unsaved() = "" Then Exit Function
    If OptSaveFirst = 2 Then BeforeRun = SaveAll() Else BeforeRun = MayLoseTexts("")
End Function

Private Sub InsertFile(ByVal Path As String)
    Dim enc As Long, t As String, n As Long
    On Error GoTo Failed
    t = LoadText(Path, enc)
    t = Mid$(t, HeadSize(t, n) + 1)
    Code(mNow).SelText = Replace(Replace(t, vbCrLf, vbLf), vbLf, vbCrLf)
    Edited1
    Exit Sub
Failed:
    MsgBox Path & ": " & Err.Description, vbExclamation, IDE_NAME
End Sub
