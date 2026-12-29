VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PropertyPage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's PropertyPage (vb6-lang/23-components.md "PropertyPage"; compiler/DESIGN.md "Property pages"). The class of a .pag extends it. It is a
' UserControl that stands in a dialog: UBE's own (PageFrame.frm), or that of another program (Ports.bas).
Option Explicit
Inherits UserControl
Hides InitProperties ReadProperties WriteProperties Show Hide EnterFocus ExitFocus AccessKeyPress AmbientChanged HitTest
Hides AsyncReadProgress AsyncReadComplete Resize Extender Ambient Parent ContainedControls ParentControls PropertyPages EventsFrozen Size
Hides BorderStyle AccessKeys BackStyle MaskColor MaskPicture ClipBehavior HitBehavior AsyncRead CancelAsyncRead Hyperlink PropertyChanged
Hides CanPropertyChange GetDataMember DataMembers DataMemberChanged
Shows Caption HelpContextID

Public Event SelectionChanged()
Public Event ApplyChanges()
Public Event EditProperty(PropertyName As String)

Private mChosen As SelectedControls
Private mChanged As Boolean
Private mReading As Boolean       ' SelectionChanged runs
Private mTold As LongLong         ' who wants to hear that Changed is another one: a function, and what it gets
Private mToldWith As LongLong
Private mLooks As String          ' what the standard pages show of the control: UserControl.LooksOf

' ---------------------------------------------------------------- for std-lib

Friend Sub Watch(ByVal Teller As LongLong, ByVal With1 As LongLong, ByVal Looks As String)
    mTold = Teller: mToldWith = With1: mLooks = Looks
End Sub

Friend Property Get LooksHere() As String
    LooksHere = mLooks
End Property

' The controls that it is about.
Friend Sub TakeControls(ByVal List As Collection)
    Set mChosen = New SelectedControls
    mChosen.Start List
    mReading = True
    RaiseEvent SelectionChanged
    mReading = False
    mChanged = False
End Sub

Friend Sub Apply()
    RaiseEvent ApplyChanges
    mChanged = False
End Sub

Friend Sub Edit(ByVal Name As String)
    RaiseEvent EditProperty(Name)
End Sub

' The dialog is done with it.
Friend Sub LetControlsGo()
    mTold = 0
    Set mChosen = Nothing
End Sub

' (101 or 179 pixels high: the size is in the .pag as well)
Friend Property Let StandardSize(ByVal NewValue As Integer)
End Property

' ---------------------------------------------------------------- the members

Public Property Get SelectedControls() As SelectedControls
    If mChosen Is Nothing Then Set mChosen = New SelectedControls: mChosen.Start New Collection
    Set SelectedControls = mChosen
End Property

' There is something to apply. (What SelectionChanged does to the page's controls does not count.)
Public Property Get Changed() As Boolean
    Changed = mChanged
End Property

Public Property Let Changed(ByVal NewValue As Boolean)
    Dim k As Long
    mChanged = NewValue
    If mTold <> 0 And Not mReading Then k = ComCall(mTold, -1, mToldWith, -CLng(NewValue))
End Property
