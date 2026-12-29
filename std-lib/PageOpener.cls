VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PageOpener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Opens the property pages of a UserControl. This class does nothing: a program that opens any has PageMaker, which extends it, and only then the
' pages are in the program (Compilation.HasPages, CodeGen.WriteClassNames).
Option Explicit

' Inside has the pages; Owner is the window that waits. False: it has none.
Friend Function OpenPages(ByVal Inside As UserControl, ByVal Owner As LongLong) As Boolean
End Function
