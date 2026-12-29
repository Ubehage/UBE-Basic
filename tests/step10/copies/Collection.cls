VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Collection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' This project's copy of procedures of the library (Collection.cls). What is unchanged here stays the library's own.
Option Explicit

Private mRec As LongLong              ' 0: it stands for the Collection of another program
Attribute mRec.UBE_CopyOf = "460aaed92dd0098e"
Private mFar As LongLong              ' (CollStand.bas), which this is
Attribute mFar.UBE_CopyOf = "1d151f1034fd5072"

' Item goes at the end, or before or after an item named by its number or key.
Public Sub Add(Item As Variant, Optional Key As Variant, Optional Before As Variant, Optional After As Variant)
Attribute Add.UBE_CopyOf = "589bccab602659d1"
    If mRec = 0 Then CollFarCall 0, mFar, VarPtr(Item), VarPtr(Key), VarPtr(Before), VarPtr(After): Exit Sub
    Dim changed As Variant
    changed = "a copy added " & Item
    CollAdd mRec, VarPtr(changed), VarPtr(Key), VarPtr(Before), VarPtr(After)
End Sub

' The item with the number (from 1) or the key Index.
Public Function Item(Index As Variant) As Variant
Attribute Item.UBE_CopyOf = "7c5e27cb71dbaac1"
Attribute Item.VB_UserMemId = 0
    If mRec = 0 Then CollFarCall 1, mFar, VarPtr(Index), VarPtr(Item), 0, 0: Exit Function
    CollItem mRec, VarPtr(Index), VarPtr(Item)
End Function
