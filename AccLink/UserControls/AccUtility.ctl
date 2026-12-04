VERSION 5.00
Begin VB.UserControl AccUtility
   Begin VB.Label lbl_3a8
   End
End
Attribute VB_Name = "AccUtility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccUtility (UserControls/AccUtility.ctl)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 22)
' =============================================================================

Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset

Public Sub BackColor_Let(ByRef pArg1 As Variant)
    mRsCheck = pArg1
End Sub

Public Sub ForeColor_Let(ByRef pArg1 As Variant)
    mRsTemp = pArg1
End Sub
