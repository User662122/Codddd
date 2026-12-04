VERSION 5.00
Begin VB.UserControl AccUtilityN
   Begin VB.Label lbl_3ac
   End
   Begin MSComctlLib.ProgressBar prg_3b0
   End
   Begin VB.Label lbl_3b4
   End
End
Attribute VB_Name = "AccUtilityN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccUtilityN (UserControls/AccUtilityN.ctl)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 30)
' =============================================================================

Private mField_15c As Variant
Private mField_1a4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Public Sub cmdComm_Click()
    On Error GoTo ErrHandler
    Exit Sub
ErrHandler:
    Call Error_Log("AccUtilityN", "cmdComm_Click", Err.Number, Err.Description)
End Sub

Public Sub BackColor_Let(ByRef pArg1 As Variant)
    mRsTemp = pArg1
End Sub

Public Sub ForeColor_Let(ByRef pArg1 As Variant)
    mField_44 = pArg1
End Sub

Private Sub Proc_00da4940()
    mField_4 = "Edit"
    mField_c = 0x536368
    mField_14 = "Find"
    mField_1c = "Prev"
    mField_24 = "Last"
End Sub
