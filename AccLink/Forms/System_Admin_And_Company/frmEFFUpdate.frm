VERSION 5.00
Begin VB.Form frmEFFUpdate
   Caption         =   "frmEFFUpdate"
End
Attribute VB_Name = "frmEFFUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmEFFUpdate (Forms/System_Admin_And_Company/frmEFFUpdate.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 1)
' =============================================================================

Private mField_100 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b85570()
    Dim rs_4c As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_4c = New ADODB.Recordset
    Do
        Do
            Set rs_4c = New ADODB.Recordset
        Loop
    Loop
    sSqlQuery = "select * from eff "
    sSqlQuery = "where (bt = 'RE' and dbcr = 'C') "
    sSqlQuery = "order by bt,id_no,acc_code"
    sSqlQuery = "select * from effline "
    sSqlQuery = "where bt = '"
End Sub
