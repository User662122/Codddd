VERSION 5.00
Begin VB.Form FrmMstInqNew
   Caption         =   "FrmMstInqNew"
   Begin VB.CheckBox chk_308
   End
End
Attribute VB_Name = "FrmMstInqNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmMstInqNew (Forms/Masters/FrmMstInqNew.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_2b0 As Variant
Private mField_30 As Variant
Private mField_3e As Variant
Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_c8 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_112ce20()
    Dim rs_3c As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    sSqlQuery = "select * from accbom a, accmst b "
    sSqlQuery = "where acc_code = compon_code "
    sSqlQuery = "select * from accbom "
    sSqlQuery = "where compon_code = '"
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code "
End Sub

Private Sub Proc_0112ed90()
    Dim rs_38 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_38 = New ADODB.Recordset
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code "
End Sub

Private Sub QueryData_11309c0()
    Dim rs_20 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim vVar_a0 As Variant
    Call Proc_00703b80()
    chk_308.Value = vVar_a0
    Set rs_20 = New ADODB.Recordset
    rs_20.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    mField_3e = 65535
    sVar_1c = 0
    sVar_18 = 0
    Call RebuildAccountHierarchy()
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code  "
    sSqlQuery = "order by Acc_code "
End Sub

Private Sub Proc_011312d0()
    Dim vVar_20 As Variant
    chk_308.Value = vVar_20
End Sub

Private Sub Proc_01131430()
    Dim rs_4c As ADODB.Recordset
    Dim sSqlQuery As String
    If mField_68 <> 0 Then
        mField_68 = 0
    End If
    Set rs_4c = New ADODB.Recordset
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code "
End Sub

Private Sub Proc_01132e20()
    Dim rs_30 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_30 = New ADODB.Recordset
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code "
End Sub
