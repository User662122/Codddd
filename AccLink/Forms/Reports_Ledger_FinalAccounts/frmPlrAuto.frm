VERSION 5.00
Begin VB.Form frmPlrAuto
   Caption         =   "frmPlrAuto"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_parent_code
   End
End
Attribute VB_Name = "frmPlrAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlrAuto (Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub AddRecord_ac0880()
    MsgBox "No Process Require As Per Your Selection", 64, "Message"
    mField_54 = "select * from accmst where acc_code = 'A100000001'"
    Call OpenRecordset(mRsAux, "select * from accmst where acc_code = 'A100000001'")
    If Not (mRsAux.RecordCount) Then
        mRsAux.AddNew
        mRsAux!acc_code = "A100000001"
        mRsAux!Name = "PROFIT AND LOSS A/C(System)"
        mRsAux!acc_type = 0x5211d8
        mRsAux!grp_flag = "N"
        mRsAux!sys_flag = "Y"
        mRsAux!final_grp = "A000000002"
        mRsAux.Update
        mField_54 = "select * from accbom where compon_code = 'A100000001'"
        Call OpenRecordset(mRsCheck, "select * from accbom where compon_code = 'A100000001'")
        mRsCheck.AddNew
        mRsCheck!parent_code = "A000000002"
        mRsCheck!compon_code = "A100000001"
        mRsCheck.Update
    End If
    mField_54 = "select * from trantype where bt = 'JV' and tran_type = '51'"
    Call OpenRecordset(mRsTemp, "select * from trantype where bt = 'JV' and tran_type = '51'")
    If Not (mRsTemp.RecordCount) Then
        mRsTemp.AddNew
        mRsTemp!bt = "JV"
        mRsTemp!tran_type = "04'"
        mRsTemp!Name = "P & L JV"
        mRsTemp!ShortName = 0x521344
        mRsTemp!type_flag = "Y"
        mRsTemp.Update
    End If
End Sub

Private Sub Proc_00ac1590()
    Call Proc_00703b80()
End Sub

Private Sub QueryData_ac1640()
    Dim rs_4c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_78 As Variant
    mField_54 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_4c = New ADODB.Recordset
    mField_54 = "select * from accmst order by acc_code"
    Call OpenRecordset(mRsAux, "select * from accmst order by acc_code")
    mField_54 = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '51' " & "order by id_no"
    Call OpenRecordset(mField_44, "select * from inf " & "where bt = 'JV' " & "  and tran_type = '51' " & _
        "order by id_no")
    Do
        mField_54 = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & _
            "  and id_no = '" & vVar_78 & "' " & "order by id_no"
        Call OpenRecordset(mField_4c, "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & _
            "  and id_no = '" & vVar_78 & "' " & "order by id_no")
        Do
            Do
                Do
                    Call Proc_00707580()
                    Call Proc_00707660()
                Loop
            Loop
        Loop
    Loop
    mField_54 = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & "order by id_no"
    Call OpenRecordset(mField_48, "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & _
        "order by id_no")
    mField_54 = "select * from accmst " & "where (final_grp = 'A000000003' " & _
        "       or final_grp = 'A000000004') " & "  and grp_flag <> 'Y' " & "  and cl_bal <> 0 " & _
        "order by name"
    Call OpenRecordset(mRs, "select * from accmst " & "where (final_grp = 'A000000003' " & _
        "       or final_grp = 'A000000004') " & "  and grp_flag <> 'Y' " & "  and cl_bal <> 0 " & _
        "order by name")
    Set rs_4c = New ADODB.Recordset
    Do
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    sSqlQuery = "select uid from uid"
End Sub
