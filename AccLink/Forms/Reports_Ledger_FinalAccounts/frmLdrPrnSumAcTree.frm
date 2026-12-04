VERSION 5.00
Begin VB.Form frmLdrPrnSumAcTree
   Caption         =   "frmLdrPrnSumAcTree"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin VB.CheckBox chk_334
   End
   Begin Crystal.CrystalReport CrystalReport_348
   End
End
Attribute VB_Name = "frmLdrPrnSumAcTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLdrPrnSumAcTree (Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_e8ac60(ByRef pArg1 As Variant)
    Dim sVar_2c As String
    Dim vVar_e8 As Variant
    mField_68 = 65535
    gCon.Execute "delete from ldr1"
    Do
        mRsCheck.AddNew
        mRsCheck!sr_no = mRsCheck
        mRsCheck.Update
    Loop
    Do
        mRsCheck.AddNew
        mRsCheck!sr_no = mRsCheck
        mRsCheck.Update
    Loop
    mRsCheck.Requery
    If mRsCheck.RecordCount <= 0 Then
        MsgBox "No Data Selected For Report", 64, "Message"
    Else
        If pArg1 = 2 Then
            If Me < 8 Then
                CrystalReport_348.DataFiles(0) = gDataPath & "Accurate.mdb"
                CrystalReport_348.ReportFileName = App.Path & "\Reports\LDRSUMAC.rpt"
                CrystalReport_348.Value = gConStr
                CrystalReport_348.UserName = "admin"
                CrystalReport_348.Password = App.Path & "\Reports\LDRSUMAC.rpt" & gDbPassword
                CrystalReport_348.Value = vVar_e8
                CrystalReport_348.Value = "CompName =  '" & gCompName & "'"
                CrystalReport_348.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
                CrystalReport_348.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & _
                    gCompCity & "'"
                CrystalReport_348.Value = "mgpg = '" & CStr(0) & "'"
                CrystalReport_348.Value = "mrundate = '" & CStr(0) & "'"
                CrystalReport_348.Value = "mwithop = " & CStr(0)
                CrystalReport_348.Value = "mgdop = " & CStr(mField_74)
                CrystalReport_348.Value = "mgcop = " & CStr(mField_7c)
                sVar_2c = 0x4fb0a0
                Call Proc_007171b0()
                CrystalReport_348.Action = 1
            End If
        End If
    End If
End Sub

Private Sub AddRecord_e8d160()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim vVar_5c As Variant
    Call Proc_00703b80()
    mField_68 = 65535
    mSql = "select * from Control " & "where prog_name = 'LDRPRN'"
    Call OpenRecordset(mField_48, "select * from Control " & "where prog_name = 'LDRPRN'")
    If mField_48.RecordCount <= 0 Then
        mField_48.AddNew
        mField_48!prog_name = "LDRPRN"
        mField_48!no_1 = 1
        mField_48.Update
    Else
        mField_48!no_1 = vVar_5c
        mField_48.Update
        If 1 = mField_48!no_1 Then
            mField_60 = 65535
        Else
            mField_48!no_1 = 1
            mField_48.Update
        End If
    End If
    mSql = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mSql = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mSql = "select a.*,b.name,b.grp_flag from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name,b.grp_flag from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub SaveRecord_e8daa0(ByRef pArg1 As Variant)
    If mField_60 = 0 Then
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub DeleteRecord_e8e330()
    Dim rs_78 As ADODB.Recordset
    Dim rs_c0 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_17c As Variant
    Dim vVar_1ac As Variant
    mSql = "delete from tmpprn2"
    mSql = "select * from tmpprn2 "
    Set rs_c0 = New ADODB.Recordset
    mSql = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_340.Text, "yyyymmdd") & "' "
    If mField_68 <> 0 Then
        mSql = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
            "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
            "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_340.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' "
    End If
    mSql = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_340.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_340.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Do
        Do
            mSql = "code1 = '" & "' " & "  and code2 = '" & ctl_344.Text & "'"
            If "C" = 0 Then
                mSql = "Bal_1_" & Format(0, 0x4f7f68)
            Else
                mSql = "Bal_2_" & Format(0, 0x4f7f68)
            End If
        Loop
        mSql = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
            "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
            "  and a.op_bal > 0 "
        Call OpenRecordset(mRsTemp, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
            "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
            "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
        mSql = "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & _
            (IIf(0, 0, 0) + ctl_344.Text) & "' " & "  and acc_code <> '" & vVar_17c & "' and dbcr <> '" & _
            vVar_1ac & "' "
        Call OpenRecordset(rs_78, "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & _
            (IIf(0, 0, 0) + ctl_344.Text) & "' " & "  and acc_code <> '" & vVar_17c & "' and dbcr <> '" & _
            vVar_1ac & "' ")
        mSql = "code1 = '" & "' " & "  and code2 = '" & "select * from eff " & "where bt = '" & "' " & _
            "  and id_no = '" & "'"
        If "C" = 0 Then
            mSql = "Bal_1_" & Format(0, 0x4f7f68)
        Else
            mSql = "Bal_2_" & Format(0, 0x4f7f68)
            If "C" = 0 Then
                mSql = "Bal_1_" & Format(0, 0x4f7f68)
            Else
                mSql = "Bal_2_" & Format(0, 0x4f7f68)
            End If
        End If
    Loop
    Do
        If IsNull(0) Then
            If Not (IsNull(0)) Then
                mSql = mRsAux & ctl_33c.Value & "'"
            End If
        End If
    Loop
    mSql = "delete from tmpprn2 where code2_flg <> 'Y'"
    sSqlQuery = "where code2 = '"
End Sub

Private Sub Proc_00e95ae0()
    Dim vVar_110 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_110) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmLdrPrnSumAcTree", "Proc_00e95ae0", Err.Number, Err.Description)
End Sub
