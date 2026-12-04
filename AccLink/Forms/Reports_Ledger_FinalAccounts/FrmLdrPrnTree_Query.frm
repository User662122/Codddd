VERSION 5.00
Begin VB.Form FrmLdrPrnTree_Query
   Caption         =   "FrmLdrPrnTree_Query"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_330
   End
   Begin MSComctlLib.ListView lvw_334
   End
   Begin VB.TextBox txt_no_1
   End
   Begin VB.CheckBox chk_350
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "FrmLdrPrnTree_Query"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmLdrPrnTree_Query (Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 17)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_76 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_96 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_1270d10()
    Dim sVar_3c As String
    Dim vVar_120 As Variant
    Dim vVar_5c As Variant
    mField_80 = 65535
    gCon.Execute "delete from ldr1"
    Do
        mRsTemp.AddNew
        mRsTemp!acc_code = 0
        mRsTemp!sr_no = mRsTemp
        mRsTemp.Update
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    MsgBox "No Data Selected For Report" & " " & "Message", 0
    CrystalReport1.DataFiles(0) = CrystalReport1
    CrystalReport1.ReportFileName = App.Path
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & gDbPassword
    CrystalReport1.Value = vVar_120
    CrystalReport1.Value = vVar_5c
    CrystalReport1.Value = gCompAdr2
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", Trim(gCompAdr3)) & gCompCity & "'"
    CrystalReport1.Value = CStr(0)
    sVar_3c = 0x4fb0a0
    Call Proc_007171b0()
    CrystalReport1.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub AddRecord_12731f0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_68 = "select * from control " & "where prog_name = 'SLVCHDOC'"
    Call OpenRecordset(mField_4c, "select * from control " & "where prog_name = 'SLVCHDOC'")
    If mField_4c.RecordCount <= 0 Then
        mField_4c.AddNew
        mField_4c!prog_name = "SLVCHDOC"
        mField_4c!no_1 = 0
        mField_4c.Update
        mField_4c.Requery
    Else
    End If
    If 1 = mField_4c!no_1 Then
        mField_a0 = 65535
    End If
    mField_80 = 65535
    mField_68 = "select * from Control " & "where prog_name = 'LDRPRN'"
    Call OpenRecordset(mField_4c, "select * from Control " & "where prog_name = 'LDRPRN'")
    If Not (mField_4c.RecordCount) Then
        mField_4c.AddNew
        mField_4c!prog_name = "LDRPRN"
        mField_4c!no_1 = 1
        mField_4c.Update
    Else
        mField_4c!no_1 = 0
        mField_4c.Update
        If 1 = mField_4c!no_1 Then
            mField_78 = 65535
        Else
            mField_4c!no_1 = 1
            mField_4c.Update
        End If
    End If
    mField_68 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from ldr1 order by acc_code")
    mField_68 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_68 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsCheck, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub SaveRecord_12740d0(ByRef pArg1 As Variant)
    If mField_78 = 0 Then
        mField_4c!no_1 = 0
        mField_4c.Update
    End If
End Sub

Private Sub QueryData_1274220()
    Dim rs_e4 As ADODB.Recordset
    Dim sVar_cc As String
    Dim sVar_d4 As String
    Dim sVar_d8 As String
    Dim vVar_28c As Variant
    Dim vVar_294 As Variant
    Dim vVar_cc As Variant
    Dim vVar_d0 As Variant
    mField_68 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_e4 = New ADODB.Recordset
    rs_e4.Open "select * from tmpprn1 " & "where frm_name = 'ACCLDR'", gCon, adOpenDynamic, adLockOptimistic
    mField_68 = "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & _
        "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & _
        "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"
    Call OpenRecordset(mField_44, "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & _
        "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & _
        "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no")
    sVar_cc = 0x556760
    Call GetPrintSetup()
    mField_6c = vVar_cc
    sVar_cc = 0x4fb0a0
    Call GetPrintSetup()
    mField_6c = 0x4fb0a0
    Do
        Do
            If 0 > mField_44!op_bal Then
                sVar_cc = "#######0.00"
                Call Proc_00705fd0()
            Else
                If 0 < mField_44!op_bal Then
                    sVar_cc = "#######0.00"
                    Call Proc_00705fd0()
                End If
            End If
            Do
                Do
                    If "Op-Bal" = Trim(0) Then
                        sVar_cc = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_d4 = "#######0.00"
                        Call Proc_00705fd0()
                    Else
                        sVar_cc = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_d4 = "#######0.00"
                        Call Proc_00705fd0()
                    End If
                    If mField_44.EOF <> 1 Then
                        sVar_cc = "#######0.00"
                        Call Proc_00705fd0()
                    Else
                    End If
                Loop
                If Not mField_44.EOF Then
                    If mField_44.EOF <> 1 Then
                        mField_70 = ""
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_70 = "-----------"
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_70 = vVar_28c
                        mField_70 = ""
                        Call Proc_00705520()
                        mField_70 = vVar_cc
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_70 = vVar_28c
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_70 = vVar_d0
                    End If
                End If
            Loop
            sVar_cc = "########.00"
            Call Proc_00705fd0()
            sVar_d4 = "########.00"
            Call Proc_00705fd0()
            If 87 <> 1 Then
                sVar_cc = "########.00"
                Call Proc_00705fd0()
                sVar_d4 = "########.00"
                Call Proc_00705fd0()
                sVar_d8 = vVar_294
                Call Proc_00705fd0()
                sVar_d4 = "########.00"
                Call Proc_00705fd0()
            End If
            sVar_cc = "#######0.00"
            Call Proc_00705fd0()
            sVar_cc = "#######0.00"
            Call Proc_00705fd0()
            If 87 <> 1 Then
                Call Proc_0070dde0()
            End If
            sVar_cc = "####0"
            Call Proc_00705fd0()
        Loop
    Loop
End Sub

Private Sub DeleteRecord_127aab0()
    Dim rs_d0 As ADODB.Recordset
    Dim vVar_19c As Variant
    Dim vVar_1dc As Variant
    Dim vVar_2c As Variant
    mField_68 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_68 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_d0 = New ADODB.Recordset
    mField_68 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(0, "select * from trantype " & "order by bt,tran_type")
    mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_360.Value, "yyyymmdd") & "' "
    If mField_80 <> 0 Then
        mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
            "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
            "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_360.Value, "yyyymmdd") & "' " & "  and b.tran_type <> '51' "
    End If
    mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_360.Value, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(0, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_360.Value, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    mField_9c = ""
    If "JV" = vVar_2c Then
        mField_68 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & _
            "  and dbcr = '" & vVar_1dc & "'"
        Call OpenRecordset(mField_58, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & _
            "  and dbcr = '" & vVar_1dc & "'")
    End If
    mField_68 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & _
        "  and acc_code2 = '" & vVar_1dc & "'"
    Call OpenRecordset(mField_58, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & _
        "  and acc_code2 = '" & vVar_1dc & "'")
    mField_68 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_19c & "' " & _
        "  and line_no = " & IIf(0 = vVar_1dc, 1, 0)
    Call OpenRecordset(0, "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_19c & "' " & _
        "  and line_no = " & IIf(0 = vVar_1dc, 1, 0))
    mField_9c = ""
    Do
        mField_68 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_19c & "' " & _
            "  and line_no = " & IIf(0 = vVar_1dc, 1, 0)
        Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_19c & "' " & _
            "  and line_no = " & IIf(0 = vVar_1dc, 1, 0))
        mField_9c = ""
        mField_68 = "bt = '" & "' " & "  and tran_type = '" & "'"
    Loop
    mField_68 = "bt = '" & "' " & "  and tran_type = '" & "'"
    mField_9c = ""
    If "PA" = "bt = '" & "' " Then
        mField_68 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & _
            "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = "") & "' " & _
            "  and line_no = " & IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & "' and " & _
            "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)
        Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = "") & "' " & _
            "  and line_no = " & IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & "' and " & _
            "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0))
        mField_9c = ""
    Else
    End If
    If IsNull(0) <> 1 Then
        mField_68 = "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "bt = '" & _
            "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & (0 Or "" = "") & "' "
        Call OpenRecordset(mField_5c, "select naration from ptl " & "where bt = '" & "' " & _
            "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & _
            (0 Or "" = "") & "' ")
    End If
    mField_68 = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
        "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 "
    Call OpenRecordset(mField_44, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
        "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
End Sub

Private Sub DeleteRecord_128b950()
    Dim rs_e8 As ADODB.Recordset
    Dim vVar_38 As Variant
    mField_68 = "delete from tmpprn1"
    mField_68 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_e8 = New ADODB.Recordset
    mField_68 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(mField_60, "select * from trantype " & "order by bt,tran_type")
    mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.uid = b.uid " & _
        "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'" & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & " "
    If mField_80 <> 0 Then
        mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid " & _
            "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
            "  and b.acc_code = a.acc_code " & "  and c.uid = b.uid " & _
            "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'" & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & " " & _
            "  and b.tran_type <> '51' "
    End If
    mField_68 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.uid = b.uid " & _
        "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'" & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & " " & _
        "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"
    Call OpenRecordset(mField_44, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.uid = b.uid " & _
        "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'" & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & " " & _
        "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no")
    mField_68 = "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & _
        "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & _
        Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & _
        Format(ctl_35c.Value, "yyyymmdd") & " " & " group by a.Acc_Code "
    Set mField_64 = New ADODB.Recordset
    Call OpenRecordset(mField_64, "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & _
        "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & _
        Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & _
        Format(ctl_35c.Value, "yyyymmdd") & " " & " group by a.Acc_Code ")
    Do
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
        Set mField_64 = New ADODB.Recordset
        Do
            Do
                mField_9c = ""
                mField_68 = "select * from eff " & "where uid = " & " " & "  and acc_code2 = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_38) & "'"
                Call OpenRecordset(0, "select * from eff " & "where uid = " & " " & "  and acc_code2 = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_38) & "'")
                mField_68 = "select * from effline " & "where uid = " & " " & "  and line_no = " & _
                    IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0)
                Call OpenRecordset(mField_54, "select * from effline " & "where uid = " & " " & _
                    "  and line_no = " & IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0))
                If "PA" <> 0 Then
                    mField_9c = ""
                End If
                Do
                    mField_68 = "select * from effline " & "where uid = " & " " & "  and line_no = " & _
                        IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0)
                    Call OpenRecordset(mField_54, "select * from effline " & "where uid = " & " " & _
                        "  and line_no = " & IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0))
                    If "PA" <> 0 Then
                        mField_9c = ""
                    Else
                    End If
                    mField_68 = "bt = '" & Len(IIf((0 Or "" = ""), 0, Trim(0) & "'" & Trim(0)) & "'") & "' " & _
                        "  and tran_type = '" & "'"
                Loop
            Loop
            mField_68 = "bt = '" & Len("'" & ctl_358.Value) & "' " & "  and tran_type = '" & _
                ("SL" = 0 Or "SL" = Mid(IIf((0 Or "" = ""), 0, Trim(0) & "'" & Trim(0)) & _
                "'", 2, Len(IIf((0 Or "" = ""), 0, Trim(0) & "'" & Trim(0)) & "'")) & "'") & "'"
            mField_9c = ""
            Do
                Call Proc_00707580()
                If "PA" = "" = "" Then
                    mField_68 = "select * from effline " & "where uid = " & Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))) & " " & _
                        "  and line_no = " & IIf(0 = "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value), 1, 0)
                    Call OpenRecordset(mField_54, "select * from effline " & "where uid = " & _
                        Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))) & " " & _
                        "  and line_no = " & IIf(0 = "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value), 1, 0))
                    If "PA" <> Len(IIf(("" Or "" = ""), "", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))) Then
                        mField_9c = Len(IIf(("" Or "" = ""), "", "'" & _
                            (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))
                    End If
                End If
                If IsNull(0) <> 1 Then
                    mField_68 = "select naration from ptl " & "where bt = '" & _
                        Len(Mid(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)), 2, Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "'" & _
                        Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "' " & _
                        "  and id_no = '" & "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value) & "' " & _
                        "  and acc_code = '" & "' "
                    Call OpenRecordset(mField_5c, "select naration from ptl " & "where bt = '" & _
                        Len(Mid(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)), 2, Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "'" & _
                        Len(IIf(("" Or "" = ""), "", "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "' " & _
                        "  and id_no = '" & "'" & _
                        (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value) & "' " & _
                        "  and acc_code = '" & "' ")
                End If
            Loop
            Call Proc_00707660()
        Loop
    Loop
    mField_68 = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
        "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 "
    Call OpenRecordset(mField_44, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
        "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
End Sub
