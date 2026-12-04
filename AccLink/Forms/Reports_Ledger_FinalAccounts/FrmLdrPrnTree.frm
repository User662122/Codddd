VERSION 5.00
Begin VB.Form FrmLdrPrnTree
   Caption         =   "FrmLdrPrnTree"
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
   Begin VB.CheckBox chk_358
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "FrmLdrPrnTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmLdrPrnTree (Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 18)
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
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_7e As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_9e As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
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

Private Sub DeleteRecord_11aa540()
    Dim rs_54 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_50 As String
    Dim vVar_154 As Variant
    Dim vVar_70 As Variant
    mField_88 = 65535
    gCon.Execute "delete from ldr1"
    Do
        mRsTemp.AddNew
        mRsTemp!acc_code = 0
        mRsTemp!sr_no = mRsTemp
        mRsTemp.Update
    Loop
    mField_70 = vVar_70
    Call OpenRecordset(mSql, vVar_70)
    mRsTemp.Requery
    Do
        If Not mRsTemp.EOF Then
            mSql.MoveFirst
            If mRsTemp.EOF Then
                mRsTemp.Update
            End If
            mRsTemp.MoveNext
        End If
    Loop
    mRsTemp.Requery
    If Not (mRsTemp.RecordCount) Then
        MsgBox "No Data Selected For Report", 64, "Message"
    End If
    mField_70 = 0
    Set rs_54 = New ADODB.Recordset
    8.Open 0, gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not 8.EOF Then
                8!run_bal = ((8!op_bal + 8!bal_1) - 8!bal_2)
                8!code2 = 0
            End If
        Loop
    Loop
    8.Requery
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.DataFiles(1) = gDataPath & "Accurate.mdb"
    CrystalReport1.DataFiles(2) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\" & "LDRNEW_PCK.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\" & "LDRNEW_PCK.rpt" & gDbPassword
    CrystalReport1.Value = vVar_154
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport1.Value = "mbaldisp = '" & CStr(8.EOF) & "'"
    CrystalReport1.Value = "mgpg = '" & CStr(8.EOF) & "'"
    CrystalReport1.Value = "mrundate = '" & CStr(8.EOF) & "'"
    CrystalReport1.Value = "mmontot = '" & CStr(8.EOF) & "'"
    CrystalReport1.Value = "mwithop = " & CStr(8.EOF)
    sVar_50 = 0x4fb0a0
    Call Proc_007171b0()
    CrystalReport1.Action = 1
    Call Proc_00999cc0()
    sSqlQuery = "select * from accmst "
    sSqlQuery = "where grp_flag <> 'Y' "
    sSqlQuery = "select * from tmpprn1 "
    sSqlQuery = "where frm_name = 'ACCLDR' "
    sSqlQuery = "order by sr_no,code1,format(tran_date,'yyyymmdd'),prod_1,bal_11,format(tran_date,'yyyymmdd'),sr_no"
End Sub

Private Sub AddRecord_11ad8d0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_70 = "select * from control " & "where prog_name = 'SLVCHDOC'"
    Call OpenRecordset(mField_4c, "select * from control " & "where prog_name = 'SLVCHDOC'")
    If Not (mField_4c.RecordCount) Then
        mField_4c.AddNew
        mField_4c!prog_name = "SLVCHDOC"
        mField_4c!no_1 = 0
        mField_4c.Update
        mField_4c.Requery
    End If
    If 1 = mField_4c!no_1 Then
        mField_a8 = 65535
    End If
    mField_88 = 65535
    mField_70 = "select * from Control " & "where prog_name = 'LDRPRN'"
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
            mField_80 = 65535
        Else
            mField_4c!no_1 = 1
            mField_4c.Update
        End If
    End If
    mField_70 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from ldr1 order by acc_code")
    mField_70 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_70 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsCheck, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub SaveRecord_11ae7e0(ByRef pArg1 As Variant)
    If mField_80 = 0 Then
        mField_4c!no_1 = 0
        mField_4c.Update
    End If
End Sub

Private Sub QueryData_11ae930()
    Dim rs_ec As ADODB.Recordset
    Dim sVar_cc As String
    Dim sVar_d0 As String
    Dim sVar_d4 As String
    Dim sVar_d8 As String
    Dim vVar_2b4 As Variant
    Dim vVar_cc As Variant
    Dim vVar_d0 As Variant
    mField_70 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_ec = New ADODB.Recordset
    rs_ec.Open "select * from tmpprn1 " & "where frm_name = 'ACCLDR'", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & _
        "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & _
        "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"
    Call OpenRecordset(mField_44, "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & _
        "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & _
        "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no")
    sVar_cc = 0x556760
    Call GetPrintSetup()
    mField_74 = vVar_cc
    sVar_cc = 0x4fb0a0
    Call GetPrintSetup()
    mField_74 = 0x4fb0a0
    Do
        Do
            If rsTemp.EOF Then
                Call Proc_0070c930()
            End If
            If 0 > mField_44!sr_no Then
                sVar_cc = "#######0.00"
                Call Proc_00705fd0()
            Else
                If 0 < mField_44!sr_no Then
                    sVar_cc = "#######0.00"
                    Call Proc_00705fd0()
                Else
                End If
            End If
            Do
                Do
                    If "Op-Bal" = Trim(mField_44!Naration) Then
                        sVar_cc = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_d4 = "#######0.00"
                        Call Proc_00705fd0()
                    Else
                        Call Proc_00719be0()
                        sVar_d0 = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_d8 = "#######0.00"
                        Call Proc_00705fd0()
                    End If
                    If 25 <> 1 Then
                        sVar_cc = "#######0.00"
                        Call Proc_00705fd0()
                    Else
                    End If
                    If Not ("Op-Bal" = Trim(mField_44!Naration)) Then
                        If 25 > Len(Trim(mField_44!accName)) Then
                            Call Proc_00719be0()
                        End If
                    End If
                    sVar_d0 = "'"
                    Call Proc_0070c930()
                    mField_44.MoveNext
                Loop
                If Not mField_44.EOF Then
                    If mField_44.EOF <> 1 Then
                        mField_78 = ""
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_78 = "-----------"
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_78 = vVar_2b4
                        mField_78 = ""
                        Call Proc_00705520()
                        mField_78 = vVar_cc
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_78 = vVar_2b4
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_78 = vVar_d0
                    End If
                End If
            Loop
            sVar_cc = "########.00"
            Call Proc_00705fd0()
            sVar_d4 = "########.00"
            Call Proc_00705fd0()
            If 80 <> 1 Then
                mField_7e = lvw_320
                sVar_cc = "########.00"
                Call Proc_00705fd0()
                sVar_d4 = "########.00"
                Call Proc_00705fd0()
                sVar_d8 = "########.00"
                Call Proc_00705fd0()
                sVar_d4 = "########.00"
                Call Proc_00705fd0()
            Else
            End If
            sVar_cc = "#######0.00"
            Call Proc_00705fd0()
            sVar_cc = "#######0.00"
            Call Proc_00705fd0()
            If 80 <> 1 Then
                Call Proc_0070dde0()
            End If
            sVar_cc = "####0"
            Call Proc_00705fd0()
        Loop
    Loop
End Sub

Private Sub QueryData_11b4090()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_178 As Variant
    mField_7e = gCompAdr1 & "'" & gCompAdr2
    mField_78 = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    Me = vVar_178
    mField_70 = "select * from addr " & "where acc_code = '" & mField_44!code1 & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from addr " & "where acc_code = '" & mField_44!code1 & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    Call Proc_0070dde0()
    mField_9e = 1
    mField_78 = Trim(ctl_354.Text) & " From " & Format(ctl_348.Text, "dd/mm/yyyy") & " To " & _
        Format(ctl_344.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mField_78 = Me
End Sub

Private Sub DeleteRecord_11b63d0()
    Dim rs_d4 As ADODB.Recordset
    Dim vVar_1a0 As Variant
    Dim vVar_1e0 As Variant
    Dim vVar_2c As Variant
    mField_70 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_70 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_d4 = New ADODB.Recordset
    mField_70 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(0, "select * from trantype " & "order by bt,tran_type")
    mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & "' "
    If mField_88 <> 0 Then
        mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
            "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
            "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_344.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' "
    End If
    mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mField_44, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Me = ""
    If "JV" = vVar_2c Then
        mField_70 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & _
            "  and dbcr = '" & vVar_1e0 & "'"
        Call OpenRecordset(mField_58, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & _
            "  and dbcr = '" & vVar_1e0 & "'")
    End If
    mField_70 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & _
        "  and acc_code2 = '" & vVar_1e0 & "'"
    Call OpenRecordset(mField_58, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & _
        "  and acc_code2 = '" & vVar_1e0 & "'")
    mField_70 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_1a0 & "' " & _
        "  and line_no = " & IIf(0 = vVar_1e0, 1, 0)
    Call OpenRecordset("", "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_1a0 & "' " & _
        "  and line_no = " & IIf(0 = vVar_1e0, 1, 0))
    mField_a4 = ""
    Do
        mField_70 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_1a0 & "' " & _
            "  and line_no = " & IIf(0 = vVar_1e0, 1, 0)
        Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_1a0 & "' " & _
            "  and line_no = " & IIf(0 = vVar_1e0, 1, 0))
        mField_a4 = ""
        mField_70 = "bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and tran_type = '" & "'"
        mField_70 = "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and tran_type = '" & "' " & _
            "  and tran_type = '" & (0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))) & "' "
        Call OpenRecordset(mField_68, "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and tran_type = '" & "' " & _
            "  and tran_type = '" & (0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))) & "' ")
        Call Proc_00719ab0()
    Loop
    mField_70 = "bt = '" & "' " & "  and tran_type = '" & "'"
    mField_a4 = ""
    If "PA" = "bt = '" & "' " Then
        mField_70 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & _
            "  and tran_type = '" & "' " & "  and tran_type = '" & _
            (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")) & "' " & "  and line_no = " & _
            IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
            "tran_type = '" & "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '" & _
            IIf("" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '"), "", "") & Trim(0)), 1, 0)
        Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & _
            (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")) & "' " & "  and line_no = " & _
            IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
            "tran_type = '" & "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '" & _
            IIf("" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '"), "", "") & Trim(0)), 1, 0))
        mField_a4 = ""
    Else
    End If
    If IsNull(0) <> 1 Then
        mField_70 = "select naration from ptl " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & _
            "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & _
            "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "' " & "  and acc_code = '" & _
            (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")) & "' "
        Call OpenRecordset(mField_5c, "select naration from ptl " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & _
            "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
            Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & _
            "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & _
            "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & _
            "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "' " & "  and acc_code = '" & _
            (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
            Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
            ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '")) & "' ")
    End If
    mField_70 = "select * from pth " & "where bt = '" & _
        Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "' " & "  and tran_type = '" & _
        IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & _
        IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0)) & _
        IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "select naration from ptl " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & _
        "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "' " & "' "
    Call OpenRecordset(mField_68, "select * from pth " & "where bt = '" & _
        Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "' " & "  and tran_type = '" & _
        IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & _
        IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0)) & _
        IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & _
        "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "select naration from ptl " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
        "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & _
        Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & _
        "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & _
        "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
        Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & _
        "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & _
        Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & _
        Trim(0))), "", "") & "' " & "' ")
    Call Proc_00719ab0()
    mField_70 = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
        "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 "
    Call OpenRecordset(mField_44, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
        "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
    Call Proc_00719ab0()
End Sub

Private Sub DeleteRecord_11c9430()
    Dim rs_f4 As ADODB.Recordset
    Dim vVar_38 As Variant
    mField_70 = "delete from tmpprn1"
    mField_70 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_f4 = New ADODB.Recordset
    mField_70 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(mField_60, "select * from trantype " & "order by bt,tran_type")
    mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " "
    If mField_88 <> 0 Then
        mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
            "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
            "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
            Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_344.Text, "yyyymmdd") & " " & "  and b.tran_type <> '51' "
    End If
    mField_70 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"
    Call OpenRecordset(mField_44, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no")
    mField_70 = "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & _
        "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & _
        Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & _
        Format(ctl_348.Text, "yyyymmdd") & " " & " group by a.Acc_Code "
    Set Me = New ADODB.Recordset
    Call OpenRecordset(Me, "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & _
        "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & _
        Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & _
        Format(ctl_348.Text, "yyyymmdd") & " " & " group by a.Acc_Code ")
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Set mField_64 = New ADODB.Recordset
    Me = ""
    Me = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and vchno = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and acc_code2 = '" & _
        "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "'"
    Call OpenRecordset("select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and vchno = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and acc_code2 = '" & _
        "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "'", "select * from eff " & "where bt = '" & "' " & _
        "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and vchno = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and acc_code2 = '" & _
        "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "'")
    mField_70 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
        ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and tran_type = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and line_no = " & _
        IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0)
    Call OpenRecordset("select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
        ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and vchno = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and acc_code2 = '" & _
        "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " " & "'", "select * from effline " & "where bt = '" & "' " & _
        "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and tran_type = '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' " & "  and line_no = " & _
        IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0))
    If "PA" <> 0 Then
        mField_a4 = ""
        Do
            mField_70 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and tran_type = '" & _
                Format(ctl_348.Text, "yyyymmdd") & "' " & "  and line_no = " & _
                IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
                Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0)
            Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & "' " & _
                "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & _
                "  and tran_type = '" & Format(ctl_348.Text, "yyyymmdd") & "' " & "  and line_no = " & _
                IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & _
                Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0))
            If "PA" <> 0 Then
                mField_a4 = ""
            Else
            End If
            mField_70 = "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & _
                "  and tran_type = '" & "'"
            mField_70 = "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & (0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))) & "' "
            Call OpenRecordset(mField_68, "select * from pth " & "where bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & (0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))) & "' ")
            Call Proc_00719ab0()
        Loop
        mField_70 = IIf("" = Trim(""), "", "")
        mField_a4 = ""
        mField_70 = "select * from pth " & "where bt = '" & Len("bt = '" & "' and " & "tran_type = '" & _
            "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
            IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
            IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
            "id_no = '") & "' " & "  and vchno = '" & IIf("" = Trim(""), "", "") & "' " & _
            "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & _
            "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & _
            IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & _
            Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & _
            Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
            Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & _
            Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
            "  and tran_type = '" & "' "
        Call OpenRecordset(mField_68, "select * from pth " & "where bt = '" & Len("bt = '" & "' and " & _
            "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
            IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
            IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
            "id_no = '") & "' " & "  and vchno = '" & IIf("" = Trim(""), "", "") & "' " & _
            "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & _
            "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & _
            IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & _
            "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & _
            Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & _
            Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
            Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & _
            Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
            Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
            "  and tran_type = '" & "' ")
        Call Proc_00707580()
        If "PA" = "" = "" Then
            mField_70 = "select * from effline " & "where bt = '" & Len(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = ""))) & "' " & "  and vchno = '" & "'" & _
                (0 = "" And "acc_code = '" & "'" = "") & "' " & "  and tran_type = '" & "bt = '" & "' and " & _
                "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
                "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' " & "  and line_no = " & IIf(0 = "bt = '" & "' and " & _
                "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
                "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' " & "  and line_no = '", 1, 0)
            Call OpenRecordset(mField_54, "select * from effline " & "where bt = '" & _
                Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = ""))) & "' " & _
                "  and vchno = '" & "'" & (0 = "" And "acc_code = '" & "'" = "") & "' " & _
                "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & _
                "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & _
                "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' " & "  and line_no = " & IIf(0 = "bt = '" & "' and " & _
                "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
                "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' " & "  and line_no = '", 1, 0))
            If "PA" <> Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = ""))) Then
                mField_a4 = Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")))
            End If
        End If
        If IsNull(0) <> 1 Then
            mField_70 = "select naration from ptl " & "where bt = '" & Len(Mid(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = "")))) & IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = ""))))), "", "") & Len(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = "")))) & "' " & "  and id_no = '" & _
                IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = ""))))), "", "") & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & _
                "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
                "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' "
            Call OpenRecordset(mField_5c, "select naration from ptl " & "where bt = '" & _
                Len(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")))) & _
                IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = ""))))), "", "") & Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & _
                "'" = "")))) & "' " & "  and id_no = '" & IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & _
                (0 = "" And "acc_code = '" & "'" = ""))))), "", "") & "' " & "  and acc_code = '" & "bt = '" & _
                "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & _
                "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & _
                IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & _
                IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & _
                Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & _
                "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & _
                "  and tran_type = '" & "' ")
        End If
        Call Proc_00707660()
        Call Proc_00719ab0()
        mField_70 = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
            "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
            "  and a.op_bal > 0 "
        Call OpenRecordset(mField_44, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
            "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
            "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
        If Not (IsNull(0)) Then
            Call Proc_00719ab0()
        End If
    End If
End Sub
