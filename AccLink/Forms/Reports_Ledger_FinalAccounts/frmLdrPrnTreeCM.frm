VERSION 5.00
Begin VB.Form frmLdrPrnTreeCM
   Caption         =   "frmLdrPrnTreeCM"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ProgressBar prg_30c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_310
   End
   Begin MSComctlLib.ListView lvw_330
   End
   Begin MSComctlLib.ListView lvw_338
   End
   Begin MSComctlLib.ListView lvw_33c
   End
   Begin MSComctlLib.ListView lvw_340
   End
   Begin MSComctlLib.ListView lvw_348
   End
   Begin MSComctlLib.ListView lvw_34c
   End
   Begin VB.CheckBox chk_364
   End
   Begin Crystal.CrystalReport CrystalReport_36c
   End
End
Attribute VB_Name = "frmLdrPrnTreeCM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLdrPrnTreeCM (Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 18)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_1ec As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_82 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c0 As Variant
Private mField_c8 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_1327de0()
    Dim sSqlQuery As String
    Dim sVar_2c As String
    Dim vVar_100 As Variant
    Dim vVar_1c4 As Variant
    Dim vVar_4c As Variant
    Dim vVar_f0 As Variant
    gCon.Execute "delete from tmpprn1"
    gCon.Execute "delete from ldr1"
    Do
        mRsTemp.AddNew
        mRsTemp!acc_code = 0
        mRsTemp!sr_no = mRsTemp
        mRsTemp.Update
    Loop
    mField_74 = vVar_1c4
    Call OpenRecordset(mRsTemp, vVar_1c4)
    mField_74 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from ldr1 order by acc_code")
    Do
        mRsAux.Find vVar_100
        If Not mRsAux.EOF Then
            mRsTemp.AddNew
            mRsTemp!acc_code = mRsAux!acc_code
            mRsTemp.Update
        End If
    Loop
    mRsTemp.Requery
    If Not (mRsTemp.RecordCount) Then
        MsgBox "No Data Selected For Report", 64, "Message"
    Else
        If mRsAux.EOF Then
            Call Proc_00999cc0()
        Else
            CrystalReport_36c.DataFiles(0) = CrystalReport_36c
            CrystalReport_36c.ReportFileName = App
            CrystalReport_36c.Value = gConStr
            CrystalReport_36c.UserName = "admin"
            CrystalReport_36c.Password = App & gDbPassword
            CrystalReport_36c.Value = vVar_f0
            CrystalReport_36c.Value = vVar_4c
            CrystalReport_36c.Value = gCompAdr2
            CrystalReport_36c.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", Trim(gCompAdr3)) & _
                gCompCity & "'"
            CrystalReport_36c.Value = CStr(0)
            CrystalReport_36c.Value = "msum = 0"
            CrystalReport_36c.Value = "msum = 1"
            CrystalReport_36c.Value = "msum = 2"
            sVar_2c = 0x4fb0a0
            Call Proc_007171b0()
            CrystalReport_36c.Action = 1
            Call Proc_00999cc0()
        End If
    End If
    sSqlQuery = "select a.*, b.name as [ANAME] "
    sSqlQuery = "where a.acc_code = b.acc_code "
    sSqlQuery = "order by a.acc_code"
End Sub

Private Sub AddRecord_132acf0()
    Dim rs_24 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_74 = "select * from Control " & "where prog_name = 'LDRPRN'"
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
            mField_84 = 65535
        Else
            mField_4c!no_1 = 1
            mField_4c.Update
        End If
    End If
    mField_74 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from ldr1 order by acc_code")
    mField_74 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & _
        "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & _
        "order by name")
    mField_74 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
    mField_74 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from company " & "where common_master = True " & _
        "order by companyno", gConMain, adOpenDynamic, adLockOptimistic
End Sub

Private Sub SaveRecord_132b8a0(ByRef pArg1 As Variant)
    If mField_84 = 0 Then
        mField_4c!no_1 = 0
        mField_4c.Update
    End If
End Sub

Private Sub DeleteRecord_132b9f0()
    Dim rs_d4 As ADODB.Recordset
    Dim sVar_b0 As String
    Dim sVar_b4 As String
    Dim vVar_190 As Variant
    Dim vVar_204 As Variant
    Dim vVar_210 As Variant
    Dim vVar_4c As Variant
    Dim vVar_94 As Variant
    Dim vVar_b0 As Variant
    Dim vVar_b4 As Variant
    Dim vVar_b8 As Variant
    mField_74 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_d4 = New ADODB.Recordset
    mField_74 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mField_44, "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    sVar_b0 = 0x4fb0a0
    Call GetPrintSetup()
    mField_78 = 0x4fb0a0
    Do
        Do
            mField_7c = ctl_318.Text & " " & "yyyymmdd" & " " & _
                "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & _
                "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
                "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & " " & vVar_190 & "'"
            sVar_b0 = "Op. Balance"
            Call Proc_00705520()
            mField_7c = vVar_b0
            sVar_b0 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_7c = vVar_b4
            sVar_b0 = vVar_b8
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_7c = vVar_210
            Do
                Do
                    mField_7c = Format(0, "dd/mm/yy")
                    Call Proc_00705520()
                    mField_7c = vVar_204
                    Call Proc_00705520()
                    mField_7c = vVar_204
                    Call Proc_00705520()
                    mField_7c = vVar_b0
                    Call Proc_00705520()
                    mField_7c = vVar_204
                    If 34 <> 1 Then
                        If 34 = 0 Then
                            mField_9c = ""
                        Else
                        End If
                        Call Proc_00705520()
                        Me = Me
                    Else
                        Call Proc_00705520()
                        mField_7c = vVar_204
                    End If
                    If "C" = Left(Left("acc_code = '" & "'", 30), 30) Then
                        sVar_b0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_7c = vVar_b4
                    Else
                        sVar_b0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_7c = vVar_b4
                    End If
                    If 86 <> 1 Then
                        sVar_b0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_7c = vVar_204
                        sVar_b0 = "C"
                        Call Proc_00705520()
                        mField_7c = "C"
                        sVar_b0 = "D"
                        Call Proc_00705520()
                        mField_7c = vVar_204
                    End If
                    Do
                        mField_7c = ""
                        Call Proc_00705520()
                        mField_7c = vVar_204
                    Loop
                Loop
                mField_7c = ""
                sVar_b0 = "-----------"
                Call Proc_00705520()
                mField_7c = vVar_b0
                sVar_b0 = "-----------"
                Call Proc_00705520()
                mField_7c = "-----------"
                mField_7c = ""
                Call Proc_00705520()
                mField_7c = vVar_b8
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_7c = vVar_94
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_7c = vVar_204
            Loop
            If 0 > (0 + 1) Then
                mField_7c = ""
                sVar_b0 = "-----------"
                Call Proc_00705520()
                mField_7c = vVar_204
                sVar_b0 = "-----------"
                Call Proc_00705520()
                mField_7c = vVar_b0
                mField_7c = ""
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_7c = vVar_204
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_7c = vVar_b4
                mField_7c = ""
                sVar_b0 = "==========="
                Call Proc_00705520()
                mField_7c = vVar_204
                mField_7c = "Clossing Bal. Of " & ctl_318.Text
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                sVar_b4 = vVar_b0
                Call Proc_00705520()
                mField_7c = vVar_b0
                mField_7c = "Clossing Bal. Of " & ctl_318.Text
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_7c = vVar_204
            End If
            mField_82 = Me
        Loop
    Loop
    Me = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "
    Call OpenRecordset(rsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
    Do
        If 86 = 0 Then
            Me = Right("", 2) & " " & "Monthly Total For " & Right("", 2) & 0x4fbdf8 & " " & "yyyymmdd" & _
                (Format(0, "yyyymm") = vVar_4c And 0 = "yyyymmdd") & " " & vVar_190 & "'"
            sVar_b0 = "Op. Balance"
            Call Proc_00705520()
            Me = Me
            If "C" = Right("", 2) Then
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
            Else
                sVar_b0 = "########.00"
                Call Proc_00705fd0()
            End If
            Call Proc_00705520()
            Me = vVar_b4
        End If
    Loop
End Sub

Private Sub QueryData_1333710()
    Dim rs_50 As ADODB.Recordset
    Dim sVar_20 As String
    Dim sVar_28 As String
    Dim sVar_30 As String
    Dim sVar_38 As String
    mField_74 = "select name,format(tran_date,'yyyymmdd') AS TDATE,comp_nm,op_bal,sum(bal_1) AS DBBAL,sum(bal_2) AS CRBAL " & _
        "from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "group by name,format(tran_date,'yyyymmdd'),comp_nm,op_bal"
    Set rs_50 = New ADODB.Recordset
    rs_50.Open "select name,format(tran_date,'yyyymmdd') AS TDATE,comp_nm,op_bal,sum(bal_1) AS DBBAL,sum(bal_2) AS CRBAL " & _
        "from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "group by name,format(tran_date,'yyyymmdd'),comp_nm,op_bal", gCon, adOpenDynamic, adLockOptimistic
    sVar_20 = 0x4fb0a0
    Call GetPrintSetup()
    mField_78 = 0x4fb0a0
    Do
        If Not rs_50.EOF Then
            sVar_20 = "########0.00"
            Call Proc_00705fd0()
            sVar_28 = "########0.00"
            Call Proc_00705fd0()
            sVar_30 = "########0.00"
            Call Proc_00705fd0()
            sVar_38 = "########0.00"
            Call Proc_00705fd0()
            rs_50.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_01335ba0()
    Dim sVar_2c As String
    Dim vVar_74 As Variant
    sVar_2c = 0x508f6c
    mRs.MoveFirst
    mRs.Find "parent_code = 'A000000000'"
    If mRs.EOF <> -1 Then
        vVar_74 = "A000000000"
        Do
            Do
                If Not mRs.EOF Then
                    If Not (1 <> "A000000000") Then
                        vVar_74 = mRs!compon_code
                        mRs.MoveFirst
                    End If
                End If
            Loop
            mRs.MoveNext
        Loop
    End If
    mRs.MoveNext
    mField_a4 = 2
End Sub

Private Sub DeleteRecord_13374d0()
    Dim rs_ec As ADODB.Recordset
    Dim sVar_5c As String
    Dim vVar_188 As Variant
    Dim vVar_1d8 As Variant
    Dim vVar_1f8 As Variant
    Dim vVar_30 As Variant
    mField_74 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_ec = New ADODB.Recordset
    mField_74 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_ec = New ADODB.Recordset
    mField_74 = "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
        Format(vVar_188, "yyyymmdd") & "' " & "  and companyno = " & vVar_1d8
    Set rs_ec = New ADODB.Recordset
    Call OpenConnection()
    mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_68, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name", gConTarget)
    mField_74 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordsetCon(mField_5c, "select * from trantype " & "order by bt,tran_type", gConTarget)
    mField_74 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "order by name"
    Set rs_ec = New ADODB.Recordset
    Me = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "
    mField_74 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and b.tran_type <> '51' "
    mField_74 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and b.tran_type <> '51' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordsetCon(mField_44, "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and b.tran_type <> '51' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno", gConTarget)
    Do
        Do
            Do
                mField_74 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & "  and vchno = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_1f8 & "'"
                Call OpenRecordsetCon("select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c " & "where a.name = '" & "' " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_318.Text, "yyyymmdd") & "' ", "select * from eff " & "where bt = '" & "' " & _
                    "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & _
                    "  and vchno = '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_1f8 & _
                    "'", gConTarget)
                mField_74 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & "  and tran_type = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                    IIf(0 = vVar_1f8, 1, 0)
                Call OpenRecordsetCon("select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c " & "where a.name = '" & "' " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_318.Text, "yyyymmdd") & "' ", "select * from effline " & "where bt = '" & _
                    "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & _
                    "  and tran_type = '" & "select * from comploc " & _
                    "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & _
                    "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' " & "' " & _
                    "  and line_no = " & IIf(0 = vVar_1f8, 1, 0), gConTarget)
                Do
                    mField_74 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                        ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & "  and tran_type = '" & _
                        "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                        Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                        IIf(0 = vVar_1f8, 1, 0)
                    Call OpenRecordsetCon(mField_64, "select * from effline " & "where bt = '" & "' " & _
                        "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & _
                        "  and tran_type = '" & "select * from comploc " & _
                        "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & _
                        "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' " & "' " & _
                        "  and line_no = " & IIf(0 = vVar_1f8, 1, 0), gConTarget)
                    mField_9c = ""
                    sVar_5c = Trim(0)
                    mField_74 = "bt = '" & "' " & "  and tran_type = '" & "'"
                    mField_8c = rs_ec
                Loop
            Loop
            If IsNull(0) <> 1 Then
                If Not (IsNull(0)) Then
                    mField_9c = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                        Trim(0)), "", "")), "", "")))
                End If
            End If
            mField_74 = "bt = '" & "' " & "  and tran_type = '" & "'"
            If "PA" = "bt = '" & "' " Then
                mField_74 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & _
                    "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & _
                    (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '")) & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & _
                    IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '"), "", "") & Trim(0)), 1, 0)
                Call OpenRecordsetCon(mField_64, "select * from effline " & "where bt = '" & "' " & _
                    "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & _
                    "  and tran_type = '" & (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '")) & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & _
                    IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '"), "", "") & Trim(0)), 1, 0), gConTarget)
            End If
            If IsNull(0) <> 1 Then
                mField_74 = "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & _
                    "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & _
                    (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '")) & "' "
                Call OpenRecordsetCon(mField_6c, "select naration from ptl " & "where bt = '" & "' " & _
                    "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & _
                    "  and acc_code = '" & (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & _
                    IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & _
                    IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & _
                    IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & _
                    Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '")) & "' ", gConTarget)
            End If
            mField_8c = rs_ec
        Loop
    Loop
    Me = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.name = '" & _
        "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "' " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.sys_flag <> 'Y' " & _
        "  and a.op_bal > 0 "
    Set rs_ec = New ADODB.Recordset
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "order by name,format(tran_date,'yyyymmdd'),vchno"
    Set rs_ec = New ADODB.Recordset
    mField_74 = "select distinct op_bal,comp_nm from tmpprn1 " & "where name = '" & "'"
    Set rs_ec = New ADODB.Recordset
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno"
    Set rs_ec = New ADODB.Recordset
End Sub

Private Sub DeleteRecord_1349480()
    Dim rs_108 As ADODB.Recordset
    Dim sVar_6c As String
    Dim vVar_1a4 As Variant
    Dim vVar_1f4 As Variant
    Dim vVar_214 As Variant
    Dim vVar_278 As Variant
    mField_74 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
        Format(vVar_1a4, "yyyymmdd") & "' " & "  and companyno = " & vVar_1f4
    Set rs_108 = New ADODB.Recordset
    Call OpenConnection()
    mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_68, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name", gConTarget)
    mField_74 = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordsetCon(mField_5c, "select * from trantype " & "order by bt,tran_type", gConTarget)
    mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "
    mField_74 = "  and b.tran_type <> '51' "
    mField_74 = "  and b.tran_type <> '51' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"
    Call OpenRecordsetCon(mField_44, "  and b.tran_type <> '51' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no", gConTarget)
    Do
        Do
            Do
                Me = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and vchno = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_214 & "'"
                Call OpenRecordsetCon("select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and vchno = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_214 & _
                    "'", "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and vchno = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_214 & _
                    "'", gConTarget)
                Me = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                    ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and tran_type = '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                    IIf(0 = vVar_214, 1, 0)
                Call OpenRecordsetCon(mField_64, "select * from effline " & "where bt = '" & "' " & _
                    "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & _
                    "  and tran_type = '" & "select * from comploc " & _
                    "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & _
                    "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' " & "' " & _
                    "  and line_no = " & IIf(0 = vVar_214, 1, 0), gConTarget)
                Do
                    mField_74 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                        ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and tran_type = '" & _
                        "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                        Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                        IIf(0 = vVar_214, 1, 0)
                    Call OpenRecordsetCon(mField_64, "select * from effline " & "where bt = '" & "' " & _
                        "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & _
                        "  and tran_type = '" & "select * from comploc " & _
                        "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & _
                        "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' " & "' " & _
                        "  and line_no = " & IIf(0 = vVar_214, 1, 0), gConTarget)
                    mField_9c = ""
                    sVar_6c = Trim(0)
                    mField_74 = "bt = '" & "' " & "  and tran_type = '" & "'"
                    mField_8c = rs_108
                Loop
            Loop
            mField_74 = "bt = '" & Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & _
                "' and " & "id_no = '") & "' " & "  and tran_type = '" & "'"
            mField_8c = rs_108
            Do
                If IsNull(0) <> 1 Then
                    If -1 <> 0 Then
                        If Not (IsNull(0)) Then
                            mField_9c = ctl_370
                        Else
                        End If
                    End If
                End If
                Call Proc_00707580()
                If "PA" = "" = Trim(0) Then
                    mField_74 = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "'" & _
                        Trim(0) & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & _
                        "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & "  and line_no = " & _
                        IIf(0 = "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & _
                        "'" & Trim(0) & "' " & "  and line_no = '", 1, 0)
                    Call OpenRecordsetCon(mField_64, "select * from effline " & "where bt = '" & "' " & _
                        "  and vchno = '" & "'" & Trim(0) & "' " & "  and tran_type = '" & "bt = '" & _
                        "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & _
                        "  and line_no = " & IIf(0 = "bt = '" & "' and " & "tran_type = '" & "' and " & _
                        "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & _
                        "  and line_no = '", 1, 0), gConTarget)
                End If
                If IsNull(0) <> 1 Then
                    mField_74 = "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & _
                        "'" & Trim(0) & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & _
                        "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' "
                    Call OpenRecordsetCon(mField_6c, "select naration from ptl " & "where bt = '" & "' " & _
                        "  and id_no = '" & "'" & Trim(0) & "' " & "  and acc_code = '" & "bt = '" & _
                        "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & _
                        "' ", gConTarget)
                End If
            Loop
            Call Proc_00707660()
        Loop
    Loop
    If -1 = 0 Then
        mField_8c = rs_108
    End If
    Me = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.name = '" & _
        "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "' " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.sys_flag <> 'Y' " & _
        "  and a.op_bal > 0 "
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "order by name,format(tran_date,'yyyymmdd'),vchno"
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select distinct op_bal,comp_nm from tmpprn1 " & "where name = '" & "'"
    Set rs_108 = New ADODB.Recordset
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & _
        "order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno"
    Set rs_108 = New ADODB.Recordset
End Sub

Private Sub QueryData_135ba10()
    Dim rs_e4 As ADODB.Recordset
    Dim sVar_cc As String
    Dim sVar_d0 As String
    Dim sVar_d4 As String
    Dim sVar_d8 As String
    Dim vVar_28c As Variant
    Dim vVar_c8 As Variant
    Dim vVar_cc As Variant
    Dim vVar_d0 As Variant
    mField_74 = "update tmpprn1 " & "set sr_no = 0 " & "where frm_name = 'ACCLDR'"
    mField_74 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_e4 = New ADODB.Recordset
    mField_74 = "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & _
        "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & _
        "order by b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"
    Call OpenRecordset(rs_e4, rs_e4)
    sVar_cc = 0x556760
    Call GetPrintSetup()
    mField_78 = 0x556760
    sVar_cc = 0x4fb0a0
    Call GetPrintSetup()
    mField_78 = 0x4fb0a0
    Do
        mField_8c = ""
        Do
            If 0 > "" Then
                sVar_cc = "#######0.00"
                Call Proc_00705fd0()
            Else
                If 0 < "" Then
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
                    sVar_cc = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_d0 = "'"
                Loop
                If 1 = 0 Then
                    If 1 <> 1 Then
                        mField_7c = ""
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_7c = vVar_28c
                        sVar_cc = "-----------"
                        Call Proc_00705520()
                        mField_7c = vVar_cc
                        mField_7c = ""
                        Call Proc_00705520()
                        mField_7c = "Monthly Total For " & Right(Format(0, "yyyymm"), 2) & 0x4fbdf8 & _
                            Left(Format(0, "yyyymm"), 4)
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_7c = vVar_d0
                        sVar_cc = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_7c = vVar_c8
                    End If
                End If
            Loop
            sVar_cc = "########.00"
            Call Proc_00705fd0()
            sVar_d4 = "########.00"
            Call Proc_00705fd0()
            If 87 <> 1 Then
                mField_82 = lvw_338
                sVar_cc = "########.00"
                Call Proc_00705fd0()
                sVar_d4 = "########.00"
                Call Proc_00705fd0()
                sVar_d8 = "########.00"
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
