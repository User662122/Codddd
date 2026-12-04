VERSION 5.00
Begin VB.Form frmBankRecPay
   Caption         =   "frmBankRecPay"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_330
   End
   Begin MSFlexGridLib.MSFlexGrid msf_no_1
   End
   Begin VB.Label lbl_338
   End
   Begin VB.Label lbl_33c
   End
   Begin VB.Label lbl_340
   End
   Begin VB.Label lbl_344
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmBankRecPay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBankRecPay (Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 22)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_138 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_200 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_8d75e0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_50 As Variant
    Dim vVar_f4 As Variant
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete from ldr1"
        Do
            mRs.MoveFirst
            mRs.Find 0
            If Not mRs.EOF Then
                mRsCheck.AddNew
                mRsCheck!acc_code = mRs!acc_code
                mRsCheck.Update
            End If
        Loop
        MsgBox "No Data Selected For Report", 64, "Message"
        If pArg1 = 2 Then
        Else
            CrystalReport1.DataFiles(0) = CrystalReport1
            CrystalReport1.ReportFileName = App.Path
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App.Path & gDbPassword
            CrystalReport1.Value = vVar_f4
            CrystalReport1.Value = vVar_50
            CrystalReport1.Value = gCompAdr2
            CrystalReport1.Value = gCompCity
            CrystalReport1.Value = CStr(mRs.EOF)
            CrystalReport1.Value = "mrecpay = '" & IIf("Receipt", "Receipt", "Payment") & "'"
            sVar_28 = 0x50b50c
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub AddRecord_8d8f30()
    Call Proc_00703b80()
    mField_54 = "select * from Control " & "where prog_name = 'LDRPRN'"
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
            mField_64 = 65535
        Else
            mField_4c!no_1 = 1
            mField_4c.Update
        End If
    End If
    mField_54 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mField_54 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & _
        "order by name")
    mField_54 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03' " & _
        "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
    mField_68 = "RE"
End Sub

Private Sub SaveRecord_8d9b10(ByRef pArg1 As Variant)
    If mField_64 = 0 Then
        mField_4c!no_1 = 0
        mField_4c.Update
    End If
End Sub

Private Sub DeleteRecord_8dafb0()
    Dim rs_ec As ADODB.Recordset
    Dim sVar_c8 As String
    Dim sVar_cc As String
    Dim vVar_1b0 As Variant
    Dim vVar_264 As Variant
    Dim vVar_270 As Variant
    Dim vVar_4c As Variant
    Dim vVar_ac As Variant
    Dim vVar_c8 As Variant
    Dim vVar_cc As Variant
    Dim vVar_d0 As Variant
    mField_54 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_54 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_ec = New ADODB.Recordset
    mField_54 = "select * from effline " & "order by bt,tran_type,vchno"
    Call OpenRecordset(0, "select * from effline " & "order by bt,tran_type,vchno")
    mField_54 = "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    sVar_c8 = 0x50b50c
    Call GetPrintSetup()
    mField_58 = 0x50b50c
    Do
        Do
            mField_5c = ctl_35c.Text & " " & "yyyymmdd" & " " & _
                "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & _
                "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
                "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & " " & vVar_1b0 & "'"
            sVar_c8 = "Op. Balance"
            Call Proc_00705520()
            mField_5c = vVar_c8
            sVar_c8 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_5c = vVar_cc
            sVar_c8 = vVar_d0
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_5c = vVar_270
            Do
                Do
                    mField_5c = Format(0, "dd/mm/yy")
                    Call Proc_00705520()
                    mField_5c = 0
                    Call Proc_00705520()
                    mField_5c = 0
                    If Date <> "" Then
                        Call Proc_00705520()
                        mField_5c = vVar_264
                        Call Proc_00705520()
                        mField_5c = vVar_c8
                    End If
                    If 34 <> 1 Then
                        Call Proc_00705520()
                        mField_5c = vVar_264
                    Else
                        Call Proc_00705520()
                        mField_5c = Left(Left("dd/mm/yy" & "acc_code = '" & "dd/mm/yy" & "'", 30), 30)
                    End If
                    If "C" = Left(Left("dd/mm/yy" & "acc_code = '" & "dd/mm/yy" & "'", 30), 30) Then
                        sVar_c8 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_5c = vVar_cc
                    Else
                        sVar_c8 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        -2896 = vVar_cc
                    End If
                    If 86 <> 1 Then
                        sVar_c8 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_5c = vVar_264
                        sVar_c8 = "C"
                        Call Proc_00705520()
                        mField_5c = "C"
                        Do
                            Do
                                Call Proc_00705520()
                            Loop
                        Loop
                        Do
                            mField_5c = ""
                            Call Proc_00705520()
                            mField_5c = vVar_264
                        Loop
                    End If
                Loop
                If mField_44 > 1 Then
                    mField_5c = ""
                    sVar_c8 = "-----------"
                    Call Proc_00705520()
                    mField_5c = vVar_c8
                    sVar_c8 = "-----------"
                    Call Proc_00705520()
                    mField_5c = "-----------"
                    mField_5c = ""
                    Call Proc_00705520()
                    mField_5c = vVar_d0
                    sVar_c8 = "########.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_5c = vVar_ac
                    sVar_c8 = "########.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_5c = vVar_264
                End If
            Loop
            If 0 > (0 + 1) Then
                mField_5c = ""
                sVar_c8 = "-----------"
                Call Proc_00705520()
                mField_5c = vVar_264
                sVar_c8 = "-----------"
                Call Proc_00705520()
                mField_5c = vVar_c8
                mField_5c = ""
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_5c = vVar_264
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_5c = vVar_cc
                mField_5c = ""
                sVar_c8 = "==========="
                Call Proc_00705520()
                mField_5c = vVar_264
                mField_5c = "Clossing Bal. Of " & ctl_35c.Text
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
                sVar_cc = vVar_c8
                Call Proc_00705520()
                mField_5c = vVar_c8
                mField_5c = "Clossing Bal. Of " & ctl_35c.Text
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_5c = vVar_264
            End If
            mField_62 = Me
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
            Me = Right("", 2) & " " & "Monthly Total For " & Right("", 2) & 0x4fbdf8 & " " & "bt = '" & Date & _
                "' and " & "tran_type = '" & Format(0, "yyyymm") = vVar_4c & "bt = '" & Date & "' and " & _
                "tran_type = '" & Format(0, "yyyymm") = vVar_4c & "' and " & "id_no = '" & " " & "bt = '" & _
                Date & "' and " & "tran_type = '" & Format(0, "yyyymm") = vVar_4c & "' and " & "id_no = '" & _
                ((Format(0, "yyyymm") = vVar_4c And 0 = "yyyymmdd") And 0) & "'" & "'"
            sVar_c8 = "Op. Balance"
            Call Proc_00705520()
            Me = Me
            If "C" = Right("", 2) Then
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
            Else
                sVar_c8 = "########.00"
                Call Proc_00705fd0()
            End If
            Call Proc_00705520()
            Me = vVar_cc
        End If
    Loop
End Sub

Private Sub DeleteRecord_8e3b10()
    Dim rs_c4 As ADODB.Recordset
    mField_54 = "select * from effline " & "order by bt,tran_type,vchno"
    Call OpenRecordset(mField_44, "select * from effline " & "order by bt,tran_type,vchno")
    mField_54 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_54 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_c4 = New ADODB.Recordset
    mField_54 = "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & mField_68 & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & mField_68 & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Do
        mField_54 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and vchno = '" & "yyyymmdd" & "' " & "  and acc_code2 = '" & _
            "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
            "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
            "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
            "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & "'"
        Call OpenRecordset(mField_48, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            "yyyymmdd" & "' " & "  and vchno = '" & "yyyymmdd" & "' " & "  and acc_code2 = '" & _
            "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
            "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
            "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
            "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
            "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
            "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & "'")
    Loop
End Sub

Private Sub QueryData_8ecca0()
    Dim vVar_18 As Variant
    Dim vVar_1c As Variant
    mField_54 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and acc_type = '04' " & "  and sys_flag <> 'Y' " & "order by name"
    mField_54 = vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & _
        "order by name"
    Call OpenRecordset(mRs, vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & _
        "  and sys_flag <> 'Y' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
End Sub
