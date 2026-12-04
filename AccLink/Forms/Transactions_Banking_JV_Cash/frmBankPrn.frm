VERSION 5.00
Begin VB.Form frmBankPrn
   Caption         =   "frmBankPrn"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_330
   End
   Begin MSComctlLib.ListView lvw_334
   End
   Begin MSFlexGridLib.MSFlexGrid msf_338
   End
   Begin VB.Label lbl_33c
   End
   Begin VB.Label lbl_340
   End
   Begin VB.Label lbl_344
   End
   Begin VB.Label lbl_348
   End
   Begin MSFlexGridLib.MSFlexGrid msf_no_1
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmBankPrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBankPrn (Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 24)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_138 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_200 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_70 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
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

Private Sub DeleteRecord_1006c70()
    Dim sVar_28 As String
    Dim vVar_178 As Variant
    mField_70 = ""
    mField_6e = 1
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_360.Value <> "Y" Then
                mField_70 = "({TmpPrn1.BT}= '" & ctl_360.Value & "' and {TmpPrn1.TRAN_TYPE}= '" & _
                    Format(ctl_360.Value, "O") & "') or "
            End If
        End If
    Loop
    If gVar_18935ac = "" Then
        mField_6e = 1
        Do
            If 2 <= 2 Then
                mField_70 = "({TmpPrn1.BT}= '" & ctl_360.Value & "' and {TmpPrn1.TRAN_TYPE}= '" & _
                    Format(ctl_360.Value, "O") & "') or " & "({TmpPrn1.BT}= '" & ctl_360.Value & _
                    "' and {TmpPrn1.TRAN_TYPE}= '" & Format(ctl_360.Value, "O") & "') or "
            End If
        Loop
    End If
    mField_70 = Left("({TmpPrn1.BT}= '" & ctl_360.Value & "' and {TmpPrn1.TRAN_TYPE}= '" & _
        Format(ctl_360.Value, "O") & "') or " & "({TmpPrn1.BT}= '" & ctl_360.Value & _
        "' and {TmpPrn1.TRAN_TYPE}= '" & Format(ctl_360.Value, "O") & "') or ", Len("({TmpPrn1.BT}= '" & _
        ctl_360.Value & "' and {TmpPrn1.TRAN_TYPE}= '" & Format(ctl_360.Value, "O") & "') or " & _
        "({TmpPrn1.BT}= '" & ctl_360.Value & "' and {TmpPrn1.TRAN_TYPE}= '" & Format(ctl_360.Value, "O") & _
        "') or "))
    gCon.Execute "delete from ldr1"
    Do
        mRs.MoveFirst
        mRs.Find "Name = '" & "'"
        If Not mRs.EOF Then
            mRsCheck.AddNew
            mRsCheck!acc_code = mRs!acc_code
            mRsCheck.Update
        End If
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\BankPrn.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\BankPrn.rpt" & gDbPassword
    CrystalReport1.Value = vVar_178
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport1.Value = "mbaldisp = '" & CStr(mRs.EOF) & "'"
    CrystalReport1.Value = "mgpg = '" & CStr(mRs.EOF) & "'"
    CrystalReport1.Value = "mrundate = '" & CStr(mRs.EOF) & "'"
    CrystalReport1.Value = "mmontot = '" & CStr(mRs.EOF) & "'"
    CrystalReport1.Value = "mvchdisp = " & CStr(mRs.EOF)
    CrystalReport1.Value = "mDaytot = '" & CStr(mRs.EOF) & "'"
    sVar_28 = 0x50b50c
    Call Proc_007171b0()
    CrystalReport1.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub AddRecord_1009540()
    Dim rs_2c As ADODB.Recordset
    Call Proc_00703b80()
    mField_58 = "select * from Control " & "where prog_name = 'LDRPRN'"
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
            mField_68 = 65535
        Else
            mField_4c!no_1 = 1
            mField_4c.Update
        End If
    End If
    mField_58 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & _
        "order by name")
    mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
    mField_58 = "Select * from trantype " & "order by bt,name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from trantype " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_360.WindowTitle = 1
    ctl_360.Value = "ALL BOOK"
    ctl_360.WindowTitle = 1
    mField_6c = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_360.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_360.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_360.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_360.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_360.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_360.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_360.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_360.Value = "CASH/BANK"
            End If
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = rs_2c!bt
            ctl_360.Value = ("     " + rs_2c!Name)
        Else
            ctl_360.WindowTitle = ctl_360.Value
            ctl_360.Value = rs_2c!bt
            ctl_360.Value = ("     " + rs_2c!Name)
        End If
        ctl_360.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_6c = rs_2c
    Loop
    ctl_360.Value = 0
    ctl_360.Value = 3525
    ctl_360.Value = 0
End Sub

Private Sub SaveRecord_100c4c0(ByRef pArg1 As Variant)
    If mField_68 = 0 Then
        mField_4c!no_1 = 0
        mField_4c.Update
    End If
End Sub

Private Sub DeleteRecord_100d960()
    Dim rs_f4 As ADODB.Recordset
    Dim sVar_d0 As String
    Dim sVar_d4 As String
    Dim vVar_26c As Variant
    Dim vVar_278 As Variant
    Dim vVar_50 As Variant
    Dim vVar_b0 As Variant
    Dim vVar_d0 As Variant
    Dim vVar_d4 As Variant
    Dim vVar_d8 As Variant
    mField_58 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_f4 = New ADODB.Recordset
    mField_58 = "select * from effline " & "order by bt,tran_type,vchno"
    Call OpenRecordset(0, "select * from effline " & "order by bt,tran_type,vchno")
    mField_58 = "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    mField_58 = "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  AND (" & _
        gVar_18935ac & ") " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  AND (" & _
        gVar_18935ac & ") " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    sVar_d0 = 0x50b50c
    Call GetPrintSetup()
    mField_5c = 0x50b50c
    Do
        Do
            mField_60 = ctl_308.Text & " " & "yyyymmdd" & " " & _
                "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & _
                "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
                "  AND (" & " " & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
                "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
                "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
                "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
                "  AND (" & gVar_18935ac & ") " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & _
                "'"
            mField_60 = ""
            sVar_d0 = "Op. Balance"
            Call Proc_00705520()
            mField_60 = vVar_d0
            sVar_d0 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = vVar_d4
            sVar_d0 = vVar_d8
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = vVar_278
            Do
                Do
                    mField_60 = Format(0, "dd/mm/yy")
                    Call Proc_00705520()
                    mField_60 = 0
                    Call Proc_00705520()
                    mField_60 = 0
                    If Date <> "" Then
                        Call Proc_00705520()
                        mField_60 = vVar_d0
                        Call Proc_00705520()
                        mField_60 = vVar_d0
                    End If
                    Call Proc_00705520()
                    mField_60 = vVar_26c
                    If "C" = Left("dd/mm/yy", 30) Then
                        sVar_d0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_d4
                    Else
                        sVar_d0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_d4
                    End If
                    If 86 <> 1 Then
                        sVar_d0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_d4
                        sVar_d0 = "C"
                        Call Proc_00705520()
                        mField_60 = vVar_26c
                        sVar_d0 = "D"
                        Call Proc_00705520()
                        mField_60 = vVar_d0
                        If 110 <> 0 Then
                            sVar_d0 = "########.00"
                            Call Proc_00705fd0()
                            Call Proc_00705520()
                            mField_60 = vVar_278
                            sVar_d0 = "C"
                            Call Proc_00705520()
                            mField_60 = vVar_d0
                            sVar_d0 = "D"
                            Call Proc_00705520()
                            mField_60 = "D"
                        Else
                            If Format(0, "yyyymmdd") <> Format(0, "yyyymmdd") Then
                                sVar_d0 = "########.00"
                                Call Proc_00705fd0()
                                Call Proc_00705520()
                                mField_60 = Me
                                sVar_d0 = "C"
                                Call Proc_00705520()
                                mField_60 = vVar_26c
                                sVar_d0 = "D"
                                Call Proc_00705520()
                                mField_60 = vVar_d0
                            End If
                        End If
                    End If
                    Do
                        mField_60 = ""
                        Call Proc_00705520()
                        mField_60 = vVar_26c
                    Loop
                Loop
                If Me > 1 Then
                    If 43 <> 1 Then
                        Me = ""
                        sVar_d0 = "-----------"
                        Call Proc_00705520()
                        Me = vVar_d0
                        sVar_d0 = "-----------"
                        Call Proc_00705520()
                        Me = "-----------"
                        Me = ""
                        Call Proc_00705520()
                        Me = vVar_d8
                        sVar_d0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        Me = vVar_b0
                        sVar_d0 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        Me = vVar_26c
                    End If
                End If
            Loop
            If 0 > (0 + 1) Then
                mField_60 = ""
                sVar_d0 = "-----------"
                Call Proc_00705520()
                mField_60 = vVar_26c
                sVar_d0 = "-----------"
                Call Proc_00705520()
                mField_60 = vVar_d0
                mField_60 = ""
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_26c
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_d4
                mField_60 = ""
                sVar_d0 = "==========="
                Call Proc_00705520()
                mField_60 = vVar_26c
                mField_60 = "Clossing Bal. Of " & ctl_308.Text
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
                sVar_d4 = vVar_d0
                Call Proc_00705520()
                mField_60 = vVar_d0
                mField_60 = "Clossing Bal. Of " & ctl_308.Text
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_26c
            End If
            mField_66 = Me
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
                "' and " & "tran_type = '" & Format(0, "yyyymm") = vVar_50 & "bt = '" & Date & "' and " & _
                "tran_type = '" & Format(0, "yyyymm") = vVar_50 & "' and " & "id_no = '" & " " & "bt = '" & _
                Date & "' and " & "tran_type = '" & Format(0, "yyyymm") = vVar_50 & "' and " & "id_no = '" & _
                ((Format(0, "yyyymm") = vVar_50 And 0 = "yyyymmdd") And 0) & "'" & "'"
            sVar_d0 = "Op. Balance"
            Call Proc_00705520()
            Me = Me
            If "C" = Right("", 2) Then
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
            Else
                sVar_d0 = "########.00"
                Call Proc_00705fd0()
            End If
            Call Proc_00705520()
            Me = vVar_d4
        End If
    Loop
End Sub

Private Sub DeleteRecord_1016ff0()
    Dim rs_bc As ADODB.Recordset
    mField_58 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_bc = New ADODB.Recordset
    mField_58 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    mField_58 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "
    Call OpenRecordset(mRsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
End Sub

Private Sub DeleteRecord_101cdd0()
    Dim rs_d4 As ADODB.Recordset
    Dim vVar_198 As Variant
    Dim vVar_1d8 As Variant
    mField_58 = "select * from effline " & "order by bt,tran_type,vchno"
    Call OpenRecordset(0, "select * from effline " & "order by bt,tran_type,vchno")
    mField_58 = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_d4 = New ADODB.Recordset
    mField_58 = "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code and (" & _
        gVar_18935ac & ") " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code and (" & _
        gVar_18935ac & ") " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Do
        Do
            mField_58 = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & _
                "' " & "  and vchno = '" & vVar_198 & "' " & "  and acc_code2 = '" & vVar_1d8 & "'"
            Call OpenRecordset(0, "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                "yyyymmdd" & "' " & "  and vchno = '" & vVar_198 & "' " & "  and acc_code2 = '" & vVar_1d8 & _
                "'")
        Loop
        mField_58 = rs_d4 & mField_48 & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & _
            IIf("" <> Trim(""), "", "") & "select * from eff " & "where bt = '" & "' " & _
            "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and acc_code2 = '" & _
            "bt = '" & "' and " & "tran_type = '" & "BT = '" & "' and TRAN_TYPE = '" & "" <> Trim("") & _
            "' and " & "id_no = '" & "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and line_no = '" & "select * from eff " & _
            "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_198 & _
            "' " & "  and acc_code2 = '" & "'"
        Call OpenRecordset(mField_48, rs_d4 & mField_48 & "' " & "  and tran_type = '" & "' " & _
            "  and vchno = '" & IIf("" <> Trim(""), "", "") & "select * from eff " & "where bt = '" & "' " & _
            "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and acc_code2 = '" & _
            "bt = '" & "' and " & "tran_type = '" & "BT = '" & "' and TRAN_TYPE = '" & "" <> Trim("") & _
            "' and " & "id_no = '" & "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
            "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and line_no = '" & "select * from eff " & _
            "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_198 & _
            "' " & "  and acc_code2 = '" & "'")
    Loop
    mField_58 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff)  " & "  and a.op_bal > 0 "
    Call OpenRecordset(mRsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff)  " & "  and a.op_bal > 0 ")
End Sub

Private Sub QueryData_102a960()
    Dim vVar_18 As Variant
    Dim vVar_1c As Variant
    mField_58 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and acc_type = '04' " & "  and sys_flag <> 'Y' " & "order by name"
    mField_58 = vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & _
        "order by name"
    Call OpenRecordset(mRs, vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & _
        "  and sys_flag <> 'Y' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
End Sub
