VERSION 5.00
Begin VB.Form frmPlrAndTread_T
   Caption         =   "frmPlrAndTread_T"
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_NAME_1
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_amount_22
   End
End
Attribute VB_Name = "frmPlrAndTread_T"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlrAndTread_T (Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 20)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5a As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_1070320(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    If pArg1 = 3 Then
    Else
        mField_a8 = 65535
        mRsCheck.Close
        mField_4c = "select * from tmpbls"
        Call OpenRecordset(mRsCheck, "select * from tmpbls")
        mRsCheck.Requery
        mRsCheck.Close
        CrystalReport1.DataFiles(0) = gDataPath
        CrystalReport1.ReportFileName = App.Path
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App.Path & gDbPassword
        CrystalReport1.Value = vVar_50
        CrystalReport1.Value = gCompAdr2
        CrystalReport1.Value = gCompCity
        CrystalReport1.Value = "mdispflag = " & IIf(2, 0, 1)
        CrystalReport1.Value = vVar_44
        sVar_28 = 0x50833c
        Call Proc_007171b0()
        CrystalReport1.Action = 1
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_1072020()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_4c = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
        "order by parent_code,compon_code")
    sVar_1c = 0
    sVar_18 = "'3','4'"
    Call RebuildAccountHierarchy()
    mField_a8 = 65535
    mField_4c = ""
    mField_4c = "  Witout Op. Bal."
End Sub

Private Sub QueryData_1072690()
    Dim sVar_28 As String
    Dim sVar_30 As String
    Dim vVar_28 As Variant
    sVar_28 = 0x53e154
    Call GetPrintSetup()
    mSql = vVar_28
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    Do
        If 0x4f7108 = 0 Then
            sVar_28 = 0x5146cc
            Call Proc_00705520()
            sVar_28 = "=========="
            Call Proc_00705520()
        Else
            If "TOTAL" = UCase(0) Then
                Call Proc_00705520()
            End If
            If 0x4f2078 <> 0 Then
                sVar_28 = "######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
            End If
            sVar_28 = 0x5146cc
            Call Proc_00705520()
            If "TOTAL" = UCase(0) Then
                sVar_28 = "######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
            End If
        End If
        sVar_28 = 0x5146cc
        Call Proc_00705520()
        If 0x4f7108 = 0 Then
            sVar_28 = 0x5146cc
            Call Proc_00705520()
            sVar_28 = "=========="
            Call Proc_00705520()
        Else
            If "TOTAL" = UCase(0) Then
                Call Proc_00705520()
            Else
            End If
            If 0x4f2078 <> 0 Then
                sVar_28 = "######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
            End If
            sVar_28 = 0x5146cc
            Call Proc_00705520()
            If "TOTAL" = UCase(0) Then
                sVar_28 = "######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
            Else
            End If
        End If
    Loop
    sVar_28 = "######0.00"
    Call Proc_00705fd0()
    sVar_30 = "######0.00"
    Call Proc_00705fd0()
    Do
        If 123 = 0 Then
            If 0x4f7108 = 0x506840 Then
                sVar_28 = 0x5146cc
                Call Proc_00705520()
                sVar_28 = "=========="
                Call Proc_00705520()
            Else
                If "TOTAL" = UCase(0) Then
                    Call Proc_00705520()
                Else
                End If
                If 0x4f2078 <> 0x506840 Then
                    sVar_28 = "######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                End If
                sVar_28 = 0x5146cc
                Call Proc_00705520()
                If "TOTAL" = UCase(0) Then
                    sVar_28 = "######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                Else
                End If
            End If
            sVar_28 = 0x5146cc
            Call Proc_00705520()
            If 0x4f7108 = 0x506840 Then
                sVar_28 = 0x5146cc
                Call Proc_00705520()
                sVar_28 = "=========="
                Call Proc_00705520()
            Else
                If "TOTAL" = UCase(0) Then
                    Call Proc_00705520()
                Else
                End If
                If 0x4f2078 <> 0x506840 Then
                    sVar_28 = "######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                End If
                sVar_28 = 0x5146cc
                Call Proc_00705520()
                If "TOTAL" = UCase(0) Then
                    sVar_28 = "######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                Else
                End If
            End If
        End If
    Loop
    sVar_28 = "######0.00"
    Call Proc_00705fd0()
    sVar_30 = "######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub AddRecord_1076330()
    Dim sVar_14 As String
    If Date = ctl_2fc.Text Then
        mField_4c = "select * from accmst order by acc_code"
    Else
        mField_4c = "select * from tmpmst order by acc_code"
    End If
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select * from accbom " & "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
    mField_4c = "delete * from tmpbls "
    gCon.Execute "delete * from tmpbls "
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_5c = "A000000003"
    mField_88 = 1
    mRsCheck.Requery
    sVar_14 = mField_8c
    mField_5c = "A000000004"
    mField_88 = 2
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 0
    mRsCheck!grp_name_1 = mField_8c
    mRsCheck!NAME_1 = Date & "GROSS PROFIT"
    mRsCheck!amount_11 = mField_a0
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck.AddNew
    mRsCheck!grp_no_2 = 1
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck!name_2 = Date & "GROSS LOSS"
    mRsCheck!amount_2 = mField_a0
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_no_1 = 99
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_name_1 = mField_8c
    mRsCheck.Update
    mField_80 = mField_80
    mRsCheck.AddNew
    mRsCheck!grp_no_2 = 0
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck!name_2 = Date & "NET PROFIT"
    mRsCheck!amount_22 = mField_80
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_no_1 = 99
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_name_1 = mField_8c
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 1
    mRsCheck!grp_name_1 = mField_8c
    mRsCheck!NAME_1 = Date & "NET LOSS"
    mRsCheck!amount_11 = mField_80
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck.Update
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 3
    mRsCheck!grp_name_1 = "Total"
    mRsCheck!NAME_1 = "Total"
    mRsCheck!amount_1 = mField_80
    mRsCheck!amount_1 = mField_a0
    mRsCheck!amount_11 = mField_a0
    mRsCheck!grp_no_2 = 3
    mRsCheck!grp_name_2 = "Total"
    mRsCheck!name_2 = "Total"
    mRsCheck!amount_2 = mField_a0
    mRsCheck!amount_2 = mField_80
    mRsCheck!amount_22 = mField_80
    mRsCheck.Update
End Sub

Private Sub AddRecord_1078980()
    Dim sVar_40 As String
    mField_c4 = 65535
    mField_4c = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' " & _
        "                         or grp_flag = 'Y') " & "  and a.compon_code = b.acc_code " & _
        "order by a.parent_code,iif(b.lvl> 2,b.name,b.bls_code),a.compon_code"
    mField_4c = "select a.*,b.name,b.grp_flag from accbom a,accmst b " & _
        "where a.compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' " & _
        "                         or grp_flag = 'Y') " & "  and a.compon_code = b.acc_code " & _
        "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name,b.grp_flag from accbom a,accmst b " & _
        "where a.compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' " & _
        "                         or grp_flag = 'Y') " & "  and a.compon_code = b.acc_code " & _
        "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code")
    mField_4c = "delete * from tmpbls "
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_5c = "A000000003"
    mField_88 = 1
    sVar_40 = mField_8c
    mField_5c = "A000000004"
    mField_88 = 2
    mField_ac = mField_ac
    mField_b0 = mField_b0
    mField_b4 = mField_b4
    mField_b8 = mField_b8
    mField_bc = mField_ac
    mField_b4 = mField_ac
    mField_c0 = mField_b0
    mField_b8 = mField_b0
    mField_bc = mField_ac
    mField_ac = mField_ac
    mField_c0 = mField_b0
    mField_b0 = mField_b0
    mRsCheck!NAME_1 = (mField_b4 + "") & "GROSS PROFIT B/D"
    mRsCheck!amount_11 = mField_ac
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck!NAME_1 = (mField_b4 + "") & "GROSS LOSS B/D"
    mRsCheck!amount_1 = mField_ac
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck.Update
    mField_4c = "update tmpbls set grp_no_1 = 0 where grp_no_1 = 99"
    gCon.Execute "update tmpbls set grp_no_1 = 0 where grp_no_1 = 99"
    mField_4c = "update tmpbls set grp_no_2 = 0 where grp_no_2 = 99"
    gCon.Execute "update tmpbls set grp_no_2 = 0 where grp_no_2 = 99"
    mField_4c = "select * from accbom " & "where compon_code not in (select acc_code from accmst " & _
        "                      where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') " & _
        "order by parent_code,compon_code"
    mField_4c = "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and compon_code not in (select acc_code from accmst " & _
        "                      where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') " & _
        "order by a.parent_code, trim(b.bls_code & ''),b.name,a.compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and compon_code not in (select acc_code from accmst " & _
        "                      where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') " & _
        "order by a.parent_code, trim(b.bls_code & ''),b.name,a.compon_code")
    mField_4c = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_5c = "A000000003"
    mField_88 = 1
    mRsCheck.Requery
    sVar_40 = mField_8c
    mField_5c = "A000000004"
    mField_88 = 2
    mField_ac = mField_ac
    mField_b0 = mField_b0
    mField_b4 = mField_ac
    mField_b8 = mField_b0
    mField_80 = mField_80
    mRsCheck!name_2 = (0 + "") & "NET PROFIT"
    mRsCheck!amount_22 = mField_80
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_no_1 = 99
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_name_1 = mField_8c
    mRsCheck!NAME_1 = (0 + "") & "NET LOSS"
    mRsCheck!amount_11 = mField_80
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_8c
    mRsCheck.Update
    mField_bc = mField_ac
    mField_b4 = mField_ac
    mField_c0 = mField_b0
    mField_b8 = mField_b0
    mField_bc = mField_ac
    mField_ac = mField_ac
    mField_c0 = mField_b0
    mField_b0 = mField_b0
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 3
    mRsCheck!grp_name_1 = "Total"
    mRsCheck!NAME_1 = "Total"
    mRsCheck!amount_1 = mField_80
    mRsCheck!amount_11 = mField_80
    mRsCheck!grp_no_2 = 3
    mRsCheck!grp_name_2 = "Total"
    mRsCheck!name_2 = "Total"
    mRsCheck!amount_2 = mField_80
    mRsCheck!amount_22 = mField_80
    mRsCheck.Update
End Sub

Private Sub DeleteRecord_1087020()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_218 As Variant
    mField_4c = "delete from tmpmst"
    mField_4c = "insert into tmpmst select * from accmst "
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_218 & lvw_30c
    mField_4c = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mField_4c = "Select * from tmpmst " & "order by acc_code"
    Set rs_48 = New ADODB.Recordset
    Do
        If 0 <> "" Then
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        End If
    Loop
    mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_300.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"
    mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_300.Value, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_300.Value, "yyyymmdd") & "' " & "order by acc_code")
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    Do
        Call Proc_00707580()
        Call Proc_00707660()
    Loop
    If Not ("A000000000" = ctl_300.Value) Then
        If mField_a8 <> 0 Then
            mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07')) " & _
                "  and tran_type <> '51' " & "order by acc_code"
        Else
            mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"
            If mField_a8 <> 0 Then
                mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                    Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & _
                    "order by acc_code"
            Else
                mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                    Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code"
            End If
        End If
        Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code")
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
        If Not ("A000000000" = ctl_300.Value) Then
            Call Proc_00707580()
            Call Proc_00707660()
        End If
    End If
End Sub

Private Sub QueryData_108f3b0()
    mField_4c = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & _
        "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07') " & _
        "order by parent_code,compon_code")
    mField_4c = "delete * from tmpplr     "
    gCon.Execute "delete * from tmpplr     "
    mField_4c = "select * from tmpplr"
    Call OpenRecordset(mField_48, "select * from tmpplr")
    mField_5c = "A000000003"
    mField_88 = 1
    mField_5c = "A000000004"
    mField_88 = 2
    mField_78 = mField_98
    mField_80 = mField_98
    mField_a0 = mField_98
End Sub

Private Sub DeleteRecord_108f670()
    Dim rs_4c As ADODB.Recordset
    Dim vVar_1fc As Variant
    mField_4c = "delete from tmpmst"
    mField_4c = "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & _
        "   or acc_code = final_grp "
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_1fc & lvw_30c
    mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code")
    mField_4c = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07') " & _
        "order by compon_code,parent_code"
    Set rs_4c = New ADODB.Recordset
    mField_4c = "Select * from tmpmst " & "order by acc_code"
    Set rs_4c = New ADODB.Recordset
    Do
        Do
            If 0 <> ctl_300.Text Then
                Do
                    Call Proc_00707580()
                    Call Proc_00707660()
                Loop
            End If
        Loop
    Loop
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    If Not ("A000000000" = 8) Then
        Call Proc_00707580()
        Call Proc_00707660()
    End If
End Sub

Private Sub DeleteRecord_1095510()
    Dim rs_50 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_220 As Variant
    Dim vVar_40 As Variant
    Dim vVar_44 As Variant
    mField_4c = "delete from tmpmst"
    mField_4c = "where acc_type = '06' or acc_type = '07' " & _
        "where (acc_type <> '06' and acc_type <> '07') " & "   or acc_code = final_grp " & _
        "   or grp_flag = 'Y'"
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_220 & lvw_30c
    If mField_c4 <> 0 Then
        mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
            "                   where acc_type = '06' or acc_type = '07' " & _
            "                         or grp_flag = 'Y') " & "order by acc_code"
    Else
        mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
            "                   where (acc_type <> '06' and acc_type <> '07') " & _
            "                      or grp_flag = 'Y') " & "order by acc_code"
    End If
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where (acc_type <> '06' and acc_type <> '07') " & _
        "                      or grp_flag = 'Y') " & "order by acc_code")
    If mField_c4 <> 0 Then
        mField_4c = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
            "                      where acc_type = '06' or acc_type = '07' " & _
            "                         or grp_flag = 'Y') " & "order by compon_code,parent_code"
    Else
        mField_4c = vVar_44 & vVar_40 & _
            "                      where (acc_type <> '06' and acc_type <> '07') " & _
            "                         or grp_flag = 'Y') " & "order by compon_code,parent_code"
    End If
    Set rs_50 = New ADODB.Recordset
    mField_4c = "Select * from tmpmst " & "order by acc_code"
    Set rs_50 = New ADODB.Recordset
    Do
        Do
            If 0 <> ctl_300.Value Then
                Do
                    Call Proc_00707580()
                    Call Proc_00707660()
                Loop
            End If
        Loop
    Loop
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    If Not ("A000000000" = 8) Then
        Call Proc_00707580()
        Call Proc_00707660()
    End If
    sSqlQuery = "insert into tmpmst select * from accmst "
End Sub
