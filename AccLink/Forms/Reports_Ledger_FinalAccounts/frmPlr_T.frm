VERSION 5.00
Begin VB.Form frmPlr_T
   Caption         =   "frmPlr_T"
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin VB.TextBox txt_amount_22
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_name_2
   End
End
Attribute VB_Name = "frmPlr_T"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlr_T (Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 21)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_5e As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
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
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_1036180(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    If pArg1 = 3 Then
    Else
        mField_ac = 65535
        mRsCheck.Close
        If pArg1 = 2 Then
        Else
            mSql = "select * from tmpbls"
            Call OpenRecordset(mRsCheck, "select * from tmpbls")
            mRsCheck.Requery
            mRsCheck.Close
            CrystalReport1.DataFiles(0) = CrystalReport1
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
    End If
End Sub

Private Sub QueryData_1037eb0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mSql = "select * from control " & "where prog_name = 'ONHAND'"
    Call OpenRecordset(mField_4c, "select * from control " & "where prog_name = 'ONHAND'")
    If mField_4c.RecordCount <= 0 Then
    Else
        mSql = "select * from accmst " & "where acc_code = '" & mField_4c!Series & _
            Format(mField_4c!no_1, "000000000") & "'"
        Call OpenRecordset(mRs, "select * from accmst " & "where acc_code = '" & mField_4c!Series & _
            Format(mField_4c!no_1, "000000000") & "'")
        If mRs.RecordCount <= 0 Then
            MsgBox "ON HAND STOCK Not Define in Sys. SetUP", 64, "Message"
        Else
            mField_b0 = mRs!Name
            mSql = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
                "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
                "order by parent_code,compon_code"
            Call OpenRecordset(mRsAux, "select a.*,b.name from accbom a,accmst b " & _
                "where a.compon_code = b.acc_code " & _
                "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
                "order by parent_code,compon_code")
            sVar_1c = 0
            sVar_18 = "'3','4'"
            Call RebuildAccountHierarchy()
            mSql = "  Witout Op. Bal."
        End If
    End If
End Sub

Private Sub QueryData_1038a80()
    Dim sVar_24 As String
    Dim vVar_20 As Variant
    Dim vVar_24 As Variant
    Dim vVar_28 As Variant
    Dim vVar_c0 As Variant
    sVar_24 = 0x5084a0
    Call GetPrintSetup()
    mField_54 = vVar_24
    mSql = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    Do
        If 3 <> mRsCheck!grp_no_1 Then
            mField_58 = IIf("", "", mRsCheck!NAME_1)
            sVar_24 = "#########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_58 = vVar_28
            Call Proc_00705520()
            mField_58 = vVar_c0
            sVar_24 = "#########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_58 = vVar_28
        Else
            If 3 <> mRsCheck!amount_2!grp_no_1 Then
                mField_58 = IIf("", "", mRsCheck!name_2)
                sVar_24 = "#########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_58 = vVar_28
                Call Proc_00705520()
                mField_58 = vVar_c0
                sVar_24 = "#########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_58 = vVar_28
            Else
            End If
        End If
        mRsCheck.MoveNext
    Loop
    mField_58 = "      T O T A L  "
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_58 = vVar_28
    sVar_24 = "      T O T A L  "
    Call Proc_00705520()
    mField_58 = vVar_c0
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_58 = vVar_20
End Sub

Private Sub AddRecord_103aab0()
    Dim sVar_44 As String
    If Date = ctl_2fc.Text Then
        mSql = "select * from accmst order by acc_code"
    Else
        mSql = "select * from tmpmst order by acc_code"
    End If
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mSql = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,iif(lvl> 2,b.name,bls_code),compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "order by parent_code,iif(lvl> 2,b.name,bls_code),compon_code")
    mSql = "delete * from tmpbls "
    gCon.Execute "delete * from tmpbls "
    mSql = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_60 = "A000000003"
    mField_8c = 1
    sVar_44 = mField_90
    mField_60 = "A000000004"
    mField_8c = 2
    mField_b4 = mField_b4
    mField_b8 = mField_b8
    mField_bc = mField_bc
    mField_c0 = mField_c0
    mField_84 = mField_84
    mRsCheck!name_2 = (0 + " ") & "Net Profit"
    mRsCheck!amount_22 = mField_84
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_no_1 = 99
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_name_1 = mField_90
    mRsCheck!NAME_1 = (0 + " ") & "Net LOSS"
    mRsCheck!amount_11 = mField_84
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_2 = "2"
    mRsCheck!grp_name_2 = mField_90
    mRsCheck.Update
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 3
    mRsCheck!grp_name_1 = "Total"
    mRsCheck!NAME_1 = "Total"
    mRsCheck!amount_1 = mField_84
    mRsCheck!amount_11 = mField_84
    mRsCheck!grp_no_2 = 3
    mRsCheck!grp_name_2 = "Total"
    mRsCheck!name_2 = "Total"
    mRsCheck!amount_2 = mField_84
    mRsCheck!amount_22 = mField_84
    mRsCheck.Update
    mSql = "select * from tmpbls " & "where trim(name_1) = '" & mField_b0 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_b0 & "'")
    If Not (mRsCheck.RecordCount) Then
        mRsCheck!amount_1 = txt_amount_22.Text
        mRsCheck!amount_11 = txt_amount_22.Text
        mRsCheck.Update
        mSql = "select * from tmpbls " & "where trim(name_2) = 'Net Profit'"
        Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'Net Profit'")
        If Not (mRsCheck.RecordCount) Then
            mRsCheck!amount_22 = ((mRsCheck!amount_22 + mRsCheck!amount_1) - txt_amount_22.Text)
            mSql = "select * from tmpbls " & "where trim(name_2) = '" & mField_b0 & "'"
            Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = '" & mField_b0 & "'")
            If Not (mRsCheck.RecordCount) Then
                mRsCheck!amount_2 = txt_amount_22.Text
                mRsCheck!amount_22 = txt_amount_22.Text
                mRsCheck.Update
                mSql = "select * from tmpbls " & "where trim(name_2) = 'Net Profit'"
                Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'Net Profit'")
                If Not (mRsCheck.RecordCount) Then
                    mRsCheck!amount_22 = ((mRsCheck!amount_22 + mRsCheck!amount_2) - txt_amount_22.Text)
                    mRsCheck.Update
                End If
            End If
        End If
    End If
    mSql = "select * from tmpbls " & "where trim(name_2) = 'Net Profit'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'Net Profit'")
    If Not (mRsCheck.RecordCount) Then
        mRsCheck!amount_22 = ctl_330.Text
        mRsCheck.Update
    End If
    mSql = "select * from tmpbls " & "where trim(name_1) = '" & mField_b0 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_b0 & "'")
    If Not (mRsCheck.RecordCount) Then
        mRsCheck!amount_1 = ((mRsCheck!amount_1 + mRsCheck!amount_22) - ctl_330.Text)
        mRsCheck!amount_11 = ((mRsCheck!amount_11 + mRsCheck!amount_22) - ctl_330.Text)
    Else
        mSql = "select * from tmpbls " & "where trim(name_2) = '" & mField_b0 & "'"
        Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = '" & mField_b0 & "'")
        If Not (mRsCheck.RecordCount) Then
            mRsCheck!amount_2 = ((mRsCheck!amount_2 + mRsCheck!amount_22) - ctl_330.Text)
            mRsCheck!amount_22 = ((mRsCheck!amount_22 + mRsCheck!amount_22) - ctl_330.Text)
            mRsCheck.Update
        End If
    End If
End Sub

Private Sub Proc_01040130()
    Dim sVar_98 As String
    Dim vVar_154 As Variant
    Dim vVar_70 As Variant
    Dim vVar_9c As Variant
    mRsAux.MoveFirst
    mField_4 = mField_60
    mRs.Find "acc_code = '" & mField_60 & "'"
    mField_58 = mRs!Name
    Call Proc_00707580()
    Do
        Do
            If Not (mRs!cl_bal <> vVar_70) Then
                vVar_70 = mRs!compon_code
                mRs.MoveFirst
                mRs.Find "acc_code = '" & mRsAux!compon_code & "'"
                mField_58 = "acc_code = '" & mRsAux!compon_code & mRs!Name
                If "C" = mRs!cl_dbcr Then
                    sVar_98 = "#########0.00"
                    Call Proc_00705fd0()
                Else
                    sVar_98 = "#########0.00"
                    Call Proc_00705fd0()
                End If
                Call Proc_00705520()
                mField_58 = vVar_9c
                mRsAux.MoveFirst
                If 65 = -1 Then
                Else
                    mField_58 = Left(vVar_9c, 50)
                End If
            End If
        Loop
    Loop
    mRs.Find "acc_code = '" & mRs!compon_code & "'"
    mField_58 = "acc_code = '" & mRs!compon_code & 0x508e4c & mRs!Name & 0x508e58
    If "C" = " " Then
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    Else
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    End If
    Call Proc_00705520()
    mField_58 = vVar_9c
    mRs.Find "acc_code = '" & mField_60 & "'"
    mField_58 = 0x508e4c & mRs!Name & 0x508e58
    If "C" = mRs!Name Then
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    Else
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    End If
    Call Proc_00705520()
    mField_58 = vVar_154
    Call Proc_00707580()
End Sub

Private Sub DeleteRecord_1052f90()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_30 As Variant
    mSql = "delete from tmpmst"
    mSql = "insert into tmpmst select * from accmst"
    mSql = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mSql = "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & _
        "where acc_code in (select parent_code from accbom) "
    mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & _
        "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code")
    mSql = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mSql = "Select * from tmpmst " & "order by acc_code"
    Set rs_48 = New ADODB.Recordset
    Do
        Do
            If "Y" <> "yyyymmdd" Then
                Do
                    If vVar_30 <> "C" Then
                        Call Proc_00707580()
                    Else
                        Call Proc_00707580()
                    End If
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
    If Not ("A000000000" = 0) Then
        Call Proc_00707580()
        Call Proc_00707660()
    End If
End Sub

Private Sub DeleteRecord_1057910()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_218 As Variant
    mSql = "delete from tmpmst"
    mSql = "insert into tmpmst select * from accmst "
    mSql = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mSql = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mSql = vVar_218 & lvw_30c
    mSql = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mSql = "Select * from tmpmst " & "order by acc_code"
    Set rs_48 = New ADODB.Recordset
    Do
        If 0 <> "" Then
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        End If
    Loop
    mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Text, "yyyymmdd") & _
        "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"
    mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Value, "yyyymmdd") & _
        "' " & "order by acc_code"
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
        If mField_ac <> 0 Then
            mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y')) " & _
                "  and tran_type <> '51' " & "order by acc_code"
        Else
            mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y')) " & _
                "order by acc_code"
            If mField_ac <> 0 Then
                mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                    Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & _
                    "order by acc_code"
            Else
                mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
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

Private Sub QueryData_1060180()
    mSql = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mSql = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & _
        "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code")
    mSql = "delete * from tmpplr     "
    gCon.Execute "delete * from tmpplr     "
    mSql = "select * from tmpplr"
    Call OpenRecordset(mField_48, "select * from tmpplr")
    mField_60 = "A000000003"
    mField_8c = 1
    mField_60 = "A000000004"
    mField_8c = 2
    mField_7c = mField_84
    mField_84 = mField_84
    mField_a4 = mField_84
End Sub

Private Sub DeleteRecord_1060450()
    Dim rs_4c As ADODB.Recordset
    Dim vVar_1fc As Variant
    mSql = "delete from tmpmst"
    mSql = "insert into tmpmst select * from accmst " & _
        "where acc_type = '06' or acc_type = '07' or grp_flag = 'Y' " & "   or acc_code = final_grp "
    mSql = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mSql = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mSql = vVar_1fc & lvw_30c
    mSql = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & _
        "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & _
        "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code")
    mSql = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by compon_code,parent_code"
    Set rs_4c = New ADODB.Recordset
    mSql = "Select * from tmpmst " & "order by acc_code"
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
