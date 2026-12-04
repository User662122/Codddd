VERSION 5.00
Begin VB.Form frmPlrTread_T
   Caption         =   "frmPlrTread_T"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmPlrTread_T"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlrTread_T (Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm)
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
Private mField_c8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_869a00(ByRef pArg1 As Variant)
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
        CrystalReport1.Value = "mrepfoot = 0"
        CrystalReport1.Value = vVar_44
        sVar_28 = 0x50833c
        Call Proc_007171b0()
        CrystalReport1.Action = 1
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_86b770()
    Call Proc_00703b80()
    mField_c8 = "On Hand Stock"
    mField_4c = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & _
        "order by parent_code,compon_code")
    mField_a8 = 65535
    mField_4c = ""
    mField_4c = "  Witout Op. Bal."
End Sub

Private Sub QueryData_86bd30()
    Dim sVar_24 As String
    Dim vVar_18 As Variant
    Dim vVar_24 As Variant
    Dim vVar_28 As Variant
    Dim vVar_4c As Variant
    Dim vVar_c0 As Variant
    sVar_24 = 0x5084a0
    Call GetPrintSetup()
    mSql = vVar_24
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(0, "select * from tmpbls")
    Do
        If 3 <> vVar_4c Then
            mField_54 = IIf("", "", 0)
            sVar_24 = "#########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_c0
            Call Proc_00705520()
            mField_54 = vVar_24
            mField_54 = IIf("", "", 0)
            sVar_24 = "#########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_c0
            Call Proc_00705520()
            mField_54 = vVar_24
            sVar_24 = "#########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_28
        Else
        End If
    Loop
    mField_54 = "      T O T A L  "
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_54 = vVar_18
    sVar_24 = "      T O T A L  "
    Call Proc_00705520()
    mField_54 = vVar_24
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_54 = vVar_c0
End Sub

Private Sub QueryData_86d800()
    Dim sVar_14 As String
    Dim sVar_28 As String
    Dim sVar_64 As String
    mField_c4 = 65535
    mField_4c = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(0, "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code")
    mField_4c = "delete * from tmpbls "
    mField_4c = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_5c = "A000000003"
    mField_88 = 1
    sVar_64 = mField_8c
    mField_5c = "A000000004"
    mField_88 = 2
    mField_ac = mField_ac
    mField_b0 = mField_b0
    mField_b4 = mField_b4
    mField_b8 = mField_b8
    Me = "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'")
    Me = "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'")
    sVar_14 = "PROFIT"
    sVar_14 = "LOSS"
    mField_bc = mField_ac
    mField_c0 = mField_b0
    mField_b4 = mField_ac
    mField_b8 = mField_b0
    mField_bc = mField_ac
    mField_c0 = mField_b0
    mField_ac = mField_ac
    mField_b0 = mField_b0
    sVar_28 = "LOSS"
    Me = "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'")
    Me = "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'")
    Me = "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'")
    Me = "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " C/F'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " C/F'")
    If 0 > ctl_33c.Text Then
        sVar_28 = "PROFIT"
    Else
    End If
    Me = "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " B/D'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " B/D'")
    If 0 > 0 Then
        sVar_28 = "PROFIT"
    Else
    End If
    Me = "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(grp_name_1) = 'Total'")
    Me = "select * from tmpbls " & "where trim(name_2) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = '" & mField_c8 & "'")
    Me = "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'")
    Me = "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(grp_name_1) = 'Total'")
    Me = "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'")
    Me = "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " C/F'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " C/F'")
    If 0 > ctl_344.Text Then
        sVar_28 = "PROFIT"
    Else
    End If
    Me = "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " B/D'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " B/D'")
    If 0 > ctl_344.Text Then
        sVar_28 = "PROFIT"
    Else
    End If
    Me = "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(grp_name_1) = 'Total'")
    Me = "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(grp_name_1) = 'Total'")
    Me = mRsCheck & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'"
    Call OpenRecordset(mRsCheck, mRsCheck & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'")
    Me = "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'")
    Me = "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'")
    Me = "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(grp_name_1) = 'Total'")
    Me = "select * from tmpbls " & "where trim(name_2) = '" & mField_c8 & "'"
    Call OpenRecordset(mRsCheck, "select * from tmpbls " & "where trim(name_2) = '" & mField_c8 & "'")
    Me = "update tmpbls set grp_no_1 = 0 where grp_no_1 = 99"
    Me = "update tmpbls set grp_no_2 = 0 where grp_no_2 = 99"
End Sub

Private Sub DeleteRecord_881b00()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_218 As Variant
    mField_4c = "delete from tmpmst"
    mField_4c = "insert into tmpmst select * from accmst "
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_218 & lvw_304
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
        Format(ctl_330.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"
    mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' " & "order by acc_code")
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
    If Not ("A000000000" = ctl_330.Value) Then
        If mField_a8 <> 0 Then
            mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07')) " & _
                "  and tran_type <> '51' " & "order by acc_code"
        Else
            mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
                "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"
            If mField_a8 <> 0 Then
                mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                    Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & _
                    "order by acc_code"
            Else
                mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
                    Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_32c.Text, "yyyymmdd") & "' " & "order by acc_code"
            End If
        End If
        Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_32c.Text, "yyyymmdd") & "' " & "order by acc_code")
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
        If Not ("A000000000" = ctl_330.Value) Then
            Call Proc_00707580()
            Call Proc_00707660()
        End If
    End If
End Sub

Private Sub Proc_00889db0()
    Dim sVar_28 As String
    Dim vVar_70 As Variant
    sVar_28 = 0x508f6c
    mRsAux.MoveFirst
    mRsAux.Find "parent_code = 'A000000000'"
    If mRsAux.EOF <> -1 Then
        vVar_70 = "A000000000"
        Do
            If Not mRsAux.EOF Then
                If Not (1 <> "A000000000") Then
                    vVar_70 = ctl_338!compon_code
                    mRsAux.MoveFirst
                    mRsAux.Find "parent_code = '" & ctl_338!compon_code & "'"
                End If
            End If
        Loop
        mRsAux.MoveNext
    End If
End Sub

Private Sub QueryData_88b810()
    mField_4c = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_4c = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & _
        "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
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

Private Sub DeleteRecord_88bad0()
    Dim rs_4c As ADODB.Recordset
    Dim vVar_1fc As Variant
    mField_4c = "delete from tmpmst"
    mField_4c = "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & _
        "   or acc_code = final_grp or grp_flag = 'Y' "
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_1fc & lvw_304
    mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code")
    mField_4c = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by compon_code,parent_code"
    Set rs_4c = New ADODB.Recordset
    mField_4c = "Select * from tmpmst " & "order by acc_code"
    Set rs_4c = New ADODB.Recordset
    Do
        Do
            If 0 <> ctl_330.Text Then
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

Private Sub DeleteRecord_891ac0()
    Dim rs_50 As ADODB.Recordset
    Dim vVar_200 As Variant
    Dim vVar_40 As Variant
    mField_4c = "delete from tmpmst"
    If mField_c4 <> 0 Then
        mField_4c = "insert into tmpmst select * from accmst " & "where acc_type = '06' " & _
            "   or acc_type = '07' " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"
    Else
        mField_4c = vVar_40 & "where (acc_type <> '06' " & "       and acc_type <> '07') " & _
            "   or acc_code = final_grp " & "   or grp_flag = 'Y'"
    End If
    mField_4c = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_4c = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_4c = vVar_200 & lvw_304
    If mField_c4 <> 0 Then
        mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
            "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"
    Else
        mField_4c = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
            "                   where (acc_type <> '06' and acc_type <> '07')) " & "order by acc_code"
    End If
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where (acc_type <> '06' and acc_type <> '07')) " & "order by acc_code")
    mField_4c = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07') " & _
        "                      where (acc_type <> '06' and acc_type <> '07')) " & _
        "order by compon_code,parent_code"
    Set rs_50 = New ADODB.Recordset
    mField_4c = "Select * from tmpmst " & "order by acc_code"
    Set rs_50 = New ADODB.Recordset
    Do
        Do
            If 0 <> ctl_330.Value Then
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
