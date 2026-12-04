VERSION 5.00
Begin VB.Form frmPlr
   Caption         =   "frmPlr"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_grp_no
   End
   Begin VB.TextBox txt_grp_no_728
   End
End
Attribute VB_Name = "frmPlr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlr (Forms/Reports_Ledger_FinalAccounts/frmPlr.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 18)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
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

Private Sub PrintReport_cb75c0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    If pArg1 = 3 Then
    Else
        Call Proc_00999cc0()
        mRsCheck.Close
        mField_48 = "select * from tmpplr"
        Call OpenRecordset(mRsCheck, "select * from tmpplr")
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
        CrystalReport1.Value = vVar_44
        sVar_28 = 0x50833c
        Call Proc_007171b0()
        CrystalReport1.Action = 1
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_cb8d90()
    Call Proc_00703b80()
    mField_48 = "select * from accmst order by acc_code"
    Call OpenRecordset(mRs, "select * from accmst order by acc_code")
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
    mField_48 = ""
    mField_48 = "  Witout Op. Bal."
End Sub

Private Sub QueryData_cb9300()
    Dim sSqlQuery As String
    Dim sVar_1c As String
    Dim vVar_18 As Variant
    Dim vVar_20 As Variant
    Dim vVar_bc As Variant
    mField_48 = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_48 = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & _
        "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by parent_code,compon_code")
    mField_58 = "A000000003"
    mField_58 = "A000000004"
    mField_64 = mField_6c
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    mField_48 = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & _
        "where compon_code in (select acc_code from accmst " & _
        "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & _
        "order by parent_code,compon_code")
    sVar_1c = 0x509a38
    Call GetPrintSetup()
    mField_4c = 0x509a38
    mSql = "Gross Profit B/F "
    sVar_1c = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_bc
    mSql = "Gross Loss B/F "
    sVar_1c = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_18
    mField_58 = "A000000003"
    mField_58 = "A000000004"
    mField_6c = mField_6c
    mSql = "***** Net Profit *****"
    sVar_1c = "#########0.00"
    Call Proc_00705fd0()
    mSql = "*****  Net Loss  *****"
    sVar_1c = "#########0.00"
    Call Proc_00705fd0()
    mField_48 = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
    sVar_1c = 0x509a38
    Call GetPrintSetup()
    mField_4c = 0x509a38
    mField_58 = "A000000003"
    mField_58 = "A000000004"
    mField_6c = mField_6c
    mSql = "***** Net Profit *****"
    sVar_1c = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_20
    Call Proc_00705fd0()
    Call Proc_00705520()
    sSqlQuery = "select * from accmst order by acc_code"
End Sub

Private Sub AddRecord_cb9f30()
    Dim rs_14 As ADODB.Recordset
    Dim vVar_7c As Variant
    If lvw_2fc <> 0 Then
        mField_48 = "select * from tmpmst order by acc_code"
        Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
        mField_48 = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
            "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
            "order by parent_code,compon_code"
        Call OpenRecordset(mRsAux, "select * from accbom " & _
            "where compon_code in (select acc_code from accmst " & _
            "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
            "order by parent_code,compon_code")
        mField_48 = "delete * from tmpplr     "
        gCon.Execute "delete * from tmpplr     "
        mField_48 = "select * from tmpplr"
        Call OpenRecordset(mRsCheck, "select * from tmpplr")
        mField_58 = "A000000003"
        mField_58 = "A000000004"
        mField_64 = mField_6c
        mRsCheck.AddNew
        mRsCheck!grp_no = 0
        mRsCheck!Name = "** Gross Profit"
        mRsCheck!debit = mField_6c
        mRsCheck.AddNew
        mRsCheck!grp_no = 0
        mRsCheck!Name = "** Gross Loss"
        mRsCheck!credit = mField_6c
        mRsCheck.Update
        mField_48 = "select * from accbom " & "where compon_code in (select acc_code from accmst " & _
            "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & _
            "order by parent_code,compon_code"
        Call OpenRecordset(mRsAux, "select * from accbom " & _
            "where compon_code in (select acc_code from accmst " & _
            "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & _
            "order by parent_code,compon_code")
        mField_58 = "A000000003"
        mField_74 = 1
        mField_58 = "A000000004"
        mField_74 = 2
        mField_64 = mField_6c
        mRsCheck.Requery
        mField_48 = "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' "
        Call OpenRecordset(rs_14, "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' ")
        mField_6c = rs_14.Fields(1)
        mRsCheck.AddNew
        mRsCheck!grp_no = 3
        mRsCheck!Name = "Net Profit"
        mRsCheck!debit = rs_14.Fields(1)
        mRsCheck.AddNew
        mRsCheck!grp_no = 3
        mRsCheck!Name = "Net Loss"
        mRsCheck!credit = rs_14.Fields(1)
    Else
        If mRsCheck <> vVar_7c Then
            mField_48 = "select * from accmst order by acc_code"
        Else
            mField_48 = "select * from tmpmst order by acc_code"
        End If
        Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
        mField_48 = "select * from accbom " & "order by parent_code,compon_code"
        Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
        mField_48 = "delete * from tmpplr     "
        gCon.Execute "delete * from tmpplr     "
        mField_48 = "select * from tmpplr"
        Call OpenRecordset(mRsCheck, "select * from tmpplr")
        mField_58 = "A000000003"
        mField_74 = 1
        mField_58 = "A000000004"
        mField_74 = 2
        mField_64 = mField_6c
        mRsCheck.Requery
        mField_48 = "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' and tot_flag <> '1' "
        Call OpenRecordset(rs_14, "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' and tot_flag <> '1' ")
        mField_6c = rs_14.Fields(1)
        mRsCheck.AddNew
        mRsCheck!grp_no = 3
        mRsCheck!Name = "Net Profit"
        mRsCheck!debit = rs_14.Fields(1)
        mRsCheck.Update
        mRsCheck.AddNew
        mRsCheck!grp_no = 4
        mRsCheck!Name = "Total "
        mRsCheck!debit = rs_14.Fields(0)
        mRsCheck!credit = rs_14.Fields(1)
        mRsCheck.AddNew
        mRsCheck!grp_no = 3
        mRsCheck!Name = "Net Loss"
        mRsCheck!credit = rs_14.Fields(1)
        mRsCheck.Update
        mRsCheck.AddNew
        mRsCheck!grp_no = 4
        mRsCheck!Name = "Total "
        mRsCheck!debit = rs_14.Fields(0)
        mRsCheck!credit = rs_14.Fields(1)
        mRsCheck.Update
    End If
End Sub

Private Sub Proc_00cbc1c0()
    Dim sVar_98 As String
    Dim vVar_154 As Variant
    Dim vVar_70 As Variant
    Dim vVar_9c As Variant
    mRsAux.MoveFirst
    mField_4 = mField_58
    mRs.Find "acc_code = '" & mField_58 & "'"
    mSql = mRs!Name
    Call Proc_00707580()
    Do
        If Not mRsAux.EOF Then
            If Not (mRsAux!parent_code <> vVar_70) Then
                vVar_70 = mRsAux!compon_code
                mRs.MoveFirst
                mRs.Find "acc_code = '" & mRsAux!compon_code & "'"
                mSql = "acc_code = '" & mRsAux!compon_code & mRs!Name
                If "C" = mRs!cl_dbcr Then
                    sVar_98 = "#########0.00"
                    Call Proc_00705fd0()
                Else
                    sVar_98 = "#########0.00"
                    Call Proc_00705fd0()
                End If
                Call Proc_00705520()
                mSql = vVar_9c
                mRsAux.MoveFirst
                If 65 = -1 Then
                Else
                    mSql = Left(vVar_9c, 50)
                End If
            End If
        End If
    Loop
    mRs.Find "acc_code = '" & mRs!compon_code & "'"
    mSql = "acc_code = '" & mRs!compon_code & mRs!Name
    If "C" = " " Then
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    Else
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    End If
    Call Proc_00705520()
    mSql = vVar_9c
    mRsAux.MoveNext
    mRs.MoveFirst
    mSql = 0x508e4c & mRs!cl_bal
    If "C" = mRs!cl_bal Then
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    Else
        sVar_98 = "#########0.00"
        Call Proc_00705fd0()
    End If
    Call Proc_00705520()
    mSql = vVar_154
    Call Proc_00707580()
End Sub

Private Sub DeleteRecord_cc2b50(ByRef pArg1 As Variant)
    Dim rs_48 As ADODB.Recordset
    Dim sSqlQuery As String
    mField_48 = "delete from tmpmst"
    mField_48 = "insert into tmpmst select * from accmst"
    mField_48 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_48 = "update tmpmst " & "set op_bal = 0 " & "where grp_flag = 'Y'"
    mField_48 = "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code")
    If pArg1 = 0 Then
        mField_48 = "Select * from accbom " & "order by compon_code,parent_code"
        Set rs_48 = New ADODB.Recordset
        mField_48 = "Select * from tmpmst " & "order by acc_code"
        Set rs_48 = New ADODB.Recordset
    Else
        Set rs_48 = New ADODB.Recordset
    End If
    Do
        Do
            If 0 <> ctl_320.Text Then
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
    sSqlQuery = "where compon_code in (select acc_code from accmst "
    sSqlQuery = "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') "
    sSqlQuery = "                      where not (acc_type = '06' or acc_type = '07') or grp_flag = 'Y') "
End Sub

Private Sub DeleteRecord_cc72c0()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_1b8 As Variant
    mField_48 = "delete from tmpmst"
    mField_48 = "insert into tmpmst select * from accmst"
    mField_48 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_48 = "update tmpmst " & "set op_bal = 0 " & "where grp_flag = 'Y'"
    mField_48 = vVar_1b8 & lvw_300
    mField_48 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mField_48 = "Select * from tmpmst " & "order by acc_code"
    Set rs_48 = New ADODB.Recordset
    Do
        If 0 <> "" Then
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        End If
    Loop
    mField_48 = "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_324.Text, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & _
        Format(ctl_324.Text, "yyyymmdd") & "' " & "order by acc_code")
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    Call Proc_00707580()
    Call Proc_00707660()
    If Not ("A000000000" = ctl_324.Text) Then
        mField_48 = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_324.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code"
        Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_324.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code")
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
        If Not ("A000000000" = ctl_324.Text) Then
            Call Proc_00707580()
            Call Proc_00707660()
        End If
    End If
End Sub

Private Sub QueryData_cced40()
    Dim sVar_3c As String
    Dim sVar_40 As String
    Dim sVar_44 As String
    Dim vVar_40 As Variant
    Me = "TRANSFORM Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS TVAL " & _
        "SELECT  d.final_grp,d.name, Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS tran_amt " & _
        "From eff a,accmst d " & "Where a.acc_code = d.acc_code " & _
        "  and (d.final_grp = 'A000000003' or d.final_grp = 'A000000004') " & "GROUP BY d.final_grp,d.name " & _
        "PIVOT format(a.vchdate,'yyyy-mm')"
    Call OpenRecordset(mRsTemp, "TRANSFORM Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS TVAL " & _
        "SELECT  d.final_grp,d.name, Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS tran_amt " & _
        "From eff a,accmst d " & "Where a.acc_code = d.acc_code " & _
        "  and (d.final_grp = 'A000000003' or d.final_grp = 'A000000004') " & "GROUP BY d.final_grp,d.name " & _
        "PIVOT format(a.vchdate,'yyyy-mm')")
    sVar_3c = 0x509a38
    Call GetPrintSetup()
    mField_4c = 0x509a38
    Do
        Do
            If 0!final_grp = 0!final_grp Then
                Do
                    If 3 <= mRsTemp Then
                        sVar_40 = "##########"
                        Call Proc_00705fd0()
                    End If
                Loop
                sVar_40 = "##########"
                Call Proc_00705fd0()
                mRsTemp.MoveNext
            End If
        Loop
    Loop
    Do
        If 3 <= mRsTemp Then
            sVar_3c = "##########"
            Call Proc_00705fd0()
        End If
    Loop
    sVar_44 = vVar_40
    Call Proc_00705fd0()
End Sub

Private Sub Proc_00ccff40()
    Dim sVar_38 As String
    Dim vVar_34 As Variant
    mField_8 = "      MARCH"
    mField_10 = "       MAY"
    mField_18 = "      JULY"
    mField_20 = " SEPTEMNER"
    mField_28 = "  NOVEMBER"
    mField_54 = "  DECEMBER"
    mField_56 = gCompAdr1 & "'" & gCompAdr2
    mSql = gCompAdr3 & "'" & gCompCity
    mSql = "MONTH WISE PROFIT AND LOSS ACCOUNT FROM " & Format(ctl_324.Text, "dd/mm/yyyy") & " TO " & _
        Format(ctl_320.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mSql = mSql
    mField_48 = "A/c Name                                "
    Do
        If 3 <= mRsTemp Then
            Call Proc_00705520()
            mField_48 = vVar_34
        End If
    Loop
    sVar_38 = "     TOTAL"
    Call Proc_00705520()
    mField_48 = vVar_34
End Sub
