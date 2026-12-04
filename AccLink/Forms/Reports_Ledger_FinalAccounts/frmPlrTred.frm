VERSION 5.00
Begin VB.Form frmPlrTred
   Caption         =   "frmPlrTred"
   Begin MSComctlLib.ListView lvw_300
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_grp_no
   End
End
Attribute VB_Name = "frmPlrTred"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPlrTred (Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 15)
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
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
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

Private Sub PrintReport_8a07e0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    If pArg1 = 3 Then
    Else
        If pArg1 = 2 Then
            MsgBox "Use Print Option", 64, "Message"
        Else
            mRsCheck.Close
            mField_48 = "select * from tmpplr"
            Call OpenRecordset(mRsCheck, "select * from tmpplr")
            mRsCheck.Requery
            mRsCheck.Close
            CrystalReport1.DataFiles(0) = CrystalReport1
            CrystalReport1.ReportFileName = App
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App & gDbPassword
            CrystalReport1.Value = gCompName
            CrystalReport1.Value = gCompAdr1
            CrystalReport1.Value = gCompAdr3
            CrystalReport1.Value = vVar_44
            sVar_28 = 0x50833c
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub QueryData_8a1ef0()
    Call Proc_00703b80()
    mField_48 = "select * from accmst order by acc_code"
    Call OpenRecordset(mRs, "select * from accmst order by acc_code")
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
    mField_48 = ""
    mField_48 = "  Witout Op. Bal."
End Sub

Private Sub QueryData_8a23d0()
    Dim sVar_14 As String
    Dim vVar_b4 As Variant
    If Date = ctl_31c.Value Then
        mField_48 = "select * from accmst order by acc_code"
    Else
        mField_48 = "select * from tmpmst order by acc_code"
    End If
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select * from accbom " & "order by parent_code,compon_code")
    sVar_14 = 0x509a38
    Call GetPrintSetup()
    mField_4c = 0x509a38
    mField_58 = "A000000003"
    mField_58 = "A000000004"
    mField_6c = mField_6c
    mSql = "***** Net Profit *****"
    sVar_14 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = mSql
    mSql = "***** Total *****"
    sVar_14 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = mSql
    sVar_14 = "#########0.00"
    sVar_14 = "*****  Net Loss  *****"
    sVar_14 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_b4
    mSql = "***** Total *****"
    sVar_14 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = mSql
    sVar_14 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = mSql
End Sub

Private Sub AddRecord_8a2c10()
    Dim rs_14 As ADODB.Recordset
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
    mField_74 = 1
    mField_58 = "A000000004"
    mField_74 = 2
    mField_64 = mField_7c
    mRsCheck.Requery
    mField_48 = "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' "
    Call OpenRecordset(rs_14, "select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' ")
    mField_6c = Val(rs_14.Fields(1))
    mRsCheck.AddNew
    mRsCheck!grp_no = 3
    mRsCheck!Name = "Treding Profit"
    mRsCheck!debit = Val(rs_14.Fields(1))
    mRsCheck.Update
    mRsCheck.AddNew
    mRsCheck!grp_no = 4
    mRsCheck!Name = "Total "
    mRsCheck!debit = Val(rs_14.Fields(0))
    mRsCheck!credit = Val(rs_14.Fields(1))
    mRsCheck.AddNew
    mRsCheck!grp_no = 3
    mRsCheck!Name = "Treding Loss"
    mRsCheck!credit = Val(rs_14.Fields(1))
    mRsCheck.Update
    mRsCheck.AddNew
    mRsCheck!grp_no = 4
    mRsCheck!Name = "Total "
    mRsCheck!debit = Val(rs_14.Fields(0))
    mRsCheck!credit = Val(rs_14.Fields(1))
    mRsCheck.Update
End Sub

Private Sub Proc_008a4070()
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
    mSql = "acc_code = '" & mRs!compon_code & 0x508e4c & mRs!Name & 0x508e58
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
    mRs.Find "acc_code = '" & mField_58 & "'"
    mSql = 0x508e4c & mRs!Name & 0x508e58
    If "C" = mRs!Name Then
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

Private Sub DeleteRecord_8a93b0()
    Dim rs_4c As ADODB.Recordset
    Dim vVar_1dc As Variant
    mField_48 = "delete from tmpmst"
    mField_48 = "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & _
        "   or acc_code = final_grp " & "   or grp_flag = 'Y'"
    mField_48 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_48 = "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "
    mField_48 = vVar_1dc & lvw_300
    mField_48 = "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_320.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_320.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & _
        "                   where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by acc_code")
    mField_48 = "Select * from accbom " & "where compon_code in (select acc_code from accmst " & _
        "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & _
        "order by compon_code,parent_code"
    Set rs_4c = New ADODB.Recordset
    mField_48 = "Select * from tmpmst " & "order by acc_code"
    Set rs_4c = New ADODB.Recordset
    Do
        Do
            If 0 <> ctl_320.Value Then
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
