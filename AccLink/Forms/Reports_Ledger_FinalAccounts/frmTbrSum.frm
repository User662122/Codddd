VERSION 5.00
Begin VB.Form frmTbrSum
   Caption         =   "frmTbrSum"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin Crystal.CrystalReport CrystalReport_334
   End
End
Attribute VB_Name = "frmTbrSum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTbrSum (Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 17)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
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
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_84c330(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_34 As Variant
    Dim vVar_64 As Variant
    If pArg1 = 3 Then
    Else
        MsgBox "With Zero Balanace ", 36, "Confirmaion"
        If MsgBox "With Zero Balanace ", 36, "Confirmaion" <> 6 Then
            mField_6c = 1
        Else
        End If
        If pArg1 = 2 Then
        Else
            CrystalReport_334.DataFiles(0) = gDataPath
            CrystalReport_334.DataFiles(1) = vVar_34
            CrystalReport_334.Value = gConStr
            CrystalReport_334.UserName = "admin"
            CrystalReport_334.Password = vVar_34 & gDbPassword
            If 1 = 0 Then
                CrystalReport_334.ReportFileName = App.Path
            Else
                CrystalReport_334.ReportFileName = App
                CrystalReport_334.DataFiles(2) = 2
                CrystalReport_334.ReportFileName = App.Path
            End If
            CrystalReport_334.Value = vVar_64
            CrystalReport_334.Value = gCompName
            CrystalReport_334.Value = gCompAdr2
            CrystalReport_334.Value = gCompCity
            sVar_28 = 0x507154
            Call Proc_007171b0()
            CrystalReport_334.Action = 1
        End If
    End If
End Sub

Private Sub QueryData_84d160()
    Dim rs_18 As ADODB.Recordset
    mField_58 = "select name,bls_code,cl_bal " & "from accmst " & "where grp_flag <> 'Y' " & _
        "  and cl_bal <> 0 " & "  and (bls_code is null " & "       or trim(bls_code) = '')"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select name,bls_code,cl_bal " & "from accmst " & "where grp_flag <> 'Y' " & _
        "  and cl_bal <> 0 " & "  and (bls_code is null " & _
        "       or trim(bls_code) = '')", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub QueryData_84dff0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    Call Proc_00706a40()
    mField_58 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,b.name,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,b.name,compon_code")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub QueryData_84e840()
    Dim sVar_44 As String
    Dim vVar_114 As Variant
    Dim vVar_20 As Variant
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_48 As Variant
    mField_58 = "select * from tmptbr " & "where op_bal+debit+credit+cl_bal <> 0 " & "order by name"
    __vbaStrCopy = "select * from tmptbr " & "where cl_bal <> 0 " & "order by name"
    Call OpenRecordset(mRsCheck, 0)
    sVar_44 = 0x507154
    Call GetPrintSetup()
    Me = vVar_44
    Do
        mField_60 = mRsCheck!Name
        If "C" = mRsCheck!op_dbcr Then
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = Me
        Else
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = Me
        End If
        sVar_44 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_60 = Me
        sVar_44 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_60 = Me
        If "C" = mRsCheck!cl_dbcr Then
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = Me
        Else
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = Me
            If "C" = mRsCheck!cl_dbcr Then
                sVar_44 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = Me
            Else
                sVar_44 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = Me
            End If
        End If
        mField_66 = mField_60
        mRsCheck.MoveNext
    Loop
    mField_60 = ""
    sVar_44 = "Grand Total : "
    Call Proc_00705520()
    mField_60 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_48
    sVar_44 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_20
    sVar_44 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_48
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    mField_60 = ""
    sVar_44 = "Grand Total : "
    Call Proc_00705520()
    mField_60 = vVar_44
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_48
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_28
End Sub

Private Sub DeleteRecord_852530()
    mField_58 = "delete from tmptbr"
    mField_58 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name")
    mField_58 = "select * from tmptbr order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from tmptbr order by acc_code")
    mField_58 = "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & _
        "order by a.acc_code,format(a.vchdate,'yyyymmdd')"
    Call OpenRecordset(mField_48, "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & _
        "order by a.acc_code,format(a.vchdate,'yyyymmdd')")
    Do
        Call Proc_00707580()
    Loop
    mField_58 = "Delete from tmptbr_t"
    mField_58 = "select * from tmptbr_t"
    Call OpenRecordset(mField_44, "select * from tmptbr_t")
    mField_58 = "select * " & "from tmptbr " & "order by final_grp,name"
    Call OpenRecordset(mRsCheck, "select * " & "from tmptbr " & "order by final_grp,name")
    Do
        mField_58 = "select * from accmst " & "where acc_code = '" & "'"
        Call OpenRecordset(mRsAux, "select * from accmst " & "where acc_code = '" & "'")
    Loop
End Sub

Private Sub DeleteRecord_857730()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_30 As Variant
    mField_58 = "delete from tmpmst"
    mField_58 = "insert into tmpmst select * from accmst"
    mField_58 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_58 = "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & _
        "where acc_code in (select parent_code from accbom) "
    mField_58 = "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_32c.Value, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mField_48, "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_32c.Value, "yyyymmdd") & "' " & "order by acc_code")
    mField_58 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mField_58 = "Select * from tmpmst " & "order by acc_code"
    Set rs_48 = New ADODB.Recordset
    Do
        Do
            If "Y" <> Format(ctl_330.Value, "yyyymmdd") Then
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
    If Not ("A000000000" = ctl_32c) Then
        Call Proc_00707580()
        Call Proc_00707660()
    End If
End Sub

Private Sub DeleteRecord_85c220()
    Dim sVar_60 As String
    mField_58 = "delete from tmptbr"
    If Date = ctl_330.Value Then
        mField_58 = "select * from accmst order by acc_code"
    Else
        mField_58 = "select * from tmpmst order by acc_code"
    End If
    Call OpenRecordset(mRsAux, "select * from tmpmst order by acc_code")
    mField_58 = "select * from tmptbr order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from tmptbr order by acc_code")
    mField_58 = "update tmptbr set op_bal = 0 where op_bal > 0 and op_bal <= 0.01"
    mField_58 = "update tmptbr set cl_bal = 0 where cl_bal > 0 and cl_bal <= 0.01"
    mField_58 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code"
    Call OpenRecordset(mSql, "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code")
    Do
        mField_58 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
            "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & _
            "order by a.acc_code"
        Call OpenRecordset(mField_54, "select a.* from tmptbr a, accmst b " & _
            "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & _
            Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code")
    Loop
    sVar_60 = "D"
    mField_58 = "acc_code = '" & (((0 + 0) + 0) - ((0 + 0) + 0)) & "' and " & "sr_no = " & _
        (((0 + 0) + 0) - ((0 + 0) + 0))
    If 0 = ((0 + 0) + (0 + 0)) Then
        mField_58 = "acc_code = '" & ((0 + 0) + (0 + 0)) & "' and " & "sr_no = " & (((0 + 0) + 0) - ((0 + 0) + 0))
        Do
            Do
                mField_58 = (((0 + 0) + 0) - ((0 + 0) + 0))
            Loop
        Loop
        If 0 = ((0 + 0) + (0 + 0)) Then
            mField_58 = (((0 + 0) + 0) - ((0 + 0) + 0))
        End If
    End If
End Sub

Private Sub DeleteRecord_862ba0()
    Dim sVar_60 As String
    mField_58 = "delete from tmptbr"
    If Date = ctl_330.Value Then
        mField_58 = "select * from accmst order by acc_code"
    Else
        mField_58 = "select * from tmpmst order by acc_code"
    End If
    Call OpenRecordset(mRsAux, "select * from tmpmst order by acc_code")
    mField_58 = "select * from tmptbr order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from tmptbr order by acc_code")
    mField_58 = "update tmptbr set op_bal = 0 where op_bal > 0 and op_bal <= 0.01"
    mField_58 = "update tmptbr set cl_bal = 0 where cl_bal > 0 and cl_bal <= 0.01"
    mField_58 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code"
    Call OpenRecordset(mSql, "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code")
    Do
        mField_58 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
            "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & _
            "order by a.acc_code"
        Call OpenRecordset(mField_54, "select a.* from tmptbr a, accmst b " & _
            "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & _
            Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code")
    Loop
    sVar_60 = "D"
    mField_58 = "acc_code = '" & (((0 + 0) + 0) - ((0 + 0) + 0)) & "' and " & "sr_no = " & _
        (((0 + 0) + 0) - ((0 + 0) + 0))
    If 0 = ((0 + 0) + (0 + 0)) Then
        mField_58 = "acc_code = '" & ((0 + 0) + (0 + 0)) & "' and " & "sr_no = " & (((0 + 0) + 0) - ((0 + 0) + 0))
        Do
            Do
                mField_58 = (((0 + 0) + 0) - ((0 + 0) + 0))
            Loop
        Loop
        If 0 = ((0 + 0) + (0 + 0)) Then
            mField_58 = (((0 + 0) + 0) - ((0 + 0) + 0))
        End If
    End If
End Sub
