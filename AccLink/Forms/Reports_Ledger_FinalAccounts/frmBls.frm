VERSION 5.00
Begin VB.Form frmBls
   Caption         =   "frmBls"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_NAME_1
   End
End
Attribute VB_Name = "frmBls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBls (Forms/Reports_Ledger_FinalAccounts/frmBls.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 18)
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
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_e2f820(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    If pArg1 = 3 Then
    Else
        mRsCheck.Close
        If pArg1 = 2 Then
        Else
            mField_48 = "select * from tmpbls"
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
            sVar_28 = 0x5084a0
            Call Proc_007171b0()
            CrystalReport1.Action = 1
            Call Proc_00999cc0()
        End If
    End If
End Sub

Private Sub QueryData_e30e60()
    Call Proc_00703b80()
    mField_48 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000001' or b.final_grp = 'A000000002') " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "  and (b.final_grp = 'A000000001' or b.final_grp = 'A000000002') " & _
        "order by parent_code,compon_code")
End Sub

Private Sub QueryData_e31180()
    Dim sVar_24 As String
    Dim vVar_18 As Variant
    Dim vVar_24 As Variant
    Dim vVar_28 As Variant
    Dim vVar_c0 As Variant
    sVar_24 = 0x5084a0
    Call GetPrintSetup()
    mField_4c = vVar_24
    mField_48 = "select * from tmpbls"
    Call OpenRecordset(0, "select * from tmpbls")
    Do
        If Not rsTemp.EOF Then
            If 3 <> rsTemp!grp_no_1 Then
                mSql = IIf("", "", rsTemp!NAME_1)
                sVar_24 = "#########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mSql = vVar_c0
                Call Proc_00705520()
                mSql = vVar_24
                sVar_24 = "#########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mSql = vVar_28
            Else
            End If
            rsTemp.MoveNext
        End If
    Loop
    mSql = "      T O T A L  "
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_18
    sVar_24 = "      T O T A L  "
    Call Proc_00705520()
    mSql = vVar_24
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_c0
End Sub

Private Sub AddRecord_e32280()
    Dim sSqlQuery As String
    mField_48 = "select * from tmpmst order by acc_code"
    Call OpenRecordset(mRs, "select * from tmpmst order by acc_code")
    mField_48 = "select * from accbom " & "order by parent_code,compon_code"
    mField_48 = "select a.*,b.bls_code " & "from accbom a,accmst b " & "where a.parent_code = b.acc_code " & _
        "order by b.bls_code,a.parent_code,a.compon_code"
    mField_48 = "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & _
        "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code")
    mField_48 = "delete * from tmpbls "
    gCon.Execute "delete * from tmpbls "
    mField_48 = "select * from tmpbls"
    Call OpenRecordset(mRsCheck, "select * from tmpbls")
    mField_58 = "A000000002"
    mField_84 = 1
    mField_64 = mField_7c
    mField_68 = mField_80
    mRs.MoveFirst
    mRs.Find "acc_code = 'A000000003'"
    mRs.MoveFirst
    mRs.Find "acc_code = 'A000000004'"
    Call Proc_00706340()
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 0
    mRsCheck!grp_name_1 = mField_88
    mRsCheck!NAME_1 = Left(0x47ae147b & "PROFIT & LOSS A/c", 50)
    mRsCheck!amount_11 = mRs!cl_bal
    mRsCheck!grp_no_2 = 99
    mRsCheck!Type_1 = "2"
    mRsCheck!grp_name_2 = "ASSETS"
    mRsCheck.Update
    mRsCheck.Requery
    mField_58 = "A000000001"
    mField_84 = 2
    mRsCheck.AddNew
    mRsCheck!grp_no_1 = 3
    mRsCheck!grp_name_1 = "Total"
    mRsCheck!NAME_1 = "Total"
    mRsCheck!amount_1 = mRs!cl_bal
    mRsCheck!amount_11 = mRs!cl_bal
    mRsCheck!grp_no_2 = 3
    mRsCheck!grp_name_2 = "Total"
    mRsCheck!name_2 = "Total"
    mRsCheck!amount_2 = mRs!cl_bal
    mRsCheck!amount_22 = mRs!cl_bal
    mRsCheck.Update
    sSqlQuery = "select * from accmst order by acc_code"
End Sub

Private Sub Proc_00e33930()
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

Private Sub DeleteRecord_e45740()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_30 As Variant
    mField_48 = "delete from tmpmst"
    mField_48 = "insert into tmpmst select * from accmst"
    mField_48 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_48 = "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & _
        "where acc_code in (select parent_code from accbom) "
    mField_48 = "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' " & "order by acc_code")
    mField_48 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mField_48 = "Select * from tmpmst " & "order by acc_code"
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

Private Sub Proc_00e4a0c0()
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
                    vVar_70 = ctl_328!compon_code
                    mRsAux.MoveFirst
                    mRsAux.Find "parent_code = '" & ctl_328!compon_code & "'"
                End If
            End If
        Loop
        mRsAux.MoveNext
    End If
End Sub

Private Sub QueryData_e4b950()
    Dim sVar_28 As String
    Dim sVar_30 As String
    Dim vVar_28 As Variant
    sVar_28 = 0x53e154
    Call GetPrintSetup()
    mField_4c = vVar_28
    mField_48 = "select * from tmpbls"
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
