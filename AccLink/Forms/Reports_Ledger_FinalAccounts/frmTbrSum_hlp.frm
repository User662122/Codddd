VERSION 5.00
Begin VB.Form frmTbrSum_hlp
   Caption         =   "frmTbrSum_hlp"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_310
   End
   Begin Crystal.CrystalReport CrystalReport_324
   End
End
Attribute VB_Name = "frmTbrSum_hlp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTbrSum_hlp (Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 13)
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
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_78 As Variant
Private mField_7c As Variant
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

Private Sub PrintReport_1194b30(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_14c As Variant
    Dim vVar_18c As Variant
    Dim vVar_48 As Variant
    If pArg1 = 3 Then
    Else
        If pArg1 = 2 Then
        Else
            CrystalReport_324.DataFiles(0) = gDataPath
            CrystalReport_324.Value = gConStr
            CrystalReport_324.UserName = "admin"
            CrystalReport_324.Password = gDataPath & gDbPassword
            CrystalReport_324.ReportFileName = App.Path
            CrystalReport_324.Value = vVar_14c
            CrystalReport_324.ReportFileName = App
            CrystalReport_324.Value = vVar_18c
            CrystalReport_324.Value = vVar_48
            CrystalReport_324.Value = gCompAdr2
            CrystalReport_324.Value = gCompCity
            sVar_28 = 0x507154
            Call Proc_007171b0()
            CrystalReport_324.Action = 1
        End If
    End If
End Sub

Private Sub QueryData_1196780()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_60 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,b.name,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,b.name,compon_code")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub QueryData_1196a70()
    Dim sVar_44 As String
    Dim vVar_114 As Variant
    Dim vVar_20 As Variant
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_48 As Variant
    mField_60 = "select * from tmptbr " & "where op_bal+debit+credit+cl_bal <> 0 " & "order by name"
    __vbaStrCopy = "select * from tmptbr " & "where cl_bal <> 0 " & "order by name"
    Call OpenRecordset(mRsCheck, 0)
    sVar_44 = 0x507154
    Call GetPrintSetup()
    Me = vVar_44
    Do
        mField_68 = mRsCheck!Name
        If "C" = mRsCheck!op_dbcr Then
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_68 = Me
        Else
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_68 = Me
        End If
        sVar_44 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_68 = Me
        sVar_44 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_68 = Me
        If "C" = mRsCheck!cl_dbcr Then
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_68 = Me
        Else
            sVar_44 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_68 = Me
            If "C" = mRsCheck!cl_dbcr Then
                sVar_44 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_68 = Me
            Else
                sVar_44 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_68 = Me
            End If
        End If
        mField_6e = mField_68
        mRsCheck.MoveNext
    Loop
    mField_68 = ""
    sVar_44 = "Grand Total : "
    Call Proc_00705520()
    mField_68 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_48
    sVar_44 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_20
    sVar_44 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_114
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_48
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    mField_68 = ""
    sVar_44 = "Grand Total : "
    Call Proc_00705520()
    mField_68 = vVar_44
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_48
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = vVar_28
End Sub

Private Sub DeleteRecord_119a4a0()
    mField_60 = "delete from tmptbr"
    mField_60 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name")
    mField_60 = "select * from tmptbr order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from tmptbr order by acc_code")
    mField_60 = "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "order by a.acc_code,format(a.vchdate,'yyyymmdd')"
    Call OpenRecordset(mField_48, "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "order by a.acc_code,format(a.vchdate,'yyyymmdd')")
    Do
        Call Proc_00707580()
    Loop
    mField_60 = "Delete from tmptbr_t"
    mField_60 = "select * from tmptbr_t"
    Call OpenRecordset(mField_44, "select * from tmptbr_t")
    mField_60 = "select * " & "from tmptbr " & "order by final_grp,name"
    Call OpenRecordset(mRsCheck, "select * " & "from tmptbr " & "order by final_grp,name")
    Do
        mField_60 = "select * from accmst " & "where acc_code = '" & "'"
        Call OpenRecordset(mRsAux, "select * from accmst " & "where acc_code = '" & "'")
    Loop
End Sub

Private Sub DeleteRecord_119f6f0()
    Dim rs_48 As ADODB.Recordset
    Dim vVar_30 As Variant
    mField_60 = "delete from tmpmst"
    mField_60 = "insert into tmpmst select * from accmst"
    mField_60 = "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mField_60 = "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & _
        "where acc_code in (select parent_code from accbom) "
    mField_60 = "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' " & "order by acc_code"
    Call OpenRecordset(mField_48, "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' " & "order by acc_code")
    mField_60 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_48 = New ADODB.Recordset
    mField_60 = "Select * from tmpmst " & "order by acc_code"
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

Private Sub DeleteRecord_11a4070()
    Dim sSqlQuery As String
    Dim sVar_58 As String
    Dim vVar_174 As Variant
    Dim vVar_1a4 As Variant
    mField_60 = "delete from tmptbr"
    mField_60 = "delete from ldr1"
    mField_60 = "select * from Ldr1"
    Call OpenRecordset(mField_5c, "select * from Ldr1")
    mField_60 = "select * from accmst order by acc_code"
    Call OpenRecordset(mRsAux, "select * from accmst order by acc_code")
    mField_60 = vVar_174
    Call OpenRecordset(mSql, vVar_174)
    mField_60 = vVar_1a4
    Call OpenRecordset(mField_48, vVar_1a4)
    mField_60 = "select * from tmptbr order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from tmptbr order by acc_code")
    mField_60 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' and sr_no <= 90000 " & "order by a.acc_code"
    Call OpenRecordset(mField_54, "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' and sr_no <= 90000 " & "order by a.acc_code")
    Do
        mField_60 = "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & _
            "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & _
            "order by a.acc_code"
        Call OpenRecordset(mField_58, "select a.* from tmptbr a, accmst b " & _
            "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & _
            Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code")
    Loop
    sVar_58 = "D"
    mField_60 = "acc_code = '" & (((0 + 0) + 0) - ((0 + 0) + 0)) & "' and " & "sr_no = " & _
        (((0 + 0) + 0) - ((0 + 0) + 0))
    sSqlQuery = "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT "
    sSqlQuery = "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code "
    sSqlQuery = " group by a.Acc_Code "
    sSqlQuery = "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMTEff,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMTeff "
End Sub
