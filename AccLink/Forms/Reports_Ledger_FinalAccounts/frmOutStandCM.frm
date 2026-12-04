VERSION 5.00
Begin VB.Form frmOutStandCM
   Caption         =   "frmOutStandCM"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin Crystal.CrystalReport CrystalReport_328
   End
   Begin MSComctlLib.ProgressBar prg_32c
   End
   Begin VB.CommandButton cmd_330
   End
   Begin VB.CommandButton cmd_33c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_344
   End
   Begin Crystal.CrystalReport CrystalReport_388
   End
End
Attribute VB_Name = "frmOutStandCM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOutStandCM (Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 22)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_1ec As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8e As Variant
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
Private mField_ba As Variant
Private mField_c8 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_a9c4f0()
    Dim rs_2c As ADODB.Recordset
    Dim sVar_28 As String
    Dim vVar_148 As Variant
    Dim vVar_e8 As Variant
    mField_88 = "update trantype set print_sel = ''"
    gCon.Execute "update trantype set print_sel = ''"
    mField_b0 = ""
    Set rs_2c = New ADODB.Recordset
    mField_88 = "select * from tmpout " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(rs_2c, "select * from tmpout " & "order by acc_code,vchdate,vchno")
    CrystalReport_388.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_388.ReportFileName = App.Path & "\Reports\OutStandAgentCMSum.rpt"
    CrystalReport_388.ReportFileName = App.Path & "\Reports\OutStandAgentCM.rpt"
    CrystalReport_388.ReportFileName = App.Path & "\Reports\OutStandCMSum.rpt"
    CrystalReport_388.ReportFileName = App.Path & "\Reports\OutStandCM.rpt"
    CrystalReport_388.Value = "mltr = " & CStr(0)
    CrystalReport_388.Value = gConStr
    CrystalReport_388.UserName = "admin"
    CrystalReport_388.Password = "mltr = " & CStr(0) & gDbPassword
    CrystalReport_388.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_388.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_388.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport_388.Value = "mlinedet =  '" & CStr(0) & "'"
    CrystalReport_388.Value = "mrundate = '" & CStr(0) & "'"
    CrystalReport_388.Value = "mPartyPage = '" & CStr(0) & "'"
    CrystalReport_388.Value = "mDispAddr = '" & CStr(0) & "'"
    CrystalReport_388.Value = "MAsOn = Date (" & Format(ctl_35c.Text, "yyyy") & "'" & _
        Format(ctl_35c.Text, 0x4f7f68) & "'" & Format(ctl_35c.Text, 0x4f1b38) & ")"
    If gDefaultTranType = "Payment" Then
        If Format("01/01/1980", "yyyymmdd") = Format(ctl_364.Text, "yyyymmdd") Then
            Do
                CrystalReport_388.Value = vVar_e8
            Loop
        End If
        CrystalReport_388.Value = vVar_148
    End If
    sVar_28 = 0x51f864
    Call Proc_007171b0()
    CrystalReport_388.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_a9e830()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Call Proc_00703b80()
    mField_88 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from company " & "where common_master = True " & _
        "order by companyno", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_28.EOF Then
            rs_28.MoveNext
        End If
    Loop
    If gDefaultTranType = "Payment" Then
        mField_88 = 0
    Else
        mField_88 = 0
    End If
    Set rs_28 = New ADODB.Recordset
    rs_28.Open mField_88, gCon, adOpenDynamic, adLockOptimistic
    mField_88 = 0
    Call OpenRecordset(mRs, mField_88)
    mField_88 = mField_88
    Call OpenRecordset(mRsAux, mField_88)
    sSqlQuery = "Select * from trantype "
    sSqlQuery = "where not (bt = 'SL' or bt = 'CN' or bt = 'RE') "
    sSqlQuery = "order by bt,name"
    sSqlQuery = "where not(bt = 'PU' or bt = 'DN' or bt = 'PA' ) "
    sSqlQuery = "Select * from accmst "
    sSqlQuery = "where grp_flag <> 'Y' "
    sSqlQuery = "order by name"
End Sub

Private Sub QueryData_aa0800()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_14 As Variant
    Dim vVar_18 As Variant
    Dim vVar_b4 As Variant
    If gVar_18931cc = 0 Then
    Else
        If gDefaultTranType = "Payment" Then
            mField_88 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
        Else
            mField_88 = vVar_18 & vVar_14 & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "order by name"
        End If
    End If
    Call OpenRecordset(mRs, vVar_18 & vVar_14 & "  and (acc_type = '01' or acc_type = '51') " & _
        "  and sys_flag <> 'Y' " & "order by name")
    ctl_374.WindowTitle = 0
    ctl_374.Value = 0
    ctl_374.Value = 3200
    ctl_374.Value = 0
    Do
        If Not mRs.EOF Then
            ctl_374.WindowTitle = ctl_374.WindowTitle
            ctl_374.Value = rsTemp!acc_code
            ctl_374.Value = rsTemp!Name
            ctl_374.Value = ""
            mRs.MoveNext
        End If
    Loop
    If gDefaultTranType = "Payment" Then
        mField_88 = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "order by name"
    Else
        mField_88 = vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name"
    End If
    Call OpenRecordset(mField_44, vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name")
    ctl_374.Value.WindowTitle = 0
    ctl_374.Value.Value = vVar_b4
    ctl_374.Value.Value = 0
    ctl_374.Value.Value = 3200
    ctl_374.Value.Value = 0
    Do
        If Not mField_44.EOF Then
            ctl_374.Value.WindowTitle = ctl_374.Value.WindowTitle
            ctl_374.Value.Value = rsTemp!grp_code
            ctl_374.Value.Value = rsTemp!Name
            ctl_374.Value.Value = ""
            mField_44.MoveNext
        End If
    Loop
    mField_88 = "select * from  AgentMst Order By Name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from  AgentMst Order By Name", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_24.EOF Then
            rs_24.MoveNext
        End If
    Loop
    sSqlQuery = "where acc_type <= '04' "
End Sub

Private Sub QueryData_aa1cd0()
    Dim vVar_120 As Variant
    On Error GoTo ErrHandler
    If gDefaultTranType = "Payment" Then
        Me = "select a.*,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
            "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '02' or b.acc_type = '52') " & _
            "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"
    Else
        Me = "select a.*,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
            "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '01' or b.acc_type = '51') " & _
            "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"
    End If
    Call OpenRecordset("select a.*,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and b.sys_flag <> 'Y' " & _
        "order by b.name,parent_code,compon_code", "select a.*,b.name " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and b.sys_flag <> 'Y' " & _
        "order by b.name,parent_code,compon_code")
    Do
        If Not mRsTemp.EOF Then
            mRsTemp.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_120) & "select a.*,b.name " & "from accbom a,accmst b ", 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmOutStandCM", "QueryData_aa1cd0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_aa28f0()
    Dim sVar_2c As String
    Dim vVar_74 As Variant
    mField_88 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsTemp, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    sVar_2c = 0x508f6c
    mRsTemp.MoveFirst
    mRsTemp.Find "parent_code = 'A000000000'"
    If mRsTemp.EOF <> -1 Then
        vVar_74 = "A000000000"
        Do
            Do
                If Not mRsTemp.EOF Then
                    If Not (1 <> "A000000000") Then
                        vVar_74 = ctl_36c!compon_code
                    End If
                End If
            Loop
        Loop
    End If
End Sub

Private Sub DeleteRecord_aa45f0()
    Dim rs_30 As ADODB.Recordset
    Dim rs_5c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_48 As String
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim vVar_138 As Variant
    Dim vVar_48 As Variant
    Dim vVar_88 As Variant
    Dim vVar_e8 As Variant
    If gVar_18931cc = 0 Then
    Else
        If gDefaultTranType = "Payment" Then
            mField_88 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
        Else
            sVar_4c = vVar_48
            sVar_48 = vVar_48
            sVar_4c = vVar_48
            sVar_50 = vVar_48
            mField_88 = vVar_48
        End If
    End If
    Call OpenRecordset(mRs, vVar_48)
    mField_88 = "delete from ldr1"
    mField_88 = "select * from ldr1"
    Call OpenRecordset(mField_74, "select * from ldr1")
    mField_88 = "delete from ldr2"
    mField_88 = "select * from ldr2"
    Set rs_5c = New ADODB.Recordset
    Do
        mField_8e = mField_98
    Loop
    Do
        mField_8e = mField_98
    Loop
    Do
        If ctl_374.Value <> "Y" Then
            mField_88 = "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'")
        End If
    Loop
    mField_8e = mRs
    mField_88 = "DELETE FROM tmpout"
    mField_88 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_5c = New ADODB.Recordset
    mField_88 = "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
        Format(vVar_e8, "yyyymmdd") & "' " & "  and companyno = " & vVar_138
    Set rs_5c = New ADODB.Recordset
    Call OpenConnection()
    mField_88 = "select * from accmst order by name"
    Set rs_5c = New ADODB.Recordset
    If gCompName = 0 Then
        mField_88 = "delete from ldr1"
        Do
            Do
                mField_88 = "insert into ldr1 values('" & "'" & " " & Val("select * from comploc " & _
                    "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' ") & ",  '" & _
                    "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
                    Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
                    Format(vVar_e8, "yyyymmdd") & "', '" & vVar_138 & "')"
            Loop
        Loop
    End If
    If gDefaultTranType = "Payment" Then
        mField_88 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & _
            "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_364.Text, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & _
            "  and (b.acc_type = '02' or b.acc_type = '52') " & _
            "  and not (bt = 'SL' or bt = 'DN' or bt = 'RE') "
        If Format(ctl_35c.Text, "yyyymmdd") = Format(Date, "yyyymmdd") Then
            mField_88 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & _
                "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
                Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & _
                "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & _
                "  and (b.acc_type = '01' or b.acc_type = '51') " & _
                "  and not(bt = 'PU' or bt = 'CN' or bt = 'PA' ) "
            If Format(ctl_35c.Text, "yyyymmdd") = Format(Date, "yyyymmdd") Then
                mField_88 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & _
                    "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
                    Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & _
                    "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & _
                    "  and (b.acc_type = '01' or b.acc_type = '51') " & _
                    "  and not(bt = 'PU' or bt = 'CN' or bt = 'PA' ) " & "  and a.tran_amt > a.adj_amt "
            End If
        End If
    End If
    mField_88 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & _
        "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & _
        "  and not(bt = 'PU' or bt = 'CN' or bt = 'PA' ) " & "  and a.tran_amt > a.adj_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type"
    Call OpenRecordsetCon(mField_60, "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & _
        "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & _
        "  and not(bt = 'PU' or bt = 'CN' or bt = 'PA' ) " & "  and a.tran_amt > a.adj_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type", gConTarget)
    mField_88 = "select * from tmpout " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mField_54, "select * from tmpout " & "order by acc_code,vchdate,vchno")
    mField_88 = "select * from addr"
    Call OpenRecordsetCon(mField_80, "select * from addr", gConTarget)
    mField_88 = "select * from agentmst"
    Call OpenRecordsetCon(mField_4c, "select * from agentmst", gConTarget)
    Do
        mField_88 = "select * from pth " & "where bt = '" & ctl_360 & "' " & "  and id_no = '" & "yyyymmdd" & "' "
        Call OpenRecordsetCon(mField_84, "select * from pth " & "where bt = '" & ctl_360 & "' " & _
            "  and id_no = '" & "yyyymmdd" & "' ", gConTarget)
        If Format(gSeries, "yyyymmdd") < Format(0, "yyyymmdd") Then
            mField_88 = "select * from opbill " & "where bt = '" & "' " & " And Tran_Type = '" & "yyyymmdd" & _
                "'" & " and id_no = '" & "yyyymmdd" & "' "
            Call OpenRecordsetCon(rs_30, "select * from opbill " & "where bt = '" & "' " & _
                " And Tran_Type = '" & "yyyymmdd" & "'" & " and id_no = '" & "yyyymmdd" & "' ", gConTarget)
        Else
        End If
        mField_88 = "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'"
        Call OpenRecordsetCon(mField_64, "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & _
            "where vchno = '" & "' " & "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & _
            "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "'", gConTarget)
        mField_88 = "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & _
            ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'" & _
            "order by our_vchno"
        Call OpenRecordsetCon(mField_64, "select * " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'" & _
            "order by our_vchno", gConTarget)
    Loop
    mField_88 = "select * from tmpout " & "where acc_code = '" & "' and grp_flag = 1 "
    Call OpenRecordset(mField_58, "select * from tmpout " & "where acc_code = '" & "' and grp_flag = 1 ")
    mField_88 = vVar_88 & "where a.acc_code = b.acc_code " & "  and b.name = '" & "' " & _
        "  and a.total_amt - a.adj_amt > 0 "
    Call OpenRecordsetCon(mField_68, vVar_88 & "where a.acc_code = b.acc_code " & "  and b.name = '" & "' " & _
        "  and a.total_amt - a.adj_amt > 0 ", gConTarget)
    mField_88 = "select * from tmpout " & "WHERE Name = '" & "' " & "and grp_flag = 3 " & _
        "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mField_58, "select * from tmpout " & "WHERE Name = '" & "' " & "and grp_flag = 3 " & _
        "order by acc_code,vchdate,vchno")
    If gDefaultTranType = "Payment" Then
        mField_88 = "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & _
            ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' "
    Else
        mField_88 = "order by vchdate,vchno,bt,tran_type"
    End If
    Call OpenRecordsetCon(mField_5c, "order by vchdate,vchno,bt,tran_type", gConTarget)
    mField_88 = "yyyymmdd"
    Call OpenRecordsetCon(mField_64, "yyyymmdd", gConTarget)
    mField_88 = ""
    Call OpenRecordset(mField_7c, "")
    If Format(ctl_35c.Text, "yyyymmdd") <> Format(Date, "yyyymmdd") Then
        mField_88 = "select distinct bt1,vchno1,tran_type1,comp_nm from tmpout where bill_amt = adj_amt"
        Call OpenRecordset(mField_58, "select distinct bt1,vchno1,tran_type1,comp_nm from tmpout where bill_amt = adj_amt")
        mField_88 = "delete from tmpout " & "where bt1 = '" & Date & "' " & "  and vchno1 = '" & "yyyymmdd" & _
            "' " & "  and comp_nm = '" & "yyyymmdd" & "'"
    End If
    mField_88 = "select distinct bt1,vchno1,tran_type1,vchdate,comp_nm " & "from tmpout " & "where grp_flag = 1"
    Call OpenRecordset(mField_58, "select distinct bt1,vchno1,tran_type1,vchdate,comp_nm " & "from tmpout " & _
        "where grp_flag = 1")
    mField_88 = "delete from tmpout " & "where bt1 = '" & ctl_35c.Text & "' " & "  and vchno1 = '" & _
        "yyyymmdd" & "' " & "  and comp_nm = '" & "yyyymmdd" & "'"
    mField_88 = "select distinct bt1,vchno1,tran_type1,comp_nm " & "from tmpout " & "where bill_amt <= " & _
        ctl_37c.Text & "  and grp_flag = 1"
    Call OpenRecordset(mField_58, "select distinct bt1,vchno1,tran_type1,comp_nm " & "from tmpout " & _
        "where bill_amt <= " & ctl_37c.Text & "  and grp_flag = 1")
    mField_88 = "delete from tmpout " & "where bt1 = '" & ctl_37c.Text & "' " & "  and vchno1 = '" & _
        "yyyymmdd" & "' " & "  and comp_nm = '" & "yyyymmdd" & "'"
    mField_88 = "select * from ldr1"
    Call OpenRecordset(mField_74, "select * from ldr1")
    mField_88 = "select * from tmpout " & "where name = '" & "' " & "and grp_flag = 1 "
    Call OpenRecordset(mField_58, "select * from tmpout " & "where name = '" & "' " & "and grp_flag = 1 ")
    mField_88 = "delete from tmpout " & "where name = '" & "' "
    Me = "delete from tmpout " & "where agentname not in (select name from ldr2)"
    sSqlQuery = "where acc_type <= '04' "
    sSqlQuery = "select a.*,b.name "
    sSqlQuery = "where (a.bt = 'PA' or a.bt = 'DN' or (a.bt = 'JV' and a.dbcr = 'D' and a.tran_type <> '00')) "
    sSqlQuery = "where (bt = 'RE' or bt = 'CN' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00')) "
    sSqlQuery = "select sum(a.adj_amt) "
    sSqlQuery = "where a.our_vchno = '"
    sSqlQuery = "select * from effline "
End Sub

Private Sub QueryData_ab8c10()
    Dim sVar_50 As String
    Dim sVar_58 As String
    Dim sVar_60 As String
    Dim sVar_6c As String
    Dim vVar_dc As Variant
    mField_88 = "select * from addr"
    Call OpenRecordsetCon(mField_80, "select * from addr", gCon)
    mField_88 = "select a.*,b.shortname " & "from tmpout a, trantype b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & _
        "order by a.name,format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd'),vchno1,format(a.grp_flag,'00001')"
    Call OpenRecordset(mField_54, "select a.*,b.shortname " & "from tmpout a, trantype b " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "order by a.name,format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd'),vchno1,format(a.grp_flag,'00001')")
    sVar_50 = 0x51f864
    Call GetPrintSetup()
    mField_b4 = 0x51f864
    Do
        If 1 <> 1 Then
            Call Proc_00998c10()
        End If
        Do
            If 1 = vVar_dc Then
                sVar_50 = "#######0.00"
                Call Proc_00705fd0()
                sVar_58 = "#######0.00"
                Call Proc_00705fd0()
                sVar_60 = "#######0.00"
                Call Proc_00705fd0()
                sVar_6c = "###0"
                Call Proc_00705fd0()
            End If
            If 2 = 0 Then
                sVar_50 = "#######0.00"
                Call Proc_00705fd0()
            End If
            If 4 = 0 Then
                sVar_50 = "#######0.00"
                Call Proc_00705fd0()
                sVar_58 = "#######0.00"
                Call Proc_00705fd0()
            End If
        Loop
        sVar_50 = "#######0.00"
        Call Proc_00705fd0()
        sVar_58 = "#######0.00"
        Call Proc_00705fd0()
        sVar_60 = "#######0.00"
        Call Proc_00705fd0()
        Do
            Do
                Call Proc_0070dde0()
                If 1 <> 1 Then
                    sVar_50 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_60 = "#######0.00"
                    Call Proc_00705fd0()
                End If
            Loop
            Call Proc_00998c10()
        Loop
        mField_b8 = mField_80
    Loop
    sVar_50 = "#######0.00"
    Call Proc_00705fd0()
    sVar_58 = "#######0.00"
    Call Proc_00705fd0()
    sVar_60 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_abca50()
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_78 As String
    Dim sVar_84 As String
    Dim vVar_f4 As Variant
    mField_88 = "select * from addr"
    Call OpenRecordsetCon(mField_80, "select * from addr", gCon)
    mField_88 = "select a.*,b.shortname " & "from tmpout a, trantype b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & _
        "order by a.agentname,a.name,format(a.vchdate_key,'uuuummdd'),vchno1,format(a.grp_flag,'00001'),format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd')"
    Call OpenRecordset(mField_54, "select a.*,b.shortname " & "from tmpout a, trantype b " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "order by a.agentname,a.name,format(a.vchdate_key,'uuuummdd'),vchno1,format(a.grp_flag,'00001'),format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd')")
    sVar_68 = 0x51f864
    Call GetPrintSetup()
    mField_b4 = 0x51f864
    Do
        mField_b8 = "AGENT : " & vVar_f4
        Do
            If 1 <> 1 Then
                Call Proc_00998c10()
            End If
            Do
                If 1 = vVar_f4 Then
                    sVar_68 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_70 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_78 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_84 = "###0"
                    Call Proc_00705fd0()
                End If
                If 2 = 0 Then
                    sVar_68 = "#######0.00"
                    Call Proc_00705fd0()
                End If
                If 4 = 0 Then
                    sVar_68 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_70 = "#######0.00"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_68 = "#######0.00"
            Call Proc_00705fd0()
            sVar_70 = "#######0.00"
            Call Proc_00705fd0()
            sVar_78 = "#######0.00"
            Call Proc_00705fd0()
            Do
                Do
                    Call Proc_0070dde0()
                Loop
                sVar_68 = "#######0.00"
                Call Proc_00705fd0()
                sVar_70 = "#######0.00"
                Call Proc_00705fd0()
                sVar_78 = "#######0.00"
                Call Proc_00705fd0()
            Loop
            sVar_68 = "#######0.00"
            Call Proc_00705fd0()
            sVar_70 = "#######0.00"
            Call Proc_00705fd0()
            sVar_78 = "#######0.00"
            Call Proc_00705fd0()
        Loop
        Call Proc_00998c10()
    Loop
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sVar_70 = "#######0.00"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
End Sub
