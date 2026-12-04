VERSION 5.00
Begin VB.Form frmOutStand
   Caption         =   "frmOutStand"
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin VB.CommandButton cmd_328
   End
   Begin MSComctlLib.ProgressBar prg_334
   End
   Begin MSComctlLib.ProgressBar prg_33c
   End
   Begin Crystal.CrystalReport CrystalReport_344
   End
   Begin VB.TextBox txt_prog_name
   End
   Begin Crystal.CrystalReport CrystalReport_388
   End
End
Attribute VB_Name = "frmOutStand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mIatVarDup As Variant

' =============================================================================
' Module/Object : frmOutStand (Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 27)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_92 As Variant
Private mField_94 As Variant
Private mField_96 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_ba As Variant
Private mField_bc As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_e51660()
    Dim sVar_28 As String
    Dim vVar_98 As Variant
    mField_94 = 1
    If gVar_18935ac = "" Then
        MsgBox "No Selection Found", 64, "Message"
    End If
    mField_8c = "select * from tmpout"
    Call OpenRecordset(mRsCheck, "select * from tmpout")
    If mRsCheck.RecordCount = 0 Then
        MsgBox "No Dat For Print", 0
    End If
    mRsCheck.Requery
    CrystalReport_388.DataFiles(0) = gDataPath
    If ctl_378 <> 0 Then
        CrystalReport_388.ReportFileName = App
        mField_8c = ""
    End If
    CrystalReport_388.ReportFileName = App
    mField_8c = "Group Wise "
    CrystalReport_388.ReportFileName = App
    mField_8c = "AGENT WISE "
    CrystalReport_388.Value = gConStr
    CrystalReport_388.UserName = "admin"
    CrystalReport_388.Password = App & gDbPassword
    CrystalReport_388.Value = App & gDbPassword
    CrystalReport_388.Value = gCompAdr2
    CrystalReport_388.Value = gCompCity
    CrystalReport_388.Value = CStr(0)
    CrystalReport_388.Value = vVar_98
    sVar_28 = &H51F864
    Call Proc_007171b0()
    CrystalReport_388.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub AddRecord_e53b10()
    Dim rs_28 As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_20 As String
    Dim vVar_1c As Variant
    Call Proc_00703b80()
    mField_8c = "select * from control " & "where prog_name = 'SLVCHDOC'"
    Call OpenRecordset(mField_78, "select * from control " & "where prog_name = 'SLVCHDOC'")
    If mField_78.RecordCount = 0 Then
        mField_78.AddNew
        mField_78!prog_name = "SLVCHDOC"
        mField_78!no_1 = 0
        mField_78.Update
        mField_78.Requery
    End If
    If 1 = mField_78!no_1 Then
        mField_c4 = 65535
    End If
    mField_8c = "select * from addr"
    Call OpenRecordset(mField_68, "select * from addr")
    If gDefaultTranType = "Payment" Then
        mField_8c = "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"
    Else
        mField_8c = vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"
    End If
    Set rs_28 = New ADODB.Recordset
    rs_28.Open vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_378.WindowTitle = 1
    ctl_378.Value = "ALL BOOK"
    ctl_378.WindowTitle = 1
    mField_92 = 1
    Do
        If rs_28!bt <> "" Then
            ctl_378.WindowTitle = ctl_378.WindowTitle
            ctl_378.Value = rs_28!bt
            If "SL" = rs_28!bt Then
                ctl_378.Value = "SALES"
            End If
            If "PU" = rs_28!bt Then
                ctl_378.Value = "PURCHASE"
            End If
            If "RE" = rs_28!bt Then
                ctl_378.Value = "RECEIPT"
            End If
            If "PA" = rs_28!bt Then
                ctl_378.Value = "PAYMENT"
            End If
            If "JV" = rs_28!bt Then
                ctl_378.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_28!bt Then
                ctl_378.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_28!bt Then
                ctl_378.Value = "DEBIT NOTE"
            End If
            If &H4F66C0 = rs_28!bt Then
                ctl_378.Value = "CASH/BANK"
            End If
            ctl_378.WindowTitle = ctl_378.WindowTitle
            ctl_378.Value = rs_28!bt
            ctl_378.Value = ("     " + rs_28!Name)
        Else
            ctl_378.WindowTitle = ctl_378.Value
            ctl_378.Value = rs_28!bt
            ctl_378.Value = ("     " + rs_28!Name)
        End If
        ctl_378.Value = rs_28!tran_type
        rs_28.MoveNext
        mField_92 = rs_28
    Loop
    ctl_378.Value = 0
    ctl_378.Value = 3525
    ctl_378.Value = 0
    mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & _
        "order by name")
    sVar_20 = 0
    sVar_1c = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub DeleteRecord_e568e0()
    Dim rs_38 As ADODB.Recordset
    Dim rs_64 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_1f8 As Variant
    Dim vVar_a8 As Variant
    Dim vVar_b8 As Variant
    mField_8c = "DELETE FROM tmpout"
    mField_8c = "select * from ldr1"
    Call OpenRecordset(mField_54, "select * from ldr1")
    mField_8c = "select * from agentmst"
    Call OpenRecordsetCon(mField_84, "select * from agentmst", gCon)
    mField_8c = "delete from ldr2"
    mField_8c = "select * from ldr2"
    Set rs_64 = New ADODB.Recordset
    Do
        If ctl_37c.Value <> "Y" Then
            mField_8c = "select * from accmst " & "where grp_code = '" & ctl_37c.Value & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where grp_code = '" & ctl_37c.Value & "'")
        End If
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    If gDefaultTranType = "Payment" Then
        mField_8c = ") "
        If Format(ctl_364.Text, "yyyymmdd") = Format(Date, "yyyymmdd") Then
            mField_8c = ") "
            If Format(ctl_364.Text, "yyyymmdd") = Format(Date, "yyyymmdd") Then
                mField_8c = ") " & "  and adj_amt < tran_amt "
            End If
        End If
    End If
    mField_8c = ") " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"
    Call OpenRecordset(mField_48, ") " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type")
    mField_8c = "select * from tmpout " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mRsCheck, "select * from tmpout " & "order by acc_code,vchdate,vchno")
    Do
        mField_8c = "' "
        Call OpenRecordsetCon(mField_80, "' ", gCon)
        If Format(gSeries, "yyyymmdd") < Format(txt_prog_name, "yyyymmdd") Then
            mField_8c = "' "
            Call OpenRecordsetCon(rs_38, "' ", gCon)
        Else
        End If
        mField_8c = "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & _
            txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & _
            "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'"
        Call OpenRecordset(mField_4c, "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & _
            "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & _
            "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_364.Text, "yyyymmdd") & "'")
        mField_8c = "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & _
            "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_364.Text, "yyyymmdd") & "'" & "order by our_vchno"
        Call OpenRecordset(mField_4c, "select * " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & _
            "order by our_vchno")
        Do
            mField_8c = "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & _
                "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & _
                "' " & "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & _
                "' " & "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & _
                "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
                "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
                "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & _
                "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' " & _
                "group by b.bt,b.tran_type,b.vchno,b.vchdate"
            Call OpenRecordset(mField_88, "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & _
                "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & _
                "' " & "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & _
                "' " & "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & _
                "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
                "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
                "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & _
                "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' " & _
                "group by b.bt,b.tran_type,b.vchno,b.vchdate")
        Loop
        mField_8c = "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & _
            "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & _
            "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & _
            "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & _
            "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
            "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' "
        Call OpenRecordset(mField_88, "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & _
            "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & _
            "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & _
            "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & _
            "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
            "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
            "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' ")
    Loop
    mField_8c = "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & _
        "' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_36c.Text, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & _
        "order by format(a.vchdate,'yyyymmdd'),vchno"
    Call OpenRecordset(mField_70, "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
        IIf(0, "PA", "RE") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & _
        Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno")
    mField_8c = "select * from pth " & "where bt = '" & "PA" & "' " & "  and id_no = '" & _
        "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & _
        "' "
    Call OpenRecordsetCon(mField_80, "select * from pth " & "where bt = '" & "PA" & "' " & "  and id_no = '" & _
        "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & _
        "' ", gCon)
    If Format(gSeries, "yyyymmdd") < Format(txt_prog_name, "yyyymmdd") Then
        mField_8c = "select * from opbill " & "where bt = '" & txt_prog_name & "' " & " And Tran_Type = '" & _
            "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & _
            "'" & " and id_no = '" & ctl_36c.Text & "' "
        Call OpenRecordsetCon(rs_38, "select * from opbill " & "where bt = '" & txt_prog_name & "' " & _
            " And Tran_Type = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
            IIf(0, "PA", "RE") & "' " & "'" & " and id_no = '" & ctl_36c.Text & "' ", gCon)
    Else
    End If
    mField_8c = "select sum(adj_amt) from payhist " & "where bt = '" & txt_prog_name & "' " & _
        "  and our_vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
        IIf(0, "PA", "RE") & "' " & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & _
        "  and acc_code = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
        IIf(0, "PA", "RE") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & "' "
    Call OpenRecordset(mField_74, "select sum(adj_amt) from payhist " & "where bt = '" & txt_prog_name & _
        "' " & "  and our_vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
        IIf(0, "PA", "RE") & "' " & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & _
        "  and acc_code = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & _
        IIf(0, "PA", "RE") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & _
        "' ")
    mField_8c = "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & _
        "yyyymmdd" & "' " & "  and tran_type = '" & ctl_36c.Text & "' " & _
        "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & _
        "order by our_vchno"
    Call OpenRecordset(mField_74, "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & _
        "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & ctl_36c.Text & "' " & _
        "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & _
        "order by our_vchno")
    If gDefaultTranType = "Receipt" Then
        mField_8c = "select * from payhist " & "where bt = '" & txt_prog_name & "' " & "  and our_vchno = '" & _
            "yyyymmdd" & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & _
            ctl_364.Text & "' " & "  and bt2 = 'CN' "
    Else
        mField_8c = vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & _
            "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & ctl_364.Text & "' " & _
            "  and bt2 = 'DN' "
    End If
    Call OpenRecordset(mField_74, vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & _
        "yyyymmdd" & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & _
        ctl_364.Text & "' " & "  and bt2 = 'DN' ")
    If gDefaultTranType = "Receipt" Then
        mField_8c = "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'CN' " & _
            "  and a.dbcr = 'D' " & "  and a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & _
            Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno"
    Else
        mField_8c = "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & _
            "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & _
            Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno"
    End If
    Call OpenRecordset(mField_70, "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & _
        "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & _
        Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno")
    mField_8c = "select * from pth " & "where bt = '" & ctl_36c.Value & "' " & "  and id_no = '" & _
        "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & _
        "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_36c.Value, "yyyymmdd") & "' "
    Call OpenRecordsetCon(mField_80, "select * from pth " & "where bt = '" & ctl_36c.Value & "' " & _
        "  and id_no = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & _
        "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' ", gCon)
    If Format(gSeries, "yyyymmdd") < Format(txt_prog_name, "yyyymmdd") Then
        mField_8c = "select * from opbill " & "where bt = '" & txt_prog_name & "' " & " And Tran_Type = '" & _
            "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & _
            "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_36c.Value, "yyyymmdd") & "'" & " and id_no = '" & "yyyymmdd" & "' "
        Call OpenRecordsetCon(rs_38, "select * from opbill " & "where bt = '" & txt_prog_name & "' " & _
            " And Tran_Type = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & _
            "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "'" & _
            " and id_no = '" & "yyyymmdd" & "' ", gCon)
    Else
    End If
    mField_8c = "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & txt_prog_name & "' " & _
        "  and vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & _
        "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' " & _
        "  and tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & "select a.*,b.agentname " & _
        "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & _
        "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & _
        "order by format(a.vchdate,'yyyymmdd'),vchno" & "' "
    Call OpenRecordset(mField_74, "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & _
        txt_prog_name & "' " & "  and vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & _
        "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' " & _
        "  and tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & "select a.*,b.agentname " & _
        "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & _
        "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & _
        "order by format(a.vchdate,'yyyymmdd'),vchno" & "' ")
    mField_8c = "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & _
        "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
        "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & _
        "order by our_vchno"
    Call OpenRecordset(mField_74, "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & _
        "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
        "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & _
        "order by our_vchno")
    If gDefaultTranType = "Receipt" Then
        mField_8c = "select * from payhist " & "where bt = '" & txt_prog_name & "' " & "  and our_vchno = '" & _
            "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & _
            ctl_364.Text & "' " & "  and bt2 = 'CN' "
    Else
        mField_8c = vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & _
            "  and our_tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & ctl_364.Text & "' " & _
            "  and bt2 = 'DN' "
    End If
    Call OpenRecordset(mField_74, vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & _
        "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & _
        ctl_364.Text & "' " & "  and bt2 = 'DN' ")
    mField_8c = "select * from tmpout " & "where acc_code = '" & txt_prog_name & "' "
    Call OpenRecordset(mRsTemp, "select * from tmpout " & "where acc_code = '" & txt_prog_name & "' ")
    mField_8c = vVar_a8 & txt_prog_name & "' " & "  and total_amt - adj_amt > 0 "
    Call OpenRecordset(mSql, vVar_a8 & txt_prog_name & "' " & "  and total_amt - adj_amt > 0 ")
    mField_8c = vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & _
        "  and our_tran_type = '" & "yyyymmdd" & "' "
    Call OpenRecordset(mField_44, vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & _
        "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' ")
    If "D" = vVar_a8 & txt_prog_name & "' " Then
        mField_8c = "BYPASS"
    End If
    If "C" = vVar_a8 & txt_prog_name & "' " Then
        mField_8c = "BYPASS"
    End If
    mField_8c = "select sum(adj_amt + excess_amt) " & "from payhist " & "where ((our_vchno = '" & "' " & _
        "  and bt = '" & ((0 And "DN" = 0) And "C" = vVar_a8 & txt_prog_name & "' ") & "' " & _
        "  and our_tran_type = '" & "yyyymmdd" & " " & "     or (vchno = '" & ctl_364.Text & "' " & _
        "  and bt2 = '" & "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & _
        "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
        "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
        "  and tran_type = '" & vVar_1f8 & "')) " & "  and acc_code = '" & _
        "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & "from jvxref a, eff b " & _
        "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & "  and a.tran_type1= '" & _
        "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & "  and a.bt2 = '" & "select * " & _
        "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & _
        "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
        Format(ctl_364.Text, "yyyymmdd") & "' " & "  and a.tran_type2 = '" & vVar_1f8 & "' " & _
        "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "' "
    Call OpenRecordset(mField_4c, "select sum(adj_amt + excess_amt) " & "from payhist " & _
        "where ((our_vchno = '" & "' " & "  and bt = '" & ((0 And "DN" = 0) And "C" = vVar_a8 & _
        txt_prog_name & "' ") & "' " & "  and our_tran_type = '" & "yyyymmdd" & " " & "     or (vchno = '" & _
        ctl_364.Text & "' " & "  and bt2 = '" & "select * " & "from payhist " & "where vchno = '" & _
        txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & _
        "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & _
        "  and tran_type = '" & vVar_1f8 & "')) " & "  and acc_code = '" & _
        "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & "from jvxref a, eff b " & _
        "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & "  and a.tran_type1= '" & _
        "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & "  and a.bt2 = '" & "select * " & _
        "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & _
        "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
        Format(ctl_364.Text, "yyyymmdd") & "' " & "  and a.tran_type2 = '" & vVar_1f8 & "' " & _
        "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "' ")
    mField_8c = "select * from effline " & "where bt = '" & "' " & "  and id_no = '" & _
        (0 > ("select sum(adj_amt + excess_amt) " & "from payhist " & _
        "where ((our_vchno = '" - 0) Or IsNull("select sum(adj_amt + excess_amt) " & "from payhist " & _
        "where ((our_vchno = '" & "' " & "  and bt = '")) & "' " & "  and line_no = " & "yyyymmdd"
    Call OpenRecordset(mField_64, "select * from effline " & "where bt = '" & "' " & "  and id_no = '" & _
        (0 > ("select sum(adj_amt + excess_amt) " & "from payhist " & _
        "where ((our_vchno = '" - 0) Or IsNull("select sum(adj_amt + excess_amt) " & "from payhist " & _
        "where ((our_vchno = '" & "' " & "  and bt = '")) & "' " & "  and line_no = " & "yyyymmdd")
    If Format(ctl_364.Text, "yyyymmdd") <> Format(Date, "yyyymmdd") Then
        mField_8c = "select distinct bt1,vchno1,tran_type1 from tmpout where bill_amt = adj_amt and grp_flag = 1"
        Call OpenRecordset(mRsCheck, "select distinct bt1,vchno1,tran_type1 from tmpout where bill_amt = adj_amt and grp_flag = 1")
        mField_8c = "delete from tmpout where bt1 = '" & Date & "' and vchno1 = '" & ctl_364.Text & _
            "' and tran_type1 = '" & Format(ctl_364.Text, "yyyymmdd") & "' "
    End If
    mField_8c = "delete from tmpout " & "where agentname not in (select name from ldr2)"
    mField_8c = "select * from tmpout " & "where bt = 'SL' " & "  and len(bill_no & '') > 0 "
    Call OpenRecordset(mIatVarDup, "select * from tmpout " & "where bt = 'SL' " & "  and len(bill_no & '') > 0 ")
    sSqlQuery = "delete from ldr1"
    sSqlQuery = "select a.*,c.agentname "
    sSqlQuery = "where format(a.vchdate,'yyyymmdd') between '"
    sSqlQuery = "select * from oppayhist "
    sSqlQuery = "select * from eff "
    sSqlQuery = "where (bt = 'PA' or bt = 'DN' or bt = 'SL' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00')) "
    sSqlQuery = "where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00')) "
    sSqlQuery = "order by vchdate,vchno,bt,tran_type"
End Sub

Private Sub QueryData_e7b8a0()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_4c As Variant
    Dim vVar_b0 As Variant
    If prg_33c <> 0 Then
        If gDefaultTranType = "Payment" Then
            mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' "
            mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & _
                "  and trim(right(name,5)) <> '(EXC)' "
        Else
            mField_8c = prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' "
            mField_8c = prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' "
        End If
        mField_8c = prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' " & _
            "  and trim(right(name,5)) = '(EXC)' "
        mField_8c = prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' " & _
            "  and trim(right(name,5)) = '(EXC)' " & "order by name"
        Call OpenRecordset(mRs, prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' " & _
            "  and trim(right(name,5)) = '(EXC)' " & "order by name")
        ctl_37c.WindowTitle = 0
        ctl_37c.Value = 0
        ctl_37c.Value = 3800
        ctl_37c.Value = 0
        Do
            Do
                If Not mRs.EOF Then
                    ctl_37c.WindowTitle = ctl_37c.WindowTitle
                    ctl_37c.Value = mRs!acc_code
                    ctl_37c.Value = mRs!Name
                    ctl_37c.Value = ""
                    mRs.MoveNext
                End If
            Loop
            If gDefaultTranType = "Payment" Then
                mField_8c = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') "
                If mRs!Name <> vVar_b0 Then
                    mField_8c = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & _
                        "  and trim(right(name,5)) <> '(EXC)' "
                End If
            Else
                mField_8c = vVar_4c & "where (acc_type = '01' or acc_type = '51') "
                mField_8c = vVar_4c & "where (acc_type = '01' or acc_type = '51') " & _
                    "  and trim(right(name,5)) <> '(EXC)' "
            End If
            mField_8c = vVar_4c & "where (acc_type = '01' or acc_type = '51') " & _
                "  and trim(right(name,5)) <> '(EXC)' " & "  and trim(right(name,5)) = '(EXC)' "
            mField_8c = vVar_4c & "where (acc_type = '01' or acc_type = '51') " & _
                "  and trim(right(name,5)) <> '(EXC)' " & "  and trim(right(name,5)) = '(EXC)' " & _
                "order by name"
            Call OpenRecordset(mField_5c, vVar_4c & "where (acc_type = '01' or acc_type = '51') " & _
                "  and trim(right(name,5)) <> '(EXC)' " & "  and trim(right(name,5)) = '(EXC)' " & _
                "order by name")
            ctl_37c.WindowTitle = 0
            ctl_37c.Value = 0
            ctl_37c.Value = 3200
            ctl_37c.Value = 0
            Do
                If Not mField_5c.EOF Then
                    ctl_37c.WindowTitle = ctl_37c.WindowTitle
                    ctl_37c.Value = mField_5c!grp_code
                    ctl_37c.Value = mField_5c!Name
                    ctl_37c.Value = ""
                    mField_5c.MoveNext
                End If
            Loop
            mField_8c = "select * from  AgentMst Order By Name"
            Set rs_20 = New ADODB.Recordset
            rs_20.Open "select * from  AgentMst Order By Name", gCon, adOpenDynamic, adLockOptimistic
            Do
                If Not rs_20.EOF Then
                    rs_20.MoveNext
                End If
            Loop
        Loop
    End If
End Sub

Private Sub DeleteRecord_e7e0e0()
    Dim rs_94 As ADODB.Recordset
    Dim sVar_60 As String
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim sVar_7c As String
    Dim vVar_60 As Variant
    mField_8c = "select a.*,b.name AS ANAME,c.shortname " & "from tmpout a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & _
        "order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
    Set rs_94 = New ADODB.Recordset
    mField_8c = "select a.*,b.name AS ANAME,c.shortname,d.city " & _
        "from tmpout a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & _
        "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code " & _
        "order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
    Set rs_94 = New ADODB.Recordset
    sVar_60 = &H51F864
    Call GetPrintSetup()
    Me = vVar_60
    mField_8c = "delete from tmpout " & "where grp_flag = 3 or grp_flag = 4 "
    Do
        If 1 <> 1 Then
            Call Proc_00998c10()
        End If
        Do
            If 1 = "" Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
                sVar_68 = "########.00"
                Call Proc_00705fd0()
                sVar_70 = "########.00"
                Call Proc_00705fd0()
                sVar_7c = "JV"
                Call Proc_00705fd0()
            End If
            If 2 = 0 Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
            End If
            If 4 = 0 Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
                sVar_68 = "########.00"
                Call Proc_00705fd0()
                sVar_74 = "JV"
                Call Proc_00705fd0()
            End If
        Loop
        sVar_60 = "########.00"
        Call Proc_00705fd0()
        sVar_68 = "########.00"
        Call Proc_00705fd0()
        sVar_70 = "########.00"
        Call Proc_00705fd0()
        Call Proc_00998c10()
        Call Proc_0070dde0()
    Loop
    Do
        Do
            If 1 <> 1 Then
                Call Proc_00998c10()
            End If
            Do
                If 1 = ctl_384.Text Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                    sVar_68 = "########.00"
                    Call Proc_00705fd0()
                    sVar_70 = "########.00"
                    Call Proc_00705fd0()
                    sVar_7c = "JV"
                    Call Proc_00705fd0()
                End If
                If 2 = 0 Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                End If
                If 4 = 0 Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                    sVar_68 = "########.00"
                    Call Proc_00705fd0()
                    sVar_74 = "JV"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_60 = "########.00"
            Call Proc_00705fd0()
            sVar_68 = "########.00"
            Call Proc_00705fd0()
            sVar_70 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00998c10()
            Call Proc_0070dde0()
        Loop
    Loop
    sVar_60 = "########.00"
    Call Proc_00705fd0()
    sVar_68 = "########.00"
    Call Proc_00705fd0()
    sVar_70 = "########.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_00e85a40()
    Dim rs_bc As ADODB.Recordset
    Dim sVar_88 As String
    Dim sVar_90 As String
    Dim sVar_98 As String
    Dim sVar_9c As String
    Dim sVar_a4 As String
    Dim vVar_114 As Variant
    mField_8c = "select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME " & _
        "from tmpout a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & _
        "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & _
        "order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
    Set rs_bc = New ADODB.Recordset
    sVar_88 = &H521E90
    Call GetPrintSetup()
    mField_b0 = &H521E90
    Do
        Do
            If 1 <> 1 Then
                Call Proc_00998c10()
            End If
            Do
                If 1 = vVar_114 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                    sVar_90 = "########.00"
                    Call Proc_00705fd0()
                    sVar_98 = "########.00"
                    Call Proc_00705fd0()
                    sVar_a4 = "JV"
                    Call Proc_00705fd0()
                End If
                If 2 = 0 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                End If
                If 4 = 0 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                    sVar_90 = "########.00"
                    Call Proc_00705fd0()
                    sVar_9c = "JV"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_88 = "########.00"
            Call Proc_00705fd0()
            sVar_90 = "########.00"
            Call Proc_00705fd0()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00998c10()
            Call Proc_0070dde0()
        Loop
        sVar_88 = "########.00"
        Call Proc_00705fd0()
        sVar_90 = "########.00"
        Call Proc_00705fd0()
        sVar_98 = "########.00"
        Call Proc_00705fd0()
    Loop
    sVar_88 = "########.00"
    Call Proc_00705fd0()
    sVar_90 = "########.00"
    Call Proc_00705fd0()
    sVar_98 = "########.00"
    Call Proc_00705fd0()
End Sub
