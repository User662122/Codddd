VERSION 5.00
Begin VB.Form frmFIFO
   Caption         =   "frmFIFO"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ProgressBar prg_30c
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.CommandButton cmd_314
   End
   Begin MSComctlLib.ProgressBar prg_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin Crystal.CrystalReport CrystalReport_338
   End
   Begin VB.ComboBox cbo_340
   End
   Begin VB.ComboBox cbo_344
   End
   Begin MSComctlLib.ListView lvw_350
   End
   Begin Crystal.CrystalReport CrystalReport_378
   End
End
Attribute VB_Name = "frmFIFO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmFIFO (Forms/Reports_Registers_Stock_Tax/frmFIFO.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 22)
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
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7a As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_96 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_ad5040()
    Dim sVar_28 As String
    Dim vVar_e0 As Variant
    mField_ac = ""
    mField_78 = 1
    Do
        If Me <= Me Then
            If "" <> Trim(ctl_370.Value) Then
                If ctl_370.Value <> "Y" Then
                    mField_ac = "(a.bt = '" & ctl_370.Value & "' " & "and a.tran_type = '" & _
                        Format(ctl_370.Value, "O") & "') or "
                End If
            End If
        End If
    Loop
    If gVar_18935ac = "" Then
        MsgBox "No Selection Found", 64, "Message"
    End If
    mField_ac = Trim("(a.bt = '" & ctl_370.Value & "' " & "and a.tran_type = '" & Format(ctl_370.Value, "O") & _
        "') or ")
    mField_ac = Left(Trim("(a.bt = '" & ctl_370.Value & "' " & "and a.tran_type = '" & _
        Format(ctl_370.Value, "O") & "') or "), Len(Trim("(a.bt = '" & ctl_370.Value & "' " & _
        "and a.tran_type = '" & Format(ctl_370.Value, "O") & "') or ")))
    MsgBox "Op. Bal From Master ?", 36, "Confirmation"
    CrystalReport_378.DataFiles(0) = gDataPath
    If ctl_370 <> 0 Then
        MsgBox "Month Wise CROSS TAB Report ?", 36, "Selection"
        CrystalReport_378.ReportFileName = App
        mField_74 = ""
    End If
    MsgBox "Month Wise CROSS TAB Report ?", 36, "Selection"
    CrystalReport_378.ReportFileName = App
    mField_74 = "Group Wise "
    MsgBox "Month Wise CROSS TAB Report ?", 36, "Selection"
    CrystalReport_378.ReportFileName = App
    mField_74 = "Agent Wise "
    CrystalReport_378.Value = gConStr
    CrystalReport_378.UserName = "admin"
    CrystalReport_378.Password = App & gDbPassword
    CrystalReport_378.Value = App & gDbPassword
    CrystalReport_378.Value = gCompAdr2
    CrystalReport_378.Value = gCompCity
    CrystalReport_378.Value = "mf1 = ''"
    CrystalReport_378.Value = "mf2 = ''"
    CrystalReport_378.Value = 0
    CrystalReport_378.Value = CStr(0)
    CrystalReport_378.Value = ctl_35c.Text & Format(ctl_360.Text, "dd/mm/yy") & " TO " & _
        Format(ctl_35c.Text, "dd/mm/yy") & &H521DB4
    CrystalReport_378.Value = "mAsOnData = date(" & Format(ctl_358.Text, "yyyy,m,d") & ")"
    CrystalReport_378.Value = CStr(0)
    CrystalReport_378.Value = vVar_e0
    sVar_28 = &H521E90
    Call Proc_007171b0()
    CrystalReport_378.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_ad8320()
    Dim rs_28 As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_20 As String
    Dim vVar_1c As Variant
    Call Proc_00703b80()
    mField_74 = "select * from addr"
    Call OpenRecordset(mField_70, "select * from addr")
    If gDefaultTranType = "Payment" Then
        mField_74 = "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"
    Else
        mField_74 = vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"
    End If
    mField_74 = "Select * from trantype " & "order by bt,name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from trantype " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_370.WindowTitle = 1
    ctl_370.Value = "ALL BOOK"
    ctl_370.WindowTitle = 1
    mField_7a = 1
    Do
        If rs_28!bt <> "" Then
            ctl_370.WindowTitle = ctl_370.WindowTitle
            ctl_370.Value = rs_28!bt
            If "SL" = rs_28!bt Then
                ctl_370.Value = "SALES"
            End If
            If "PU" = rs_28!bt Then
                ctl_370.Value = "PURCHASE"
            End If
            If "RE" = rs_28!bt Then
                ctl_370.Value = "RECEIPT"
            End If
            If "PA" = rs_28!bt Then
                ctl_370.Value = "PAYMENT"
            End If
            If "JV" = rs_28!bt Then
                ctl_370.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_28!bt Then
                ctl_370.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_28!bt Then
                ctl_370.Value = "DEBIT NOTE"
            End If
            If &H4F66C0 = rs_28!bt Then
                ctl_370.Value = "CASH/BANK"
            End If
            ctl_370.WindowTitle = ctl_370.WindowTitle
            ctl_370.Value = rs_28!bt
            ctl_370.Value = ("     " + rs_28!Name)
        Else
            ctl_370.WindowTitle = ctl_370.Value
            ctl_370.Value = rs_28!bt
            ctl_370.Value = ("     " + rs_28!Name)
        End If
        ctl_370.Value = rs_28!tran_type
        rs_28.MoveNext
        mField_7a = rs_28
    Loop
    ctl_370.Value = 0
    ctl_370.Value = 3525
    ctl_370.Value = 0
    mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mField_5c, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    sVar_20 = 0
    sVar_1c = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub DeleteRecord_adabb0()
    Dim rs_3c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_170 As Variant
    Dim vVar_180 As Variant
    Dim vVar_224 As Variant
    mField_74 = "delete from ldr1"
    mField_74 = "select * from ldr1"
    Call OpenRecordset(mField_4c, "select * from ldr1")
    mField_74 = "delete from ldr2"
    mField_74 = "select * from ldr2"
    Set rs_3c = New ADODB.Recordset
    Do
        If ctl_374.Value <> "Y" Then
            mField_74 = "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'")
        End If
    Loop
    mField_74 = "select * from accmst " & "where grp_flag <> 'Y' "
    Call OpenRecordset(mRs, "select * from accmst " & "where grp_flag <> 'Y' ")
    If gDefaultTranType = "Payment" Then
        mField_74 = ") "
        If ctl_35c <> 0 Then
            mField_74 = ") " & "  and a.tran_amt > a.adj_amt "
        End If
    Else
        mField_74 = vVar_170
        mField_74 = vVar_170 & "  and a.tran_amt > a.adj_amt "
    End If
    mField_74 = vVar_170 & "  and a.tran_amt > a.adj_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"
    Call OpenRecordset(mField_44, vVar_170 & "  and a.tran_amt > a.adj_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type")
    MsgBox "No Data For Listing", 64, "Message"
    mField_74 = "DELETE FROM tmpfifo"
    mField_74 = "select * from tmpfifo " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mRsAux, "select * from tmpfifo " & "order by acc_code,vchdate,vchno")
    If gDefaultTranType = "Payment" Then
        mField_74 = vVar_180
    Else
        mField_74 = "order by a.vchdate,a.vchno,a.bt,a.tran_type"
    End If
    Call OpenRecordset(mField_48, "order by a.vchdate,a.vchno,a.bt,a.tran_type")
    If gDefaultTranType = "Payment" Then
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Text, "yyyymmdd") & "' " & "group by bt2,vchno,tran_type"
    Else
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Value, "yyyymmdd") & "' " & "group by bt2,vchno,tran_type"
    End If
    Call OpenRecordset(mRsCheck, "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
        "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
        Format(ctl_358.Value, "yyyymmdd") & "' " & "group by bt2,vchno,tran_type")
    Do
        Do
            mField_74 = "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & _
                "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
                "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
                "' " & "  and tran_type = '" & ctl_35c.Text & "'"
        Loop
    Loop
    If gDefaultTranType = "Payment" Then
        mField_74 = "select acc_code,sum(tran_amt) " & "from eff " & "where dbcr = 'D' " & _
            "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and (" & _
            gVar_18935ac & ") " & "  and bt <> 'PU' " & "group by acc_code "
    Else
        mField_74 = "select acc_code,sum(tran_amt) " & "from eff " & "where dbcr = 'C' " & _
            "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and (" & _
            gVar_18935ac & ") " & "  and bt <> 'SL' " & "group by acc_code "
    End If
    mField_74 = "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code  " & "group by a.acc_code "
    Call OpenRecordset(mRsTemp, "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & _
        "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & _
        "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code ")
    mField_74 = "Select acc_code,sum(total_amt) as tamt " & "from oppayhist " & _
        "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
        "group by acc_code "
    Set mField_54 = New ADODB.Recordset
    Call OpenRecordset(mField_54, "Select acc_code,sum(total_amt) as tamt " & "from oppayhist " & _
        "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
        "group by acc_code ")
    Do
        Set mField_54 = New ADODB.Recordset
        Do
            Set mField_54 = New ADODB.Recordset
            If ctl_358.Text = "acc_code = '" & ctl_358.Text Then
                Set mField_54 = New ADODB.Recordset
            End If
        Loop
        Set mField_54 = New ADODB.Recordset
    Loop
    Do
        mField_74 = "Select acc_code,sum(total_amt) as tamt " & "from oppayhist where acc_code = '" & _
            ctl_358.Text & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & _
            "' " & "group by acc_code "
        Set mField_54 = New ADODB.Recordset
        Call OpenRecordset(mField_54, "Select acc_code,sum(total_amt) as tamt " & _
            "from oppayhist where acc_code = '" & ctl_358.Text & "' " & _
            "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
            "group by acc_code ")
        Set mField_54 = New ADODB.Recordset
    Loop
    mField_74 = "delete from tmpfifo " & "where acc_code not in (select acc_code from ldr1) " & _
        "   or bill_amt <= adj_amt"
    mField_74 = vVar_224 & "where acc_code not in (select acc_code from ldr1)"
    mField_74 = "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"
    sSqlQuery = "select a.* from billhist a, accmst b, ldr1 c "
    sSqlQuery = "where format(a.vchdate,'yyyymmdd') between '"
    sSqlQuery = "select a.*,b.op_bal,b.op_dbcr,b.acc_type  "
    sSqlQuery = "select a.*,b.op_bal,b.op_dbcr,b.acc_type "
    sSqlQuery = "where a.dbcr = 'D' "
End Sub

Private Sub DeleteRecord_ae59b0()
    Dim rs_3c As ADODB.Recordset
    Dim vVar_190 As Variant
    Dim vVar_80 As Variant
    mField_74 = "delete from ldr1"
    mField_74 = "select * from ldr1"
    Call OpenRecordset(mField_4c, "select * from ldr1")
    mField_74 = "delete from ldr2"
    mField_74 = "select * from ldr2"
    Set rs_3c = New ADODB.Recordset
    Do
        If ctl_374.Value <> "Y" Then
            mField_74 = "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'")
        End If
    Loop
    mField_74 = "select * from accmst " & "where grp_flag <> 'Y' "
    Call OpenRecordset(mRs, "select * from accmst " & "where grp_flag <> 'Y' ")
    If gDefaultTranType = "Payment" Then
        mField_74 = vVar_190
        If ctl_35c <> 0 Then
            mField_74 = vVar_190 & "  and a.tran_amt > a.adj_amt "
        End If
    Else
        mField_74 = "  and left(a.vchno,2) <> 'O-' "
        mField_74 = "  and left(a.vchno,2) <> 'O-' " & "  and a.tran_amt > a.adj_amt "
    End If
    mField_74 = "  and left(a.vchno,2) <> 'O-' " & "  and a.tran_amt > a.adj_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type"
    Call OpenRecordset(mField_44, "  and left(a.vchno,2) <> 'O-' " & "  and a.tran_amt > a.adj_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type")
    MsgBox ctl_360.Value, vVar_80, "Only Op-Bal Will Be Display (If Any)"
    mField_7c = 65535
    mField_74 = "DELETE FROM tmpfifo"
    mField_74 = "select * from tmpfifo " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mRsAux, "select * from tmpfifo " & "order by acc_code,vchdate,vchno")
    mField_74 = "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code"
    Call OpenRecordset(mField_6c, "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code")
    If gDefaultTranType = "Payment" Then
        mField_74 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type  " & "from eff a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & _
            "  and BT = 'RE'  " & "  and left(a.vchno,2) <> 'O-' " & _
            "order by a.vchdate,a.vchno,a.bt,a.tran_type"
    Else
        mField_74 = "select a.*,b.op_bal,b.op_dbcr,b.acc_type " & "from eff a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Value, "yyyymmdd") & "' and '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (b.acc_type = '01' or b.acc_type = '51') " & _
            "  and BT = 'PA'  " & "  and left(a.vchno,2) <> 'O-' " & _
            "order by a.vchdate,a.vchno,a.bt,a.tran_type"
    End If
    Call OpenRecordset(mField_48, "select a.*,b.op_bal,b.op_dbcr,b.acc_type " & _
        "from eff a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_360.Value, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and BT = 'PA'  " & _
        "  and left(a.vchno,2) <> 'O-' " & "order by a.vchdate,a.vchno,a.bt,a.tran_type")
    If gDefaultTranType = "Payment" Then
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Text, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
            "group by bt2,vchno,tran_type"
    Else
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
            "group by bt2,vchno,tran_type"
    End If
    Call OpenRecordset(mRsCheck, "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
        "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
        Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
        "group by bt2,vchno,tran_type")
    Do
        Do
            mField_74 = "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & _
                "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
                "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
                "' " & "  and tran_type = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & _
                "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & _
                "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & _
                "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type" & "'"
        Loop
    Loop
    If gDefaultTranType = "Payment" Then
        mField_74 = "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'D' " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code  " & "group by a.acc_code "
    Else
        mField_74 = "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code  " & "group by a.acc_code "
    End If
    Call OpenRecordset(mRsTemp, "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & _
        "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_358.Value, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & _
        "group by a.acc_code ")
    mField_74 = "delete from tmpfifo " & "where acc_code not in (select acc_code from ldr1) " & _
        "   or bill_amt <= adj_amt"
    mField_74 = ctl_330 & "where acc_code not in (select acc_code from ldr1)"
    mField_74 = "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"
End Sub

Private Sub DeleteRecord_af1a50()
    Dim rs_44 As ADODB.Recordset
    mField_74 = "delete from ldr1"
    mField_74 = "select * from ldr1"
    Call OpenRecordset(mField_4c, "select * from ldr1")
    mField_74 = "delete from ldr2"
    mField_74 = "select * from ldr2"
    Set rs_44 = New ADODB.Recordset
    Do
        If ctl_374.Value <> "Y" Then
            mField_74 = "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'")
        End If
    Loop
    mField_74 = "select * from accmst " & "where grp_flag <> 'Y' "
    Call OpenRecordset(mRs, "select * from accmst " & "where grp_flag <> 'Y' ")
    mField_7c = 65535
    mField_74 = "DELETE FROM tmpfifo"
    mField_74 = "select * from tmpfifo " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mRsAux, "select * from tmpfifo " & "order by acc_code,vchdate,vchno")
    mField_74 = "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code"
    Call OpenRecordset(mField_6c, "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code")
    If gDefaultTranType = "Payment" Then
        mField_74 = "select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt " & _
            "from inf a, eff b, ldr1 c, accmst d " & "where b.dbcr = 'C' " & "  and a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and (" & _
            mField_ac & ") " & "  and left(a.vchno,2) <> 'O-' " & "  and b.acc_code = c.acc_code  " & _
            "  and b.acc_code = d.acc_code  " & "  and (d.acc_type = '02' or d.acc_type = '52') " & _
            "group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code "
    Else
        mField_74 = "select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt " & _
            "from inf a, eff b, ldr1 c, accmst d " & "where b.dbcr = 'D' " & "  and a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and (" & _
            mField_ac & ") " & "  and left(a.vchno,2) <> 'O-' " & "  and b.acc_code = c.acc_code  " & _
            "  and b.acc_code = d.acc_code  " & "  and (d.acc_type = '01' or d.acc_type = '51') " & _
            "group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code "
    End If
    Call OpenRecordset(mField_44, "select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt " & _
        "from inf a, eff b, ldr1 c, accmst d " & "where b.dbcr = 'D' " & "  and a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and (" & _
        mField_ac & ") " & "  and left(a.vchno,2) <> 'O-' " & "  and b.acc_code = c.acc_code  " & _
        "  and b.acc_code = d.acc_code  " & "  and (d.acc_type = '01' or d.acc_type = '51') " & _
        "group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code ")
    MsgBox "No Bill Data For Listing" & ctl_358.Value & "Only Op-Bal Will Be Display (If Any)", 64, "Message"
    If gDefaultTranType = "Payment" Then
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Text, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
            "group by bt2,vchno,tran_type"
    Else
        mField_74 = "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
            "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
            Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
            "group by bt2,vchno,tran_type"
    End If
    Call OpenRecordset(mRsCheck, "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
        "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
        Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & _
        "group by bt2,vchno,tran_type")
    Do
        Do
            mField_74 = "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & _
                "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & _
                "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & _
                "' " & "  and tran_type = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & _
                "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & _
                "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & _
                "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type" & "'"
        Loop
    Loop
    If gDefaultTranType = "Payment" Then
        mField_74 = "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'D' " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code  " & "group by a.acc_code "
    Else
        mField_74 = "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & _
            "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code  " & "group by a.acc_code "
    End If
    Call OpenRecordset(mRsTemp, "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & _
        "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_358.Value, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & _
        "group by a.acc_code ")
    mField_74 = "delete from tmpfifo " & "where (acc_code not in (select acc_code from ldr1)) " & _
        "   or bill_amt <= adj_amt "
    mField_74 = ctl_330 & "where acc_code not in (select acc_code from ldr1)"
    mField_74 = "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"
End Sub

Private Sub QueryData_afce00()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_14 As Variant
    Dim vVar_18 As Variant
    Dim vVar_b4 As Variant
    If gVar_18931cc = 0 Then
    Else
        If gDefaultTranType = "Payment" Then
            mField_74 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
        Else
            mField_74 = vVar_18 & vVar_14 & "  and (acc_type = '01' or acc_type = '51') " & _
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
        mField_74 = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "order by name"
    Else
        mField_74 = vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name"
    End If
    Call OpenRecordset(mField_58, vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name")
    ctl_374.Value.WindowTitle = 0
    ctl_374.Value.Value = vVar_b4
    ctl_374.Value.Value = 0
    ctl_374.Value.Value = 3200
    ctl_374.Value.Value = 0
    Do
        If Not mField_58.EOF Then
            ctl_374.Value.WindowTitle = ctl_374.Value.WindowTitle
            ctl_374.Value.Value = rsTemp!grp_code
            ctl_374.Value.Value = rsTemp!Name
            ctl_374.Value.Value = ""
            mField_58.MoveNext
        End If
    Loop
    mField_74 = "select * from  AgentMst Order By Name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from  AgentMst Order By Name", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_24.EOF Then
            rs_24.MoveNext
        End If
    Loop
    sSqlQuery = "where acc_type <= '04' "
End Sub

Private Sub Proc_00afeb30()
    Dim rs_d8 As ADODB.Recordset
    Dim sVar_98 As String
    Dim sVar_a0 As String
    Dim sVar_a4 As String
    Dim sVar_a8 As String
    Dim sVar_b0 As String
    Dim sVar_bc As String
    Dim vVar_98 As Variant
    Dim vVar_a0 As Variant
    mField_74 = "select a.*,b.name,c.shortname " & "from tmpfifo a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt "
    Me = "select a.*,b.name,c.shortname " & "from tmpfifo a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & _
        " Union " & "select a.*,b.name,'OP' " & "from tmpfifo a, accmst b " & _
        "where a.acc_code = b.acc_code and a.bt = 'OP' " & "order by 13,3"
    Set rs_d8 = New ADODB.Recordset
    If rs_d8 < 0 Then
        mField_74 = "select a.*,b.name,c.shortname,d.city " & _
            "from tmpfifo a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & _
            "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code "
        mField_74 = "select a.*,b.name,c.shortname " & "from tmpfifo a, accmst b, trantype c " & _
            "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & _
            " Union " & "select a.*,b.name,'OP' " & "from tmpfifo a, accmst b " & _
            "where a.acc_code = b.acc_code and a.bt = 'OP' " & "order by 13,3" & "Union " & _
            "select a.*,b.name,'OP',d.city " & "from tmpfifo a, accmst b, addr d " & _
            "where a.acc_code = b.acc_code " & "  and a.acc_code = d.acc_code and a.bt = 'OP' " & _
            "order by 14,13,3"
        Set rs_d8 = New ADODB.Recordset
    End If
    sVar_98 = &H521E90
    Call GetPrintSetup()
    Me = vVar_98
    Do
        Call Proc_00998c10()
        Do
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a0 = "########.00"
            Call Proc_00705fd0()
            sVar_a8 = "########.00"
            Call Proc_00705fd0()
            sVar_b0 = "########.00"
            Call Proc_00705fd0()
            sVar_bc = "JV"
            Call Proc_00705fd0()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a4 = "JV"
            Call Proc_00705fd0()
        Loop
        sVar_98 = "########.00"
        Call Proc_00705fd0()
        sVar_a0 = "########.00"
        Call Proc_00705fd0()
        sVar_a8 = "########.00"
        Call Proc_00705fd0()
        sVar_b0 = "########.00"
        Call Proc_00705fd0()
        sVar_98 = "########.00"
        Call Proc_00705fd0()
        Call Proc_00998c10()
    Loop
    Do
        Do
            Call Proc_00998c10()
            Do
                If "-" = "-" = "-" Then
                    sVar_98 = "########.00"
                    Call Proc_00705fd0()
                    sVar_a0 = "########.00"
                    Call Proc_00705fd0()
                    sVar_a8 = "########.00"
                    Call Proc_00705fd0()
                    sVar_b0 = "########.00"
                    Call Proc_00705fd0()
                    sVar_bc = "JV"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a0 = "########.00"
            Call Proc_00705fd0()
            sVar_a8 = "########.00"
            Call Proc_00705fd0()
            sVar_b0 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00998c10()
        Loop
    Loop
    sVar_98 = "########.00"
    Call Proc_00705fd0()
    sVar_a0 = "########.00"
    Call Proc_00705fd0()
    sVar_a8 = "########.00"
    Call Proc_00705fd0()
    sVar_b0 = "########.00"
    Call Proc_00705fd0()
    sVar_98 = vVar_a0
    Call Proc_00705fd0()
    Do
        Do
            Call Proc_00998c10()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a0 = "########.00"
            Call Proc_00705fd0()
            sVar_a8 = "########.00"
            Call Proc_00705fd0()
        Loop
        sVar_98 = "########.00"
        Call Proc_00705fd0()
        sVar_a0 = "########.00"
        Call Proc_00705fd0()
        sVar_a8 = "########.00"
        Call Proc_00705fd0()
        If CrystalReport_338 <> 1 Then
        Else
            If CrystalReport_338 <> 1 Then
                Call Proc_00998c10()
            End If
        End If
    Loop
    sVar_98 = "########.00"
    Call Proc_00705fd0()
    sVar_a0 = "########.00"
    Call Proc_00705fd0()
    sVar_a8 = "########.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_00b06500()
    Dim rs_c8 As ADODB.Recordset
    Dim sVar_88 As String
    Dim sVar_90 As String
    Dim sVar_98 As String
    Dim sVar_a0 As String
    Dim sVar_ac As String
    Dim vVar_128 As Variant
    Dim vVar_88 As Variant
    mField_74 = "select a.*,b.name,c.shortname,d.grp_code,d.name As GNAME " & _
        "from tmpfifo a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & _
        "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & _
        "order by d.name,b.name,format(a.vchdate,'yyyymmdd')"
    Set rs_c8 = New ADODB.Recordset
    sVar_88 = &H521E90
    Call GetPrintSetup()
    Me = vVar_88
    Do
        Do
            Call Proc_00998c10()
            Do
                If (0 And vVar_128 = vVar_128) = vVar_128 Then
                    If 5 <> 1 Then
                        sVar_88 = "########.00"
                        Call Proc_00705fd0()
                        sVar_90 = "########.00"
                        Call Proc_00705fd0()
                        sVar_98 = "########.00"
                        Call Proc_00705fd0()
                        sVar_a0 = "########.00"
                        Call Proc_00705fd0()
                        sVar_ac = "JV"
                        Call Proc_00705fd0()
                    End If
                End If
            Loop
            sVar_88 = "########.00"
            Call Proc_00705fd0()
            sVar_90 = "########.00"
            Call Proc_00705fd0()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a0 = "########.00"
            Call Proc_00705fd0()
            If 5 = 1 Then
                If 5 <> 1 Then
                    Call Proc_00998c10()
                End If
            End If
        Loop
        sVar_88 = "########.00"
        Call Proc_00705fd0()
        sVar_90 = "########.00"
        Call Proc_00705fd0()
        sVar_98 = "########.00"
        Call Proc_00705fd0()
        sVar_a0 = "########.00"
        Call Proc_00705fd0()
    Loop
    sVar_88 = "########.00"
    Call Proc_00705fd0()
    sVar_90 = "########.00"
    Call Proc_00705fd0()
    sVar_98 = "########.00"
    Call Proc_00705fd0()
    sVar_a0 = "########.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_00b09930()
    Dim rs_c8 As ADODB.Recordset
    Dim sVar_88 As String
    Dim sVar_90 As String
    Dim sVar_98 As String
    Dim sVar_a0 As String
    Dim sVar_ac As String
    Dim vVar_128 As Variant
    Dim vVar_88 As Variant
    mField_74 = "select a.*,b.name,c.shortname,f.name As ANAME " & _
        "from tmpfifo a, accmst b, trantype c, pth d, ldr2 e, agentmst f " & _
        "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & " " & _
        "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and a.vchno = d.vchno " & _
        "  and d.agentcode = e.itemcode and d.agentcode = f.agentcode " & _
        "order by f.name,b.name,format(a.vchdate,'yyyymmdd')"
    Set rs_c8 = New ADODB.Recordset
    sVar_88 = &H521E90
    Call GetPrintSetup()
    Me = vVar_88
    Do
        Do
            Call Proc_00998c10()
            Do
                If (0 And vVar_128 = vVar_128) = vVar_128 Then
                    If 5 <> 1 Then
                        sVar_88 = "########.00"
                        Call Proc_00705fd0()
                        sVar_90 = "########.00"
                        Call Proc_00705fd0()
                        sVar_98 = "########.00"
                        Call Proc_00705fd0()
                        sVar_a0 = "########.00"
                        Call Proc_00705fd0()
                        sVar_ac = "JV"
                        Call Proc_00705fd0()
                    End If
                End If
            Loop
            sVar_88 = "########.00"
            Call Proc_00705fd0()
            sVar_90 = "########.00"
            Call Proc_00705fd0()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            sVar_a0 = "########.00"
            Call Proc_00705fd0()
            If 5 = 1 Then
                If 5 <> 1 Then
                    Call Proc_00998c10()
                End If
            End If
        Loop
        sVar_88 = "########.00"
        Call Proc_00705fd0()
        sVar_90 = "########.00"
        Call Proc_00705fd0()
        sVar_98 = "########.00"
        Call Proc_00705fd0()
        sVar_a0 = "########.00"
        Call Proc_00705fd0()
    Loop
    sVar_88 = "########.00"
    Call Proc_00705fd0()
    sVar_90 = "########.00"
    Call Proc_00705fd0()
    sVar_98 = "########.00"
    Call Proc_00705fd0()
    sVar_a0 = "########.00"
    Call Proc_00705fd0()
End Sub
