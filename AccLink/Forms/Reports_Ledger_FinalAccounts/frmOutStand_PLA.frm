VERSION 5.00
Begin VB.Form frmOutStand_PLA
   Caption         =   "frmOutStand_PLA"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin Crystal.CrystalReport CrystalReport_330
   End
End
Attribute VB_Name = "frmOutStand_PLA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOutStand_PLA (Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5a As Variant
Private mField_5c As Variant
Private mField_5e As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_c6bbb0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_54 As Variant
    Dim vVar_e8 As Variant
    If pArg1 = 3 Then
    Else
        mField_5c = 1
    End If
    If gVar_18935ac = "" Then
        MsgBox "No Selection Found", 64, "Message"
    Else
        If Not (mRsAux.RecordCount) Then
        Else
            If pArg1 = 2 Then
            Else
                mRsAux.Requery
                CrystalReport_330.DataFiles(0) = gDataPath
                CrystalReport_330.ReportFileName = App
                CrystalReport_330.Value = gConStr
                CrystalReport_330.UserName = "admin"
                CrystalReport_330.Password = App & gDbPassword
                CrystalReport_330.Value = vVar_54
                CrystalReport_330.Value = gCompAdr2
                CrystalReport_330.Value = gCompCity
                CrystalReport_330.Value = CStr(0)
                CrystalReport_330.Value = vVar_e8
                sVar_28 = 0x51f864
                Call Proc_007171b0()
                CrystalReport_330.Action = 1
            End If
        End If
    End If
End Sub

Private Sub QueryData_c6d380()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Call Proc_00703b80()
    If gDefaultTranType = "Payment" Then
        mField_54 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
    Else
        mField_54 = vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
    End If
    Call OpenRecordset(mRs, vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & _
        "  and sys_flag <> 'Y' " & "order by name")
    ctl_32c.WindowTitle = 0
    ctl_32c.Value = 0
    ctl_32c.Value = 3200
    ctl_32c.Value = 0
    Do
        If Not mRs.EOF Then
            ctl_32c.WindowTitle = ctl_32c.WindowTitle
            ctl_32c.Value = mRs!acc_code
            ctl_32c.Value = mRs!Name
            ctl_32c.Value = ""
            mRs.MoveNext
        End If
    Loop
    If gDefaultTranType = "Payment" Then
        mField_54 = "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"
    Else
        mField_54 = vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.WindowTitle = 1
    ctl_328.Value = "ALL BOOK"
    ctl_328.WindowTitle = 1
    mField_5a = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_328.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_328.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_328.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_328.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_328.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_328.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_328.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_328.Value = "CASH/BANK"
            End If
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = rs_2c!bt
            ctl_328.Value = ("     " + rs_2c!Name)
        Else
            ctl_328.WindowTitle = ctl_328.Value
            ctl_328.Value = rs_2c!bt
            ctl_328.Value = ("     " + rs_2c!Name)
        End If
        ctl_328.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_5a = rs_2c
    Loop
    ctl_328.Value = 0
    ctl_328.Value = 3525
    ctl_328.Value = 0
End Sub

Private Sub DeleteRecord_c6ffe0()
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_68 As Variant
    mField_54 = "DELETE FROM tmpout"
    mField_54 = "select * from ldr1"
    Call OpenRecordset(mField_4c, "select * from ldr1")
    Do
        If gCon <= gCon Then
            mField_5a = 1
        End If
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    If gDefaultTranType = "Payment" Then
        mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Text, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") "
        mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Text, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt "
    Else
        mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") "
        mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt "
    End If
    mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
        Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type"
    Call OpenRecordset(mRsTemp, "select a.* from billhist a, accmst b, ldr1 c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
        Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt " & _
        "order by a.vchdate,a.vchno,bt,a.tran_type")
    mField_5e = 65535
    mField_54 = "select * from tmpout " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mRsAux, "select * from tmpout " & "order by acc_code,vchdate,vchno")
    Do
        mField_54 = "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "' " & _
            "  and tran_type = '" & "yyyymmdd" & "' " & "order by our_vchno"
        Call OpenRecordset(mField_44, "select * " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "order by our_vchno")
    Loop
    Do
        mField_54 = vVar_68 & "' " & "  and total_amt - adj_amt > 0 "
        Call OpenRecordset(mRsTemp, vVar_68 & "' " & "  and total_amt - adj_amt > 0 ")
        mField_54 = "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac
        Call OpenRecordset(mRsCheck, "select a.* from billhist a, accmst b, ldr1 c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & _
            Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac)
        Do
            mField_54 = "' "
            Call OpenRecordset(mField_44, "' ")
        Loop
    Loop
    Me = "Select * from tmpout where tran_type = '98' and BT = 'SL'"
    Call OpenRecordset(rs_20, "Select * from tmpout where tran_type = '98' and BT = 'SL'")
    Do
        If rs_20 = 0 Then
            Me = "Select * from tmpout where tran_type = '01' and bt = 'SL' and vchno = '" & Mid(0, 1, 8) & "'"
            Set rs_24 = New ADODB.Recordset
            Call OpenRecordset(rs_24, "Select * from tmpout where tran_type = '01' and bt = 'SL' and vchno = '" & _
                Mid(0, 1, 8) & "'")
            Set rs_24 = New ADODB.Recordset
            If rs_20 = 0 Then
                Set rs_24 = New ADODB.Recordset
            Else
            End If
            Set rs_24 = New ADODB.Recordset
        End If
    Loop
    -16004 = "Select * from tmpout "
    Call OpenRecordset(rs_20, "Select * from tmpout ")
    -16004 = "update tmpout " & "set pnd_amt = bill_amt + adj_amt"
    -16004 = "delete from tmpout " & "where bt <> 'SL' " & "  or (bill_amt = 0 And adj_amt = 0 And pnd_amt = 0) "
    sSqlQuery = "delete from ldr1"
    sSqlQuery = "select * from oppayhist "
    sSqlQuery = "where acc_code = '"
    sSqlQuery = "select * from eff "
    sSqlQuery = "where (bt = 'PA' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00')) "
    sSqlQuery = "where (bt = 'RE' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00')) "
    sSqlQuery = "order by vchdate,vchno,bt,tran_type"
    sSqlQuery = "select sum(adj_amt) "
    sSqlQuery = "where our_vchno = '"
End Sub
