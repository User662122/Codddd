VERSION 5.00
Begin VB.Form frmIssueTWSEMB
   Caption         =   "frmIssueTWSEMB"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.ComboBox cbo_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.ComboBox cbo_344
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_350
   End
   Begin Crystal.CrystalReport CrystalReport_358
   End
   Begin Crystal.CrystalReport CrystalReport_35c
   End
   Begin Crystal.CrystalReport CrystalReport_360
   End
   Begin VB.ComboBox cbo_364
   End
End
Attribute VB_Name = "frmIssueTWSEMB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmIssueTWSEMB (Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm)
' SQL/ADO Procs : 21 (Total Procedures in Binary: 40)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1b4 As Variant
Private mField_1e4 As Variant
Private mField_1e8 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_8 As Variant
Private mField_84 As Variant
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
Private mField_c As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b30c80()
    If cbo_364.Value <> "" Then
        mRsTemp.MoveFirst
        cbo_330.Text = cbo_364.Value
    End If
End Sub

Private Sub Proc_00b30fa0()
    If Not ("" = Trim(cbo_364.Value)) Then
        mRsTemp.MoveFirst
        cbo_330.Text = cbo_364.Value
    End If
End Sub

Private Sub Proc_00b31460()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_360.Value)) Then
        mField_54.MoveFirst
        MsgBox "Item Name Not Found In Master", 64, "Message"
        CrystalReport_360.Value = vVar_40
    End If
End Sub

Private Sub Proc_00b31a60()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_35c.Value)) Then
        If mSql.RecordCount > 0 Then
            mSql.MoveFirst
        End If
        MsgBox "Mill Name Not Found In Master", 64, "Message"
        CrystalReport_35c.Value = vVar_40
    End If
End Sub

Private Sub QueryData_b31ff0()
    mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & "  and a.bt = 'IS' " & _
        "  and a.tran_type = '" & mField_b0 & "' "
    If CrystalReport1.Value <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & _
            "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & _
            CrystalReport1.Value & "' "
    End If
    If CrystalReport_350.Value <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & _
            "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & _
            CrystalReport1.Value & "' " & "  and a.itemcode = " & CrystalReport_350.Value & " "
    End If
    If cbo_300.Text <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & _
            "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & _
            CrystalReport1.Value & "' " & "  and a.itemcode = " & CrystalReport_350.Value & " " & _
            "  and trim(issuedocno) = '" & cbo_300.Text & "' "
    End If
    mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & "  and a.bt = 'IS' " & _
        "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & CrystalReport1.Value & "' " & _
        "  and a.itemcode = " & CrystalReport_350.Value & " " & "  and trim(issuedocno) = '" & cbo_300.Text & _
        "' " & "order by format(issuedocdate,'yyyymmdd'),issuedocno"
    Call OpenRecordset(mField_74, "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & "  and a.bt = 'IS' " & _
        "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & CrystalReport1.Value & "' " & _
        "  and a.itemcode = " & CrystalReport_350.Value & " " & "  and trim(issuedocno) = '" & cbo_300.Text & _
        "' " & "order by format(issuedocdate,'yyyymmdd'),issuedocno")
End Sub

Public Sub cmdPrint_Click()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    If ctl_33c.Value <> "INQ." Then
        CrystalReport_358.DataFiles(-36) = gDataPath & "Accurate.mdb"
        CrystalReport_358.ReportFileName = App.Path & "\Reports\IssueChallan.rpt"
        CrystalReport_358.SelectionFormula = "{IssueMst.IssueDocNo} = " & CStr(Val(cbo_330.Text))
        CrystalReport_358.Action = 1
    Else
        MsgBox "First Save this Challan", 64, "Print Message"
    End If
    sVar_30 = "cmdPrint_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00b33ed0()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_74.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "IssueDocNo = " & vVar_24
        If mRsTemp.EOF Then
            mRsTemp.MoveLast
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmIssueTWSEMB", "Proc_00b33ed0", Err.Number, Err.Description)
End Sub

Public Sub Form_KeyDown()
    Dim sVar_30 As String
    Dim vVar_b4 As Variant
    On Error GoTo ErrHandler
    If 0x1893150 = 10 Then
        If "CBOSUPP" = UCase(0) Then
            Call Proc_00708900()
        End If
    End If
    If 0x1893170 = New Object Then
        mSql.Requery
        CrystalReport_35c.Value = vVar_b4
        CrystalReport_35c.ReportFileName = "Acc_Code"
        CrystalReport1.Value = vVar_b4
        CrystalReport1.ReportFileName = "Acc_Code"
        mField_54.Requery
        CrystalReport_350.Value = vVar_b4
        CrystalReport_350.ReportFileName = "ItemCode"
        mField_5c.Requery
        CrystalReport_360.Value = vVar_b4
        CrystalReport_360.ReportFileName = "ItemCode"
    Else
        If Me = gVar_1893180 Then
            If "CBOSUPP" = UCase(CrystalReport_360) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                Else
                    If "CBOITEM" = UCase(CrystalReport_360) Then
                        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                            mField_54.Requery
                            mField_58.Requery
                            mField_5c.Requery
                            CrystalReport_360.Value = vVar_b4
                            CrystalReport_360.ReportFileName = "ItemCode"
                        Else
                            MsgBox "Do You Want To Add New Mill ?", 36, "Selection"
                            mSql.Requery
                            CrystalReport_35c.Value = vVar_b4
                            CrystalReport_35c.ReportFileName = "Acc_Code"
                            Call Proc_007074d0()
                            mRsAux.MoveFirst
                            sVar_30 = "Form_KeyDown"
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Form_Load()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_0 As Variant
    Dim vVar_4c As Variant
    Dim vVar_90 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    Call Proc_00706a40()
    Call OpenConnection()
    Me = gDefaultTranType
    sVar_28 = "Mill Issue"
    Call CheckUserFormRights()
    mField_9c = 65535
    Me = 0x4f558c
    Me = "select * from control"
    Call OpenRecordsetCon("select * from control", "select * from control", "select * from control")
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'IT-AC-IN'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = -36
        mRsAux!Series = vVar_0
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = vVar_4c Then
        mField_a4 = 65535
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'RECTRNTYPE'"
        Me = "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(vVar_4c) & "'"
        Call OpenRecordsetCon("select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'")
        If mRsCheck.RecordCount > 0 Then
            Me = 0
            If mField_a8 = "" Then
                MsgBox "BOOK Not Connect With A/c Code", 64, "Foirst Define A/c"
            End If
        Else
            MsgBox "BOOK Not Connect With A/c Code", 64, "Foirst Define A/c"
        End If
    Else
    End If
    Me = "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'")
    Me = "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo"
    Call OpenRecordsetCon("select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo")
    Me = "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"
    Call OpenRecordsetCon("select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo")
    Me = "select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"
    Call OpenRecordsetCon("select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & _
        "order by name,Acc_Code", "select * from AccMst " & "where Acc_type = '52' " & _
        "  and grp_flag <> 'Y' " & "order by name,Acc_Code", "select * from AccMst " & _
        "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code")
    CrystalReport_35c.Value = vVar_90
    CrystalReport_35c.ReportFileName = "Acc_Code"
    CrystalReport1.Value = vVar_90
    CrystalReport1.ReportFileName = "Acc_Code"
    Me = "select * from Item order by name"
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", gCon)
    CrystalReport_350.Value = vVar_90
    CrystalReport_350.ReportFileName = "ItemCode"
    Me = "select * from Item order by name"
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", "select * from Item order by name")
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", gCon)
    CrystalReport_360.Value = vVar_90
    CrystalReport_360.ReportFileName = "ItemCode"
    Me = "select * from Item order by ItemCode"
    Call OpenRecordsetCon("select * from Item order by ItemCode", "select * from Item order by ItemCode", "select * from Item order by ItemCode")
    If mRsTemp.RecordCount > 0 Then
        mRsTemp.MoveLast
    End If
    Call Proc_00705630()
    If mRsTemp.BOF = -1 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    sVar_34 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00b39300()
    If ctl_33c.Value <> "INQ." Then
        MsgBox "Last Transaction Not Ended", 64, "Exit Message"
    Else
        mRs.Close
    End If
End Sub

Public Sub Repl_Data()
    Dim sVar_38 As String
    mRs.BeginTrans
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CStr(Val(CrystalReport_360.Value))
    mField_5c!QtypcsIssue = 28
    mField_5c!QtyPcsClStock = 92
    mField_5c!QtyMtrIssue = 156
    mField_5c!QtyMtrClStock = 220
    mField_5c!cl_st = 284
    mField_5c!0x4f8ea4 = 348
    mField_5c.Update
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CrystalReport_360.Value
    mField_5c!QtypcsIssue = 444
    mField_5c!QtyPcsClStock = 492
    mField_5c!QtyMtrIssue = 540
    mField_5c!QtyMtrClStock = 588
    mField_5c!cl_st = 636
    mField_5c!0x4f8ea4 = 684
    mField_5c.Update
    Me = "select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "  and doc_no = '" & cbo_330.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_360.Value))
    Call OpenRecordsetCon("select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "' " & "  and doc_no = '" & cbo_330.Text & "' " & "  and ItemCode = " & _
        CStr(Val(CrystalReport_360.Value)), "select * from itemtrn " & "where bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_330.Text & "' " & _
        "  and ItemCode = " & CStr(Val(CrystalReport_360.Value)), "select * from itemtrn " & _
        "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_330.Text & _
        "' " & "  and ItemCode = " & CStr(Val(CrystalReport_360.Value)))
    If mField_60.RecordCount <= 0 Then
        mField_60.AddNew
    End If
    mField_60!uid = 780
    mField_60!id_no = 812
    mField_60!itemcode = 844
    mField_60!bt = 876
    mField_60!tran_type = 908
    mField_60!doc_no = 940
    mField_60!doc_date = 972
    mField_60!tran_date = 1004
    mField_60!old_bal = 1036
    mField_60!tran_qty = 1068
    mField_60!new_bal = 1116
    mField_60!acc_code = 1148
    mField_60!acc_code = 1196
    mField_60!tran_qty_nos = 1228
    mField_60.Update
    mRsTemp!issuedocno = 1292
    mRsTemp!uid = 1324
    mRsTemp!IssueDocDate = 1356
    mRsTemp!MillCode = 1388
    mRsTemp!SuppCode = 1420
    mRsTemp!itemcode = 1452
    mRsTemp!ChlnNo = 1484
    mRsTemp!ChlnDate = 1516
    mRsTemp!lotno = 1548
    mRsTemp!totPcs = 1580
    mRsTemp!totMtr = 1612
    mRsTemp!Rate = 1644
    mRsTemp!uom = 1668
    mRsTemp!uom = 1692
    mRsTemp!totAmt = 1724
    mRsTemp!Narr = 1756
    mRsTemp!op_flag = 1788
    mRsTemp!bt = 1820
    mRsTemp!tran_type = 1852
    mRsTemp!pcs = 1884
    mRsTemp.Update
    sVar_38 = "Repl_Data"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsTemp.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_330.Text = ""
    CrystalReport_35c.Value = vVar_6c
    CrystalReport_360.Value = vVar_6c
    cbo_314.Text = ""
    cbo_31c.Text = ""
    cbo_318.Text = ""
    cbo_334.Text = ""
    txt_338.Text = ""
    cbo_32c.Text = ""
    If mField_48.RecordCount > 0 Then
        mField_48.MoveFirst
    End If
    Call Proc_00707b50()
    sVar_34 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_88 As Variant
    On Error GoTo ErrHandler
    If mSql.RecordCount <= 0 Then
        MsgBox "No MILL Data Found In Master", 64, "Message"
    End If
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    If 0 = 0x1893128 Then
        Call Proc_00705d30()
    End If
    Call Proc_00705630()
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    cbo_330.Text = (0 + 1)
    0 = 0xdbba0
    mRsAux.Update
    cbo_330.Text = (0 + 1)
    cbo_330.AddItem -1
    CrystalReport_360.Value = vVar_88
    cbo_31c.Text = CStr(Val(gVar_1893260))
    cbo_318.Text = CStr(Val(gVar_1893260))
    cbo_334.Text = CStr(Val(gVar_1893260))
    CrystalReport_35c.Value = vVar_88
    sVar_30 = "Add_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00b43ac0()
    Dim sVar_24 As String
    On Error GoTo ErrHandler
    If CrystalReport_360.Value <> "" Then
        MsgBox "Select Item", 64, "Blank IemCode"
    Else
        sVar_24 = "00011000001"
        Call Proc_00706fc0()
        Call Proc_00705630()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmIssueTWSEMB", "Proc_00b43ac0", Err.Number, Err.Description)
End Sub

Public Sub Delete_Pro()
    Dim sVar_34 As String
    Dim vVar_54 As Variant
    Dim vVar_5c As Variant
    On Error GoTo ErrHandler
    If 0 > vVar_54 Then
        MsgBox "Finish Item Already Receive Against Current Issue", 64, "Message"
    End If
    MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
    mRs.BeginTrans
    If CrystalReport_360.Value <> "" Then
        MsgBox "Select Item", 64, "Blank IemCode"
    End If
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CrystalReport_360.Value
    mField_5c!QtypcsIssue = 12
    mField_5c!QtyPcsClStock = 60
    mField_5c!QtyMtrIssue = 108
    mField_5c!QtyMtrClStock = 156
    mField_5c!cl_st = 204
    mField_5c!0x4f8ea4 = 252
    mField_5c.Update
    Me = "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '99' " & "  and doc_no = '" & _
        cbo_330.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_360.Value))
    mRs.Execute mField_7c
    mRs.Execute "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_330.Text & " "
    mRsTemp.Delete
    Me = "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_330.Text)) & " "
    Call OpenRecordsetCon("select * from takadet " & "where issuedocno = " & CStr(Val(cbo_330.Text)) & _
        " ", "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_330.Text)) & _
        " ", "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_330.Text)) & " ")
    Do
        If Not mField_70.EOF Then
            mField_70!issuedocno = 332
            mField_70!SRNO = 364
            mField_70.Update
            mField_70.MoveNext
        End If
    Loop
    If CrystalReport_360 <> "" Then
        Me = "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & _
            CrystalReport_360 & "'"
        Call OpenRecordsetCon("select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & _
            "  and id_no = '" & CrystalReport_360 & "'", "select * from takadet " & _
            "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & CrystalReport_360 & _
            "'", "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & _
            "  and id_no = '" & CrystalReport_360 & "'")
        If mField_70.RecordCount <= 0 Then
            Me = "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & _
                CrystalReport_360 & "'"
        Else
            Me = "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & _
                CrystalReport_360 & "'"
        End If
        mRs.Execute mField_7c
    End If
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    If Val(cbo_330.Text) = CrystalReport_360 Then
        vVar_5c = (CrystalReport_360 - 1)
        mRsAux.Update
    End If
    If Val(cbo_330.Text) = CrystalReport_360 Then
        vVar_5c = (CrystalReport_360 - 1)
        mRsAux.Update
    End If
    Call Proc_00705d30()
    mRs.CommitTrans
    If mRsTemp.EOF = -1 Then
        If mRsTemp.RecordCount > 0 Then
            mRsTemp.MoveLast
        End If
    End If
    sVar_34 = "Delete_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Cancel_Pro()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_368, 0)
    sVar_30 = "Cancel_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Save_Pro()
    Dim sVar_30 As String
    Dim vVar_58 As Variant
    Dim vVar_dc As Variant
    On Error GoTo ErrHandler
    MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    If "" = Trim(cbo_330) Then
        MsgBox "Issue Document No cannot be blank", 64, "Message"
        cbo_330.AddItem vVar_dc
    End If
    If CrystalReport_35c.Value <> "" Then
        MsgBox "Mill cannot be blank", 64, "Message"
    End If
    If CrystalReport_360.Value <> "" Then
        MsgBox "Item cannot be blank", 64, "Message"
    End If
    Me = "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_330.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"
    Call OpenRecordsetCon("select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  And IssueDocNo = " & cbo_330.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_330.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_330.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'")
    If mField_44.BOF = -1 Then
    Else
        MsgBox "Duplicate Issue Document No Found In Master", 64, "Save Message"
        cbo_330.AddItem 0x428cb6
    End If
    mRsTemp.AddNew
    mRsTemp.Requery
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    If vVar_58 > Val(cbo_330.Text) Then
        vVar_58 = Val(cbo_330.Text)
        mRsAux.Update
    End If
    If vVar_58 > Val(cbo_330.Text) Then
        vVar_58 = Val(cbo_330.Text)
        mRsCheck.Update
    End If
    If vVar_58 > Val(cbo_330.Text) Then
        vVar_58 = Val(cbo_330.Text)
        mRsAux.Update
    End If
    If ctl_33c.Value <> "Edit" Then
        Me = "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
            "  and doc_no = '" & cbo_330.Text & "' "
        mRs.Execute mField_7c
    End If
    mRs.CommitTrans
    Call Proc_00705630()
    mRsTemp.MoveLast
    Call Proc_0070dd40(ctl_368, 0)
    sVar_30 = "Save_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00b4a8f0()
    mRsTemp.MoveFirst
End Sub

Private Sub Proc_00b4ac30()
    mRsTemp.MoveLast
End Sub

Private Sub Proc_00b4b230()
    If Not ("" = Trim(cbo_330)) Then
        If mRsTemp.RecordCount > 0 Then
            mRsTemp.MoveFirst
        End If
        mRsTemp.Find "issuedocno = " & CStr(Val(cbo_330.Text))
        If Not mRsTemp.EOF Then
            MsgBox "Issue Doc No. Allready Exist", 64, "Message"
        End If
    End If
End Sub

Public Sub FinalAmtCalc()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    cbo_31c.Text = Format$(cbo_31c, "######0.00")
    cbo_318.Text = Format$(cbo_318, "######0.00")
    txt_338.Text = CStr(Val(cbo_31c.Text))
    txt_338.Text = CStr(Val(cbo_318.Text))
    txt_338.Text = Format$(txt_338, "######0.00")
    sVar_30 = "FinalAmtCalc"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub
