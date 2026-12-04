VERSION 5.00
Begin VB.Form frmPurchaseTWS
   Caption         =   "frmPurchaseTWS"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.CommandButton cmd_318
   End
   Begin VB.Label lbl_31c
   End
   Begin VB.TextBox txt_32c
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.CommandButton cmd_354
   End
   Begin MSComctlLib.ListView lvw_358
   End
   Begin VB.Label lbl_360
   End
   Begin VB.Label lbl_364
   End
   Begin VB.ComboBox cbo_refno
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin MSComCtl2.DTPicker dtp_370
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_378
   End
   Begin VB.ComboBox cbo_37c
   End
   Begin VB.TextBox txt_384
   End
   Begin VB.TextBox txt_cl_dbcr
   End
   Begin VB.TextBox txt_cl_bal
   End
   Begin VB.TextBox txt_398
   End
   Begin VB.TextBox txt_39c
   End
   Begin MSComCtl2.DTPicker dtp_3a0
   End
   Begin VB.CommandButton cmd_3a4
   End
   Begin VB.ComboBox cbo_3a8
   End
   Begin VB.ComboBox cbo_3ac
   End
   Begin VB.ComboBox cbo_3b0
   End
   Begin VB.ComboBox cbo_3b4
   End
   Begin VB.ComboBox cbo_3b8
   End
   Begin VB.ComboBox cbo_3bc
   End
   Begin VB.ComboBox cbo_3c0
   End
   Begin VB.ComboBox cbo_3c4
   End
   Begin VB.ComboBox cbo_3c8
   End
   Begin VB.ComboBox cbo_3cc
   End
   Begin VB.ComboBox cbo_3d0
   End
   Begin VB.ComboBox cbo_3d4
   End
   Begin VB.ComboBox cbo_414
   End
   Begin VB.ComboBox cbo_418
   End
   Begin VB.CommandButton cmd_41c
   End
   Begin VB.ComboBox cbo_42c
   End
   Begin VB.CommandButton cmd_430
   End
   Begin VB.ComboBox cbo_434
   End
   Begin VB.CommandButton cmd_438
   End
   Begin VB.ComboBox cbo_43c
   End
   Begin VB.CommandButton cmd_440
   End
   Begin VB.ComboBox cbo_444
   End
   Begin VB.ComboBox cbo_448
   End
   Begin VB.ComboBox cbo_item_type
   End
   Begin VB.ComboBox cbo_450
   End
   Begin MSComCtl2.DTPicker dtp_454
   End
   Begin VB.ComboBox cbo_458
   End
   Begin MSComCtl2.DTPicker dtp_45c
   End
   Begin VB.ComboBox cbo_460
   End
   Begin VB.ComboBox cbo_item_type_464
   End
   Begin VB.ComboBox cbo_tran_amt
   End
   Begin VB.ComboBox cbo_46c
   End
   Begin VB.ComboBox cbo_470
   End
   Begin VB.ComboBox cbo_474
   End
   Begin MSComCtl2.DTPicker dtp_478
   End
   Begin VB.ComboBox cbo_47c
   End
   Begin VB.TextBox txt_tran_nos
   End
   Begin MSComctlLib.ProgressBar prg_48c
   End
   Begin VB.TextBox txt_490
   End
   Begin VB.TextBox txt_494
   End
   Begin VB.TextBox txt_Type
   End
   Begin MSComctlLib.ProgressBar prg_49c
   End
   Begin MSComctlLib.ProgressBar prg_4a4
   End
   Begin VB.TextBox txt_4a8
   End
   Begin VB.TextBox txt_4ac
   End
   Begin VB.TextBox txt_Value
   End
   Begin VB.TextBox txt_id_no
   End
   Begin VB.TextBox txt_4bc
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_4c4
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_4d4
   End
   Begin Crystal.CrystalReport CrystalReport_4e0
   End
   Begin Crystal.CrystalReport CrystalReport_4e4
   End
   Begin VB.ComboBox cbo_4e8
   End
   Begin VB.ComboBox cbo_4ec
   End
   Begin Crystal.CrystalReport CrystalReport_4f0
   End
   Begin Crystal.CrystalReport CrystalReport_4f4
   End
   Begin Crystal.CrystalReport CrystalReport_4f8
   End
   Begin VB.ComboBox cbo_4fc
   End
   Begin Crystal.CrystalReport CrystalReport_500
   End
   Begin VB.TextBox txt_51c
   End
   Begin Crystal.CrystalReport CrystalReport_520
   End
   Begin Crystal.CrystalReport CrystalReport_524
   End
   Begin Crystal.CrystalReport CrystalReport_530
   End
   Begin Crystal.CrystalReport CrystalReport_538
   End
End
Attribute VB_Name = "frmPurchaseTWS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseTWS (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm)
' SQL/ADO Procs : 57 (Total Procedures in Binary: 131)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_108 As Variant
Private mField_10c As Variant
Private mField_11c As Variant
Private mField_11e As Variant
Private mField_120 As Variant
Private mField_124 As Variant
Private mField_134 As Variant
Private mField_144 As Variant
Private mField_146 As Variant
Private mField_150 As Variant
Private mField_152 As Variant
Private mField_154 As Variant
Private mField_156 As Variant
Private mField_158 As Variant
Private mField_15c As Variant
Private mField_15e As Variant
Private mField_160 As Variant
Private mField_164 As Variant
Private mField_178 As Variant
Private mField_184 As Variant
Private mField_188 As Variant
Private mField_18c As Variant
Private mField_190 As Variant
Private mField_194 As Variant
Private mField_198 As Variant
Private mField_19c As Variant
Private mField_1a0 As Variant
Private mField_1a4 As Variant
Private mField_1b0 As Variant
Private mField_1b4 As Variant
Private mField_1b8 As Variant
Private mField_1bc As Variant
Private mField_1be As Variant
Private mField_1c0 As Variant
Private mField_1cc As Variant
Private mField_1d0 As Variant
Private mField_1d4 As Variant
Private mField_1dc As Variant
Private mField_1e0 As Variant
Private mField_1e4 As Variant
Private mField_1e6 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_1f4 As Variant
Private mField_1f8 As Variant
Private mField_1fa As Variant
Private mField_1fc As Variant
Private mField_204 As Variant
Private mField_210 As Variant
Private mField_214 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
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
Private mField_7c As Variant
Private mField_8 As Variant
Private mField_80 As Variant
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
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f4 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_f27af0()
    Dim vVar_30 As Variant
    mField_108 = CrystalReport_4f4.Value
    CrystalReport_4f4.Value = vVar_30
    CrystalReport_4f4.ReportFileName = "acc_code"
    If mField_1f4 = 0x4f52a8 Then
        CrystalReport_4f4.Value = vVar_30
    End If
End Sub

Private Sub QueryData_f27e30()
    If mField_1b8 = "Purchase" Then
        If "" = Trim(mField_4c!grp_code) Then
            mField_108 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
                "WHERE Sauda.SuppCode = '" & CrystalReport_4f4.Value & "' And Sauda.Fin ='N'"
        Else
            mField_108 = "SELECT a.SaudaDocNo, a.SaudaNo, a.SaudaDocDate, b.Name, c.Name, d.Name as ACNAME, a.Rate, a.NoOfLot, a.PurLot " & _
                "from sauda a, item b, agentMst c, accmst d " & "where a.agentcode = c.agentcode " & _
                "  and a.itemcode = b.itemcode " & "  and a.Suppcode = d.acc_code " & _
                "  and d.acc_type in ('02','52') " & "  and d.grp_code = '" & mField_4c!grp_code & "' " & _
                "order by format(saudadocdate,'yyyymmdd')"
        End If
        If mField_c8.State = 1 Then
            mField_c8.Close
        End If
        mField_c8.Open "SELECT a.SaudaDocNo, a.SaudaNo, a.SaudaDocDate, b.Name, c.Name, d.Name as ACNAME, a.Rate, a.NoOfLot, a.PurLot " & _
            "from sauda a, item b, agentMst c, accmst d " & "where a.agentcode = c.agentcode " & _
            "  and a.itemcode = b.itemcode " & "  and a.Suppcode = d.acc_code " & _
            "  and d.acc_type in ('02','52') " & "  and d.grp_code = '" & mField_4c!grp_code & "' " & _
            "order by format(saudadocdate,'yyyymmdd')", mRs, adOpenDynamic, adLockOptimistic
    Else
        mField_108 = "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & _
            "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
            "WHERE (((ReceiptMst.RecFin)='N'))"
        mField_c8.Close
        mField_c8.Open "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & _
            "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
            "WHERE (((ReceiptMst.RecFin)='N'))", mRs, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Proc_00f286b0()
    Dim vVar_40 As Variant
    If "" = Trim(CrystalReport_4f4.Value) Then
    Else
        mField_4c.MoveFirst
        MsgBox "Account Name Not Found In Master", 64, "Message"
        mSql.Find "name = '" & CrystalReport_4f4.Value & "'"
        If mSql.EOF Then
            MsgBox "Please Select A/c Name From List", 64, "Message"
        Else
            If Not (mField_64.RecordCount) Then
                mField_64.MoveFirst
                If Not mSql.EOF Then
                    CrystalReport_4f0.Value = vVar_40
                End If
            End If
            CrystalReport_4f4.Value = vVar_40
            txt_cl_bal.Text = Format(mField_4c!cl_bal, "#######0.00")
            txt_cl_dbcr.Text = IIf("C" = mField_4c!cl_dbcr, 0x51f400, 0x51f3f4)
        End If
    End If
End Sub

Private Sub Proc_00f29790()
    If dtp_478 = 0 Then
        If "-" <> Left(dtp_478.Value, 1) Then
            MsgBox "Please Select From List", 64, "Message"
        End If
    End If
End Sub

Public Sub cboAddIE_LostFocus()
    Dim sVar_34 As String
    Dim vVar_88 As Variant
    On Error GoTo ErrHandler
    ctl_518.Value = dtp_478.Value
    ctl_518.Value = CrystalReport_520.Value
    ctl_518.Value = cbo_47c.Text
    ctl_518.Value = cbo_474.Text
    ctl_518.Value = CrystalReport_520.Value
    ctl_518.Value = txt_4a8.Text
    ctl_518.Value = Left(dtp_3a0.Value, 1)
    Do
        ctl_518.Value = ctl_518.Value
    Loop
    Me = (0 - 1)
    ctl_518.WindowTitle = ((0 - 1) + 1)
    Me = ((0 - 1) + 1)
    ctl_518.WindowTitle = (((0 - 1) + 1) + 1)
    ctl_518.Value = Format(((0 - 1) + 1), "JV")
    ctl_518.Value = dtp_478.Value
    ctl_518.Value = CrystalReport_520.Value
    ctl_518.Value = cbo_47c.Text
    ctl_518.Value = cbo_474.Text
    ctl_518.Value = CrystalReport_520.Value
    ctl_518.Value = txt_4a8.Text
    ctl_518.Value = Left(dtp_3a0.Value, 1)
    CrystalReport_520.Value = vVar_88
    cbo_47c.Text = ""
    cbo_474.Text = ""
    txt_4a8.Text = ""
    sVar_34 = "cboAddIE_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f2d040()
    If " " <> Left(dtp_3a0.Value, 1) Then
        MsgBox "Pl. select from List", 64, "Message"
    End If
End Sub

Private Sub Proc_00f2d3d0()
    If Not ("" = Trim(CrystalReport_520.Value)) Then
        mField_8c.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00f2d9f0()
    If Not ("" = Trim(CrystalReport_530.Value)) Then
        mField_90.MoveFirst
        mField_90.Find "name = '" & CrystalReport_530.Value & "'"
        If mField_90.EOF Then
            MsgBox "Other Addons Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_f2dde0()
    If Not ("" = Trim(CrystalReport_4f0.Value)) Then
        If mField_1b8 = "Purchase" Then
            mField_108 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
                "WHERE Sauda.SuppCode = '" & CrystalReport_4f4.Value & _
                "' And Sauda.Fin ='N' And Sauda.AgentCode = " & CrystalReport_4f0.Value
            mField_c8.Close
            mField_c8.Open "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
                "WHERE Sauda.SuppCode = '" & CrystalReport_4f4.Value & _
                "' And Sauda.Fin ='N' And Sauda.AgentCode = " & _
                CrystalReport_4f0.Value, mRs, adOpenDynamic, adLockOptimistic
        End If
    End If
End Sub

Private Sub Proc_00f2e1d0()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_4f0.Value)) Then
        If mField_64.RecordCount > 0 Then
            mField_64.MoveFirst
            MsgBox "Agent Not Found", 64, "Message"
            CrystalReport_4f0.Value = vVar_40
        End If
    End If
End Sub

Private Sub Proc_00f2e8d0()
    If mField_1e6 = -1 Then
        mField_1f8 = 1
        Do
            If Me <= Me Then
                txt_51c.Value = mField_54!acc_code
            End If
        Loop
    End If
End Sub

Private Sub Proc_00f2ec20()
    Dim vVar_40 As Variant
    mField_54.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    CrystalReport_4e4.Value = vVar_40
    mField_1e8 = "Please Select A/c Name From Selection List"
End Sub

Private Sub Proc_00f2f4e0()
    Dim vVar_5c As Variant
    If gVar_1893274 = 0 Then
        If "" = Trim(CrystalReport_524) Then
            If CrystalReport_524.Value <> 0 Then
                If mField_1bc = 0 Then
                    ctl_504.WindowTitle = 1
                Else
                    Call Proc_0070dd40(ctl_348, 4)
                    If "N" = mField_7c!item_type Then
                        cbo_item_type_464.Text = "0.00"
                        cbo_460.Text = "1.00"
                        cbo_470.Text = "1.00"
                        dtp_45c.Value = 4
                        cbo_43c.Text = "0.00"
                        cbo_444.Text = "0.00"
                        cbo_448.Text = "0.00"
                        cbo_46c.Text = "0.00"
                        cbo_item_type.AddItem vVar_5c
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_f2fa60()
    If Not ("" = Trim(CrystalReport_524.Value)) Then
        MsgBox "Item Not Found In Master", 64, "Message"
        If "" <> Trim(mField_158) Then
            If mField_158 <> "Item Not Found In Master" Then
                MsgBox "Privious Item A/c Not Match With Currwnt A/c" & Trim(mField_158) & _
                    "Do You Want To Continue ? ", 36, "A/c Mismatch"
                If MsgBox "Privious Item A/c Not Match With Currwnt A/c" & Trim(mField_158) & "Do You Want To Continue ? ", 36, "A/c Mismatch" <> 7 Then
                Else
                    mField_108 = "select * from catmast where catno = "
                    Call OpenRecordsetCon(mField_e0, "select * from catmast where catno = ", gCon)
                End If
            End If
        End If
    End If
End Sub

Private Sub PrintReport_f30e80()
    Dim vVar_30 As Variant
    CrystalReport_4f4.Value = vVar_30
    CrystalReport_4f4.ReportFileName = "acc_code"
End Sub

Private Sub PrintReport_f31150()
    Dim vVar_50 As Variant
    If "" = Trim(dtp_370.Value) Then
    Else
        mField_108 = CrystalReport_4f4.Value
        CrystalReport_4f4.Value = vVar_50
        CrystalReport_4f4.ReportFileName = "acc_code"
        If mField_1f4 = 0x4f52a8 Then
            CrystalReport_4f4.Value = vVar_50
        End If
    End If
End Sub

Private Sub Proc_00f31600()
    Dim vVar_3c As Variant
    If mField_1e6 = -1 Then
        mField_54.MoveFirst
        CrystalReport_4e4.Value = vVar_3c
    End If
End Sub

Public Sub cboTranType_Validate()
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    On Error GoTo ErrHandler
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & CrystalReport_500.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        If mField_1e6 = -1 Then
            If "" = vVar_40 Then
                MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
            Else
                Me = vVar_40
                If mField_1b0 = 0x4f792c Then
                    vVar_40.Text = "Rate"
                Else
                    vVar_40.Text = 0x503568
                End If
                ctl_518.Value = vVar_40.Text
                sVar_30 = "cboTranType_Validate"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cboTranTypeFind_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    On Error GoTo ErrHandler
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & CrystalReport_538.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        Me = vVar_40
        If mField_1b0 = 0x4f792c Then
            vVar_40.Text = "Rate"
        Else
            vVar_40.Text = 0x503568
        End If
        ctl_518.Value = vVar_40.Text
        If mField_1b8 = "Purchase" Then
            Me = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
                vVar_40 & "' " & _
                "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & _
                "order by bt,tran_type,vchno"
        Else
            Me = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
                vVar_40 & "' " & "order by bt,tran_type,vchno"
        End If
        Set rs_3c = New ADODB.Recordset
        mField_70.Open mField_108, 28, adOpenDynamic, adLockOptimistic
        sVar_30 = "cboTranTypeFind_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f346d0()
    If ctl_528.Value = 0 Then
        If Not ("" = Trim(CrystalReport_524.Value)) Then
            mField_84.MoveFirst
            MsgBox "Unit Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00f34c50()
    Dim vVar_94 As Variant
    If "" = Trim(ctl_534) Then
        CrystalReport_538.Value = vVar_94
    Else
        mField_6c.Find "tran_type = '" & ctl_534!tran_type & "'"
        mField_6c.Find "vchno = '" & ctl_534.Value & "'"
        If mField_6c.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
        CrystalReport_538.Value = vVar_94
        ctl_504.WindowTitle = 0
        Call Proc_0070dd40(ctl_348, 0)
    End If
End Sub

Private Sub QueryData_f357d0()
    mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport1.Value <> "" Then
        mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' "
    End If
    If CrystalReport_4d4.Value <> "" Then
        mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_4d4.Value & "' "
    End If
    If cbo_300.Text <> "" Then
        mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_4d4.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' "
    End If
    If cbo_308.Text <> "" Then
        mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_4d4.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' " & _
            "  and trim(refno) = '" & cbo_308.Text & "' "
    End If
    mField_108 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_4d4.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' " & _
        "  and trim(refno) = '" & cbo_308.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_dc, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_4d4.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' " & _
        "  and trim(refno) = '" & cbo_308.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Public Sub cmdPrintBill_Click()
    Dim sVar_38 As String
    Dim vVar_4c As Variant
    Dim vVar_7c As Variant
    On Error GoTo ErrHandler
    If mField_1f4 <> "INQ." Then
    Else
        CrystalReport_4e0.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport_4e0.ReportFileName = App.Path & "\Reports\Bill.rpt"
        CrystalReport_4e0.Value = gConStr
        CrystalReport_4e0.UserName = "admin"
        CrystalReport_4e0.Password = App.Path & "\Reports\Bill.rpt" & gDbPassword
        CrystalReport_4e0.WindowState = 2
        CrystalReport_4e0.Value = vVar_7c
        CrystalReport_4e0.Value = vVar_4c
        CrystalReport_4e0.Value = vVar_7c
        CrystalReport_4e0.Action = 1
        sVar_38 = "cmdPrintBill_Click"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f37f90()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_dc.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
            Call Proc_0070dd40(ctl_348, 0)
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "Proc_00f37f90", Err.Number, Err.Description)
End Sub

Private Sub Proc_00f38cf0()
    cbo_42c.AddItem Me
    ctl_508.WindowTitle = ctl_508.WindowTitle
    ctl_508.Value = CStr(mField_f8)
    ctl_508.Value = CStr(ctl_508.Value)
    ctl_508.Value = cbo_42c.Text
    cbo_42c.Text = ""
    cbo_42c.AddItem ctl_508
End Sub

Private Sub Proc_00f39330()
    Dim vVar_108 As Variant
    If mField_1f4 <> "INQ." Then
        txt_32c.Text = CStr(0)
        txt_330.Text = CStr(0)
        txt_334.Text = CStr(0)
        Do
            If ctl_4dc.Value <> txt_338.Text Then
                ctl_4dc.Value = "C"
            End If
        Loop
        Do
            If 1 <= 0 Then
                ctl_4dc.WindowTitle = ctl_4dc.WindowTitle
                ctl_4dc.Value = ctl_4d8.Value
                txt_32c.Text = Format(Val(ctl_4d8.Value), "###0.000")
                txt_330.Text = Format(Val(ctl_4d8.Value), "###0.000")
                txt_334.Text = Format(Val(ctl_4d8.Value), "###0.000")
            End If
        Loop
    End If
    txt_340.Text = Format(Val(txt_330.Text), "###0.000")
    cbo_470.Text = txt_32c.Text
    cbo_470.AddItem vVar_108
End Sub

Private Sub PrintReport_f3c580(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_ac As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    Else
    End If
    If 0x1893150 = 0 Then
        If "CBOITEM" = UCase("") Then
            mField_7c.MoveFirst
        End If
        If "CBOADDNAME" = UCase(CrystalReport_524!Name) Then
            mField_8c.MoveFirst
        End If
        Call Proc_00708900()
    End If
    If 0x1893170 = 9 Then
        mField_108 = CrystalReport_4f4.Value
        mField_4c.Requery
        mSql.Requery
        mField_58.Requery
        mField_48.Requery
        mRsCheck.Requery
        CrystalReport_4f4.Value = vVar_ac
        CrystalReport_4f4.ReportFileName = "acc_code"
        CrystalReport_4f4.Value = vVar_ac
        mField_108 = CrystalReport_520.Value
        mField_8c.Requery
        CrystalReport_520.Value = vVar_ac
        CrystalReport_520.ReportFileName = "addons"
        CrystalReport_520.Value = vVar_ac
        mField_108 = CrystalReport_4f8.Value
        mField_88.Requery
        CrystalReport_4f8.Value = vVar_ac
        CrystalReport_4f8.ReportFileName = "TaxCode"
        CrystalReport_4f8.Value = vVar_ac
        mField_108 = ctl_528.Value
        mField_84.Requery
        ctl_528.ReportFileName = "Unit"
        mField_108 = CrystalReport_524.Value
        mField_7c.Requery
        CrystalReport_524.Value = vVar_ac
        CrystalReport_524.ReportFileName = "Itemcode"
        CrystalReport_524.Value = vVar_ac
        mField_108 = CrystalReport_4f0.Value
        mField_64.Requery
        CrystalReport_4f0.Value = vVar_ac
        CrystalReport_4f0.ReportFileName = "Agentcode"
        CrystalReport_4f0.Value = vVar_ac
    End If
    If CrystalReport_4f0 = gVar_1893180 Then
        If "CBOBOOKAC" = UCase("acc_code = '" & IIf(0, CrystalReport_520!acc_code, mField_8c!acc_code_sl)) Then
            MsgBox "Do You Want To Add New Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                Call Proc_00708900()
            Else
                If "CBOADDNAME" = UCase(New Object) Then
                    MsgBox "Do You Want To Add New Addons ?", 36, "Selection"
                    If MsgBox "Do You Want To Add New Addons ?", 36, "Selection" <> 6 Then
                        mField_8c.Requery
                        CrystalReport_520.Value = vVar_ac
                        Do
                            CrystalReport_520.ReportFileName = "addons"
                            If "CBOTAXCODE" = UCase(0) Then
                                MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection"
                                mField_88.Requery
                                CrystalReport_4f8.Value = vVar_ac
                            End If
                        Loop
                    End If
                    If "CBOUNIT" = UCase(0) Then
                        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
                        mField_84.Requery
                    End If
                    If "CBOITEM" = UCase(0) Then
                        mField_1bc = 65535
                        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                        Call Proc_00708900()
                        mField_7c.Requery
                        CrystalReport_524.Value = vVar_ac
                    End If
                    If "CBOAGENT" = UCase(0) Then
                        MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
                        mField_64.Requery
                        CrystalReport_4f0.Value = vVar_ac
                    End If
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                        mField_1bc = 65535
                        Call Proc_007074d0()
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                    End If
                End If
            End If
        End If
    End If
End Sub

Public Sub Form_Load()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_24 As Variant
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    Dim vVar_5c As Variant
    Dim vVar_dc As Variant
    Dim vVar_e4 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = ""
    If mField_1b0 = 0x4f792c Then
        vVar_40.Text = "Rate"
    End If
    Me = gDefaultTranType
    If mField_1b8 = "Sales" Then
        sVar_24 = "Sales"
        Call CheckUserFormRights()
    Else
        sVar_24 = "Purchase"
        Call CheckUserFormRights()
    End If
    mField_154 = 65535
    txt_39c.Text = IIf(0, 0x51f3f4, 0x51f400)
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_108, mField_1b8 & "  Maintanence - Dress", 6, vVar_24
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'IT-AC-IN'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = 0x428cb6
        mRsAux!Series = 0
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = vVar_40 Then
        mField_1e6 = 65535
    Else
    End If
    Me = ""
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'EXCPLA'"
    If Not mRsAux.EOF Then
        Me = vVar_40 & Format(vVar_48, "000000000")
    End If
    Me = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no < '9000000000' " & _
        "order by bt,tran_type,vchno"
    If mField_1b8 = "Purchase" Then
        Me = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and id_no < '9000000000' " & _
            "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & _
            "order by bt,tran_type,vchno"
    Else
    End If
    Set rs_3c = New ADODB.Recordset
    mField_6c.Open mField_108, 0, adOpenUnspecified, 0
    Me = "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_108, vVar_e4, vVar_dc, prg_4a4
    Me = "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_108, lbl_360, lbl_364, adLockUnspecified
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_108, 120, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_48.Open mField_108, 152, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & _
        "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_58.Open mField_108, 184, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where acc_type = '" & IIf(0, "01", "02") & "' " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mSql.Open mField_108, 216, adOpenDynamic, adLockOptimistic
    If Not mSql.EOF Then
        CrystalReport_4f4.Value = vVar_dc
        CrystalReport_4f4.ReportFileName = "acc_code"
        CrystalReport_4f4.Value = vVar_dc
        mSql.MoveFirst
    End If
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_4c.Open mField_108, vVar_e4, vVar_dc, "acc_code"
    If mField_1e6 = -1 Then
        Me = "Select * from accmst " & "where final_grp = '" & IIf(0, "A000000004", "A000000003") & "' " & _
            "  and grp_flag <> 'Y' " & "order by name"
        Set rs_3c = New ADODB.Recordset
        mField_54.Open mField_108, vVar_dc, adOpenDynamic, adLockOptimistic
        CrystalReport_4e4.Value = vVar_dc
        CrystalReport_4e4.ReportFileName = "Acc_code"
    Else
    End If
    Me = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_108, -1, adOpenStatic, 8
    CrystalReport_500.Value = vVar_dc
    CrystalReport_500.ReportFileName = 0x4f783c
    If mRsTemp.RecordCount = 1 Then
        CrystalReport_500.Value = vVar_5c
    End If
    CrystalReport_538.Value = vVar_dc
    CrystalReport_538.ReportFileName = 0x4f783c
    CrystalReport1.Value = vVar_dc
    CrystalReport1.ReportFileName = "tran_type"
    CrystalReport_4d4.Value = vVar_dc
    CrystalReport_4d4.ReportFileName = "Acc_code"
    Me = "select * from item order by name"
    Call OpenRecordsetCon("select * from item order by name", "select * from item order by name", gCon)
    CrystalReport_524.Value = vVar_dc
    CrystalReport_524.ReportFileName = "Itemcode"
    CrystalReport_524.Value = vVar_dc
    Me = "select * from agentmst order by name"
    Call OpenRecordsetCon("select * from agentmst order by name", "select * from agentmst order by name", gCon)
    CrystalReport_4f0.Value = vVar_dc
    CrystalReport_4f0.ReportFileName = "Agentcode"
    Me = "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon("select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by doc_no,tran_type", "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by doc_no,tran_type", "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by doc_no,tran_type")
    Me = "select * from unitmst order by Unit"
    Call OpenRecordsetCon("select * from unitmst order by Unit", "select * from unitmst order by Unit", gCon)
    Me = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon("select * from taxcode order by taxcode", "select * from taxcode order by taxcode", gCon)
    CrystalReport_4f8.Value = vVar_dc
    CrystalReport_4f8.ReportFileName = "taxcode"
    CrystalReport_4f8.Value = vVar_dc
    Me = "select * from AddOns order by disp_sr"
    Call OpenRecordsetCon("select * from AddOns order by disp_sr", "select * from AddOns order by disp_sr", gCon)
    Me = "select * from AddOns order by name"
    Call OpenRecordsetCon("select * from AddOns order by name", "select * from AddOns order by name", gCon)
    CrystalReport_520.Value = vVar_dc
    CrystalReport_520.ReportFileName = "addons"
    CrystalReport_520.Value = vVar_dc
    Me = "select * from AddOns1 order by name"
    Call OpenRecordsetCon("select * from AddOns1 order by name", "select * from AddOns1 order by name", gCon)
    CrystalReport_530.Value = vVar_dc
    CrystalReport_530.ReportFileName = "addons"
    CrystalReport_530.Value = vVar_dc
    Me = "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_94.Open mField_108, vVar_e4, vVar_dc, "addons"
    Me = "Select * from PTHL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_98.Open mField_108, "addons", "Name", vVar_dc
    Me = "Select * from PTHL1 " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_a4.Open mField_108, vVar_dc, "Unit", vVar_dc
    Me = "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_9c.Open mField_108, vVar_dc, "Itemcode", vVar_dc
    Me = "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & IIf(0, "PU", "SL") & "' "
    Call OpenRecordsetCon("select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        IIf(0, "PU", "SL") & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        IIf(0, "PU", "SL") & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        IIf(0, "PU", "SL") & "' ")
    If mField_b4.RecordCount <= 0 Then
        ctl_504.Value = 0
    End If
    If mField_1b8 = "Purchase" Then
        ctl_504.Value = 0
    End If
    If mField_1b8 = "Purchase" Then
        Me = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
            "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
            "WHERE Sauda.Fin ='N'"
        Set rs_3c = New ADODB.Recordset
        mField_c8.Open mField_108, 320, adOpenDynamic, adLockOptimistic
    Else
        Me = "SELECT * " & "FROM DesignMst"
        Set rs_3c = New ADODB.Recordset
        mField_c8.Open mField_108, 356, adOpenDynamic, adLockOptimistic
    End If
    Me = "SELECT * from Sauda"
    Set rs_3c = New ADODB.Recordset
    mField_cc.Open mField_108, 392, adOpenDynamic, adLockOptimistic
    Me = "SELECT * from PurTakaDet"
    Set rs_3c = New ADODB.Recordset
    mField_d4.Open mField_108, 424, adOpenDynamic, adLockOptimistic
    Me = "SELECT * from DesignTaka"
    Set rs_3c = New ADODB.Recordset
    mField_d8.Open mField_108, 456, adOpenDynamic, adLockOptimistic
    cbo_4ec.Value = 0
    cbo_4ec.Value = 850
    cbo_4ec.Value = 870
    cbo_4ec.Value = 1770
    cbo_4ec.Value = 735
    ctl_508.Value = 0
    ctl_508.Value = 750
    ctl_508.Value = 990
    If mField_6c.RecordCount > 0 Then
        mField_6c.MoveLast
    End If
    Me = "INQ."
    Call Proc_00705630()
    If mField_6c.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    Me = 0
    mField_146 = 65535
    If -1 = 0x1893138 Then
        CrystalReport_538.Value = vVar_dc
    End If
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f47ff0()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "Proc_00f47ff0", Err.Number, Err.Description)
End Sub

Public Sub msfAdj_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    On Error GoTo ErrHandler
    If mField_1f4 = "INQ." Then
    Else
        If mField_11c = 1 Then
        Else
            mField_11c = 1
            mField_1fc = ctl_518
            dtp_478.Value = ctl_518.Value
            CrystalReport_520.Value = vVar_68
            cbo_47c.Text = ctl_518.Value
            cbo_474.Text = ctl_518.Value
            If ctl_518.Value <> 0x502458 Then
                dtp_3a0.Value = "I - Inclusive"
            Else
                dtp_3a0.Value = "E - Exclusive"
            End If
            txt_4a8.Text = ctl_518.Value
            If ctl_518.Value <> 0x502458 Then
                dtp_3a0.Value = "I - Inclusive"
            Else
                dtp_3a0.Value = "E - Exclusive"
            End If
        End If
        sVar_44 = "msfAdj_DblClick"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdj_LeaveCell()
    Dim sVar_54 As String
    On Error GoTo ErrHandler
    mField_1f8 = 1
    Do
        If 0x4f9a8c = Left(ctl_518.Value, 1) Then
            If mField_1b0 = 0x4f792c Then
                ctl_518.Value = Left(ctl_518.Value, 1)
            Else
                ctl_518.Value = Left(ctl_518.Value, 1)
            End If
        Else
            If "-" = Left(ctl_518.Value, 1) Then
                If mField_1b0 = 0x4f792c Then
                    ctl_518.Value = Left(ctl_518.Value, 1)
                Else
                    ctl_518.Value = Left(ctl_518.Value, 1)
                End If
            End If
        End If
    Loop
    If mField_1f4 = "Edit" Then
        If txt_51c.WindowTitle <> 1 Then
            If txt_51c.WindowTitle <> 2 Then
                mField_188 = 0x3ff00000
                mField_1f8 = 1
                Do
                    If 0x4f8dd4 = Left(txt_51c.Value, 1) Then
                        txt_51c.Value = CStr(Val(ctl_518.Value))
                    Else
                        txt_51c.Value = CStr(0)
                    End If
                Loop
            Else
                txt_51c.Value = txt_51c.Value
                If 0x4f8dd4 = Left(txt_51c.Value, 1) Then
                    txt_51c.Value = CStr(0)
                Else
                    txt_51c.Value = CStr(0)
                End If
            End If
        End If
    End If
    txt_Value.Text = "0.00"
    mField_1f8 = 1
    Do
        txt_Value.Text = Format(0, "######0.00")
    Loop
    sVar_54 = "msfAdj_LeaveCell"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdj1_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    On Error GoTo ErrHandler
    If mField_1f4 = "INQ." Then
    Else
        If mField_11c = 1 Then
        Else
            mField_11c = 1
            mField_120 = ctl_52c
            dtp_454.Value = ctl_52c.Value
            CrystalReport_530.Value = vVar_68
            cbo_450.Text = ctl_52c.Value
            cbo_458.Text = ctl_52c.Value
        End If
        sVar_44 = "msfAdj1_Click"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfLine_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    Dim vVar_98 As Variant
    On Error GoTo ErrHandler
    Me = 1
    mField_11e = txt_51c
    If "" = Trim(txt_51c.Value) Then
    Else
        CrystalReport_524.Value = vVar_68
        cbo_470.Text = txt_51c.Value
        cbo_460.Text = txt_51c.Value
        cbo_item_type_464.Text = txt_51c.Value
        If "" = Trim(txt_51c.Value) Then
            dtp_45c.Value = "Qty."
        Else
            dtp_45c.Value = txt_51c.Value
        End If
        cbo_46c.Text = txt_51c.Value
        cbo_item_type.Text = txt_51c.Value
        cbo_448.Text = txt_51c.Value
        cbo_444.Text = txt_51c.Value
        cbo_43c.Text = txt_51c.Value
        cbo_434.Text = txt_51c.Value
        txt_4ac.Text = txt_51c.Value
        CrystalReport_524.Value = vVar_98
        sVar_44 = "msfLine_Click"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f50ef0()
    Dim vVar_a0 As Variant
    If mField_152 = 0 Then
        If mField_5c.RecordCount <= 0 Then
        Else
            cbo_378.Text = cbo_4fc.Value
            cbo_378.AddItem vVar_a0
            mField_152 = 1
        End If
    End If
End Sub

Public Sub msfTaka_KeyDown(ByRef pArg1 As Variant)
    Dim sVar_34 As String
    On Error GoTo ErrHandler
    If ctl_4d8.Value <> 2 Then
        ctl_4d8.Value = Format(Val(ctl_4d8.Value), "####0.000")
        ctl_4d8.Value = CStr(0)
        ctl_4d8.Value = Format(Val(ctl_4d8.Value), "###0.000")
        ctl_4d8.Value = CStr(0)
    End If
    If pArg1 = 13 Then
        If ctl_4d8.Value <> 2 Then
            If ctl_4d8.Value <> ctl_4d8.WindowTitle Then
            Else
                txt_32c.Text = CStr(0)
                txt_330.Text = CStr(0)
                txt_334.Text = CStr(0)
                Do
                    txt_32c.Text = Format(Val(txt_32c.Text), "###0.000")
                    txt_330.Text = Format(Val(txt_330.Text), "###0.000")
                    txt_334.Text = Format(Val(txt_334.Text), "###0.000")
                Loop
                txt_340.Text = Format(Val(txt_330.Text), "###0.000")
                sVar_34 = "msfTaka_KeyDown"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub sstSel_Click()
    Dim sVar_5c As String
    Dim vVar_3c As Variant
    On Error GoTo ErrHandler
    mField_144 = 1
    ctl_510.WindowTitle = 2
    ctl_510.Value = "Gross Amount"
    ctl_510.Value = Format(Val(txt_Value.Text), "#######0.00")
    Do
        ctl_510.WindowTitle = ctl_518.WindowTitle
        If ctl_518.Value <> "+ Add" Then
            ctl_510.Value = ctl_518.Value
        Else
            ctl_510.Value = ctl_518.Value
        End If
        ctl_510.Value = ctl_518.Value
    Loop
    Do
        If "" <> Trim(ctl_52c.Value) Then
            ctl_510.WindowTitle = ctl_52c.Value
            If ctl_52c.Value <> "+ Add" Then
                ctl_510.Value = ctl_52c.Value
            Else
                ctl_510.Value = ctl_52c.Value
            End If
            ctl_510.Value = ctl_52c.Value
        End If
    Loop
    ctl_510.WindowTitle = 8
    ctl_510.Value = "Net Amount"
    ctl_510.Value = Format(((((Val(txt_Value.Text) + Val(ctl_510.Value)) - Val(ctl_510.Value)) + ctl_510.Value) - ctl_510.Value), "#######0.00")
    ctl_514.WindowTitle = 5
    ctl_514.Value = "Gross Amount"
    ctl_514.Value = Format(Val(txt_Value.Text), "#######0.00")
    ctl_514.Value = "Total Add"
    ctl_514.Value = Format(((0 + Val(ctl_510.Value)) + ctl_510.Value), "#######0.00")
    ctl_514.Value = "Total Less"
    ctl_514.Value = Format(vVar_3c, "#######0.00")
    ctl_514.Value = "Net Amount"
    ctl_514.Value = Format(((((Val(txt_Value.Text) + Val(ctl_510.Value)) - Val(ctl_510.Value)) + ctl_510.Value) - ctl_510.Value), "#######0.00")
    txt_398.Text = Format(((((Val(txt_Value.Text) + Val(ctl_510.Value)) - Val(ctl_510.Value)) + ctl_510.Value) - ctl_510.Value), "#######0.00")
    sVar_5c = "sstSel_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtAddal1_Lostfocus()
    Dim sVar_34 As String
    Dim vVar_98 As Variant
    On Error GoTo ErrHandler
    If mField_11c = 1 Then
        ctl_52c.Value = dtp_454.Value
        ctl_52c.Value = CrystalReport_530.Value
        ctl_52c.Value = cbo_450.Text
        ctl_52c.Value = cbo_458.Text
        ctl_52c.Value = CrystalReport_530.Value
        Do
            ctl_52c.Value = ctl_52c.Value
        Loop
        ctl_52c.WindowTitle = 8
    Else
        ctl_52c.WindowTitle = 0
        ctl_52c.Value = Format(0, "JV")
        ctl_52c.Value = dtp_454.Value
        ctl_52c.Value = CrystalReport_530.Value
        ctl_52c.Value = cbo_450.Text
        ctl_52c.Value = cbo_458.Text
        ctl_52c.Value = CrystalReport_530.Value
    End If
    CrystalReport_530.Value = vVar_98
    cbo_450.Text = ""
    cbo_458.Text = ""
    txt_Type.Text = "0.00"
    Do
        If "" <> Trim(ctl_52c.Value) Then
            If 0x4f9a8c = Left(Trim(ctl_52c.Value), 1) Then
                txt_Type.Text = CStr(Val(cbo_458.Text))
            Else
                txt_Type.Text = CStr(Val(ctl_52c.Value))
            End If
        End If
    Loop
    txt_Type.Text = Format(Val(txt_Type.Text), "#####0.00")
    sVar_34 = "txtAddal1_Lostfocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f5e9e0()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_37c)) Then
        If mField_1f4 = "Edit" Then
            mField_6c.Find "id_no = '" & cbo_37c.Text & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_1f4 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub QueryData_f5f330()
    Dim vVar_68 As Variant
    On Error GoTo ErrHandler
    txt_33c.Text = CStr(mField_1dc)
    txt_338.Text = CStr(txt_51c.WindowTitle)
    ctl_4d8.Value = 0x543560
    ctl_4d8.Value = "Meters"
    ctl_4d8.Value = "Weigki Kgs"
    ctl_4d8.Value = "Wgt. Veri."
    ctl_4d8.Value = "Item-Line"
    ctl_4d8.Value = "Weight/Mtr"
    ctl_4d8.Value = 800
    ctl_4d8.Value = 1200
    ctl_4d8.Value = 0
    ctl_4d8.Value = 1200
    ctl_4d8.WindowTitle = 0
    mField_1f8 = 1
    Do
        ctl_4d8.Value = Format(0, "JV")
        ctl_4d8.Value = CStr(0)
        ctl_4d8.Value = txt_338.Text
    Loop
    Me = "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & "  and id_no = '" & _
        cbo_37c.Text & "' " & "order by line"
    Call OpenRecordsetCon("select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and id_no = '" & cbo_37c.Text & "' " & "order by line", "select *  from takadet " & _
        "where bt = '" & CrystalReport_500.Value & "' " & "  and id_no = '" & cbo_37c.Text & "' " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and id_no = '" & cbo_37c.Text & "' " & "order by line")
    Do
        If Not mField_f0.EOF Then
            If mField_1f8 <> ctl_4d8.WindowTitle Then
                ctl_4d8.Value = Format(cbo_37c, "####0.00")
                ctl_4d8.Value = Format(0, "####0.000")
                ctl_4d8.Value = Format(Val(ctl_4d8.Value), "####0.000")
                If 0 > 0 Then
                    ctl_4d8.Value = Format((0 / vVar_68), "###0.000")
                End If
            End If
            mField_f0.MoveNext
        End If
    Loop
    txt_338.Text = CStr(txt_51c.Value)
    Me = "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & "  and id_no = '" & _
        cbo_37c.Text & "' " & "  and line_no = " & CStr(Val(txt_338.Text)) & " " & "order by line"
    Call OpenRecordsetCon("select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and id_no = '" & cbo_37c.Text & "' " & "  and line_no = " & CStr(Val(txt_338.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and id_no = '" & cbo_37c.Text & "' " & "  and line_no = " & CStr(Val(txt_338.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and id_no = '" & cbo_37c.Text & "' " & "  and line_no = " & CStr(Val(txt_338.Text)) & " " & _
        "order by line")
    ctl_4d8.Value = 0x543560
    ctl_4d8.Value = "Meters"
    ctl_4d8.Value = "Weigki Kgs"
    ctl_4d8.Value = "Wgt. Veri."
    ctl_4d8.Value = "Item-Line"
    ctl_4d8.Value = "Weight/Mtr"
    ctl_4d8.Value = 800
    ctl_4d8.Value = 1200
    ctl_4d8.Value = 0
    ctl_4d8.Value = 1200
    ctl_4d8.WindowTitle = 0
    Do
        If Not mField_f0.EOF Then
            If mField_1f8 <= mField_f0.RecordCount Then
                ctl_4d8.Value = Format("select *  from takadet " & "where bt = '" & CrystalReport_500.Value & _
                    "' " & "  and id_no = '" & cbo_37c.Text & "' " & "  and line_no = " & _
                    CStr(Val(txt_338.Text)) & " " & "order by line", "JV")
                ctl_4d8.Value = Format(cbo_37c, "####0.00")
                ctl_4d8.Value = Format(0, "####0.000")
                ctl_4d8.Value = Format(Val(ctl_4d8.Value), "####0.000")
                ctl_4d8.Value = txt_338.Text
                If 0 > 0 Then
                    ctl_4d8.Value = Format((0 / vVar_68), "###0.000")
                End If
            End If
            mField_f0.MoveNext
        End If
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "QueryData_f5f330", Err.Number, Err.Description)
End Sub

Public Sub txtValue_LostFocus()
    Dim sSqlQuery As String
    Dim sVar_54 As String
    Dim vVar_168 As Variant
    On Error GoTo ErrHandler
    cbo_444.AddItem cmd_440
    Me = 0
    txt_51c.Value = CrystalReport_524.Value
    txt_51c.Value = ctl_528.Value
    txt_51c.Value = cbo_470.Text
    txt_51c.Value = cbo_460.Text
    txt_51c.Value = cbo_item_type_464.Text
    txt_51c.Value = dtp_45c.Value
    txt_51c.Value = cbo_46c.Text
    txt_51c.Value = cbo_item_type.Text
    txt_51c.Value = CrystalReport_524.Value
    txt_51c.Value = txt_4ac.Text
    txt_51c.Value = cbo_448.Text
    txt_51c.Value = cbo_444.Text
    txt_51c.Value = cbo_43c.Text
    txt_51c.Value = cbo_434.Text
    txt_51c.Value = cbo_3b0.Text
    txt_51c.Value = cbo_3d4.Text
    txt_51c.Value = cbo_3c8.Text
    txt_51c.Value = cbo_3c4.Text
    txt_51c.Value = cbo_3ac.Text
    txt_51c.Value = cbo_3d0.Text
    txt_51c.Value = cbo_3c0.Text
    txt_51c.Value = cbo_3bc.Text
    txt_51c.Value = cbo_3a8.Text
    txt_51c.Value = cbo_3cc.Text
    txt_51c.Value = cbo_3b8.Text
    txt_51c.Value = cbo_3b4.Text
    txt_51c.Value = cbo_4ec.Value
    Do
        txt_51c.Value = txt_51c.Value
    Loop
    Me = (0 - 1)
    txt_51c.WindowTitle = ((0 - 1) + 1)
    Me = ((0 - 1) + 1)
    txt_51c.WindowTitle = (((0 - 1) + 1) + 1)
    txt_51c.Value = CrystalReport_524.Value
    txt_51c.Value = ctl_528.Value
    txt_51c.Value = cbo_470.Text
    txt_51c.Value = cbo_460.Text
    txt_51c.Value = cbo_item_type_464.Text
    txt_51c.Value = dtp_45c.Value
    txt_51c.Value = cbo_46c.Text
    txt_51c.Value = cbo_item_type.Text
    txt_51c.Value = CrystalReport_524.Value
    txt_51c.Value = txt_4ac.Text
    txt_51c.Value = cbo_448.Text
    txt_51c.Value = cbo_444.Text
    txt_51c.Value = cbo_43c.Text
    txt_51c.Value = cbo_434.Text
    txt_51c.Value = cbo_3b0.Text
    txt_51c.Value = cbo_3d4.Text
    txt_51c.Value = cbo_3c8.Text
    txt_51c.Value = cbo_3c4.Text
    txt_51c.Value = cbo_3ac.Text
    txt_51c.Value = cbo_3d0.Text
    txt_51c.Value = cbo_3c0.Text
    txt_51c.Value = cbo_3bc.Text
    txt_51c.Value = cbo_3a8.Text
    txt_51c.Value = cbo_3cc.Text
    txt_51c.Value = cbo_3b8.Text
    txt_51c.Value = cbo_3b4.Text
    CrystalReport_524.Value = vVar_168
    cbo_470.Text = ""
    cbo_460.Text = ""
    cbo_item_type_464.Text = ""
    cbo_46c.Text = ""
    cbo_item_type.Text = ""
    cbo_448.Text = ""
    cbo_444.Text = ""
    cbo_43c.Text = ""
    cbo_434.Text = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    Do
        If txt_51c <= ctl_528 Then
            txt_id_no.Text = Format(Val(cbo_item_type.Text), "#####0.000")
            txt_tran_nos.Text = Format(Val(txt_51c.Value), "#####0.000")
            txt_Value.Text = Format(Val(cbo_item_type.Text), "######0.00")
        End If
    Loop
    Me = txt_4ac.Text
    txt_4ac.Text = ""
    If mField_1b8 = "Purchase" Then
        Do
            If ctl_508.Value <> "" Then
                mField_d4.AddNew
                mField_d4!SRNO = 4768
                mField_d4!Taka_No = 4832
                mField_d4!Meter = 4896
                mField_d4.Update
            End If
        Loop
    Else
        Me = CStr(Val(cbo_4e8.Value)) & " Order by DesignDocNo,SrNo"
        mField_d8.Close
        mField_d8.Open mField_108, 4980, adOpenDynamic, adLockOptimistic
        If mField_d8.EOF Then
            mField_d8.MoveFirst
        End If
        Do
            If Not mField_d8.EOF Then
                mField_d8!SaleMeter = 5072
                mField_d8!pcs = 5136
                mField_d8.MoveNext
            End If
        Loop
    End If
    cbo_3d4.Text = ""
    cbo_3d0.Text = ""
    cbo_3cc.Text = ""
    cbo_3c8.Text = ""
    cbo_3c0.Text = ""
    cbo_3b8.Text = ""
    cbo_3c4.Text = ""
    cbo_3c8.Text = ""
    cbo_3b8.Text = ""
    ctl_508.WindowTitle = 0
    Me = "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        cbo_4e8 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "order by line"
    Call OpenRecordsetCon("select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & cbo_4e8 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
        "order by line", "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & cbo_4e8 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
        "order by line", "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & cbo_4e8 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "order by line")
    ctl_518.WindowTitle = 1
    Me = 0
    If mField_e4.RecordCount > 0 Then
        mField_e4.MoveFirst
    End If
    Me = (0 + 1)
    ctl_518.WindowTitle = ((0 + 1) + 1)
    ctl_518.Value = Format((0 + 1), "JV")
    ctl_518.Value = IIf(0x4f9a8c = cbo_4e8, "+ Add", "- Less")
    ctl_518.Value = cbo_4e8
    ctl_518.Value = CStr(0)
    If mField_1b0 = 0x4f792c Then
        ctl_518.Value = "N"
    Else
        If gAddon2 = cbo_4e8 Then
            ctl_518.Value = CStr(mField_18c)
        End If
        If gAddon3 = cbo_4e8 Then
            ctl_518.Value = CStr(mField_19c)
        End If
        If gAddon1 = cbo_4e8 Then
            ctl_518.Value = CStr(mField_194)
        End If
    End If
    ctl_518.Value = "0.00"
    If mField_15e = 1 Then
        ctl_518.Value = 0x502458
    Else
        ctl_518.Value = " "
    End If
    mField_e8.MoveFirst
    mField_e8.Find "addons = " & cbo_4e8
    If Not mField_e8.EOF Then
        If mField_1b0 = 0x4f792c Then
            ctl_518.Value = Format(cbo_4e8, "#####0.000")
            If 0 > 0 Then
                ctl_518.Value = Format((0 * Val(txt_id_no.Text)), "#####0.00")
            Else
                ctl_518.Value = Format(0, "#####0.00")
            End If
        Else
            ctl_518.Value = Format(0, "##0.00")
            If 0 > 0 Then
                ctl_518.Value = Format(((0 * Val(txt_Value.Text)) / 100), "#####0.00")
            Else
                ctl_518.Value = Format(0, "#####0.00")
            End If
        End If
    End If
    ctl_518.Value = 0
    If mField_1b8 = "Sales" Then
        ctl_518.Value = 0
    Else
        ctl_518.Value = 0
    End If
    mField_e4.MoveNext
    sVar_54 = "txtValue_LostFocus"
    sSqlQuery = "Select * from DesignTaka where DesignDocNo = "
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f7be80()
    If IsNumeric(cbo_item_type) Then
    Else
        If "N" = mField_7c!item_type Then
            cbo_46c.Text = cbo_item_type.Text
        End If
    End If
End Sub

Private Sub AddRecord_f7c2b0()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_108 = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_35c.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_35c.Text, "yyyymm") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_35c.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_108 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_35c.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_35c.Text, "yymmdd") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_35c.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_f7e060()
    Dim rs_20 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If cbo_no_1 <> 0 Then
            MsgBox "First Two Charecter [O-] Reserved For Op. Bills", 64, "Message"
        Else
            If mField_1f4 = 0x4f52a8 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                If cbo_no_1 <> 0 Then
                    cbo_no_1.Text = Trim(cbo_no_1)
                    cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
                Else
                End If
                mField_108 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno"
                Set rs_20 = New ADODB.Recordset
                rs_20.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                If rs_20.RecordCount > 0 Then
                    MsgBox "Voucher No Already Exist" & "PU" & "Please Submit Another Voucher No ", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Public Sub Add_Pro()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_54 As Variant
    Dim vVar_a8 As Variant
    On Error GoTo ErrHandler
    txt_398.Text = "0.00"
    txt_id_no.Text = "0.000"
    txt_tran_nos.Text = "0.000"
    txt_Value.Text = "0.00"
    If Not (mSql.RecordCount) Then
        MsgBox "No Party / Bank / Cash Data Define" & vVar_54 & "First Define Party Data", 64, "Message"
    Else
        If mField_7c.RecordCount <= 0 Then
            MsgBox "No Item Data Define" & vVar_54 & "First Define Item Data", 64, "Message"
        Else
            If mField_88.RecordCount <= 0 Then
                MsgBox "No Tax Code Data Define" & vVar_54 & "First Define Tax Code", 64, "Message"
            Else
                mRsAux.MoveFirst
                mRsAux.Find "Prog_name = 'PU'"
                sVar_28 = "00011000001"
                Call Proc_00706fc0()
                Me = CrystalReport_4f4.Value
                CrystalReport_4f4.Value = vVar_a8
                cbo_37c.Text = "No Tax Code Data Define" & vVar_54 & CStr(vVar_54)
                mField_15c = 1
                txt_398.Text = "0.00"
                ctl_504.WindowTitle = 0
                Me = 0x4f52a8
                Call Proc_00705630()
                Me = ""
                mRsAux.MoveFirst
                mRsAux.Find "Prog_name = 'PTLSrNo'"
                ctl_508.WindowTitle = 0
                sVar_34 = "Add_Pro"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f805c0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_1f4 = "INQ."
    Call Proc_00705630()
    ctl_508.WindowTitle = 0
    mField_146 = 65535
    Call Proc_0070dd40(ctl_348, 0)
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_54 As Variant
    Dim vVar_68 As Variant
    Dim vVar_b8 As Variant
    On Error GoTo ErrHandler
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    End If
    Me = "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "
    Call OpenRecordsetCon("select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ")
    If mField_b0.RecordCount > 0 Then
        Me = "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"
        Call OpenRecordsetCon("select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & _
            "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & _
            "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate")
        Me = ""
        Do
            If Not mField_ec.EOF Then
                Me = cbo_no_1 & "'"
                mField_ec.MoveNext
            End If
        Loop
    End If
    mField_1be = 65535
    Me = CrystalReport_4f4.Value
    MsgBox "Bill - Bill Adj. Data Found", 64, "Message"
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Me = "Edit"
    Call Proc_00705630()
    CrystalReport_500.Value = vVar_b8
    If mField_1e6 = -1 Then
        mField_54.MoveFirst
        mField_54.Find "acc_code = '" & mField_1e8 & "'"
        If Not mField_54.EOF Then
            CrystalReport_4e4.Value = vVar_68
        End If
    Else
    End If
    Me = 0
    sVar_30 = "Edit_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00f82a90()
    Dim vVar_1c As Variant
    CrystalReport_4d4.Value = vVar_1c
    CrystalReport1.Value = vVar_1c
    mField_1f4 = "INQ."
    mField_6c.MoveFirst
End Sub

Private Sub SaveRecord_f82cc0()
    Dim sSqlQuery As String
    Dim sVar_200 As String
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    mField_108 = "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 "
    Call OpenRecordsetCon(mField_b0, "select * from billhist " & "where bt = '" & CrystalReport_500.Value & _
        "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 ", mRs)
    If Not (mField_b0.RecordCount) Then
        mField_108 = "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_ec, "select * from payhist " & "where bt2 = '" & _
            CrystalReport_500.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '" & mRsTemp!tran_type & "' ", mRs)
        mField_108 = ""
        Do
            If Not mField_ec.EOF Then
                mField_108 = mField_ec!our_vchno & "'"
                mField_ec.MoveNext
            End If
        Loop
    End If
    MsgBox "Please First Delete Data " & mField_ec!our_vchno & "From Bill To Bill Adjustment" & _
        "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "For Vch No  :  " & cbo_no_1.Text & _
        vVar_e8 & "Receipt No : " & mField_ec!our_vchno & "'", 64, "Bill 2 Bill Entry Found"
    MsgBox "Do You Want To Delete Current Record " & mField_ec!our_vchno & "Please First Delete Data " & _
        mField_ec!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & _
        mField_6c!VchNo, 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & mField_ec!our_vchno & "Please First Delete Data " & mField_ec!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & mField_6c!VchNo, 36, "Confirmation" = 7 Then
        mRs.BeginTrans
        sVar_200 = gVar_18931dc
        If gVar_18931dc = "Y" Then
            If mRsTemp!no_1 = Val(cbo_no_1.Text) Then
                If gVar_18931dc = 0x4f0e7c Then
                    Call OpenRecordsetCon(mField_44, "", mRs)
                    If Not (mField_44.RecordCount) Then
                        If mField_44!no_1 = Val(Right(cbo_no_1, 4)) Then
                            mField_44!no_1 = (mField_44!no_1 - 1)
                            Call OpenRecordsetCon(mField_44, "", mRs)
                            mField_44!no_1 = (mField_44!no_1 - 1)
                            mField_44.Update
                        End If
                    End If
                End If
            End If
        End If
    End If
    mField_1f4 = "INQ."
    mField_6c.MoveLast
    mField_1f4 = "INQ."
    sSqlQuery = "select * from trantypeser "
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "SaveRecord_f82cc0", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_f85170()
    Dim sVar_2c As String
    Dim sVar_44 As String
    Dim vVar_160 As Variant
    Dim vVar_5c As Variant
    Dim vVar_60 As Variant
    Dim vVar_80 As Variant
    Dim vVar_b4 As Variant
    On Error GoTo ErrHandler
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_b4, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_no_1) Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem vVar_5c
        Do
            Do
                If mField_1be <> 0 Then
                    If 15 <> vVar_5c.Value Then
                        MsgBox "Party Can Not Change If Bill Adjusted", 64, mField_1c0
                    End If
                    MsgBox "Bill already Adjusted For Rs. " & Format(mField_1cc, "######0.00") & _
                        "Bill Value Less Then Adjusted Value Not Allowe", 16, "Bill Less Then Adjusted Value"
                    If Format(vVar_5c.Value, "yyyymmdd") < Format(mField_1d4, "yyyymmdd") Then
                        MsgBox "Bill Date Must Be Less Then Payment Date " & _
                            Format(mField_1d4, "dd-mm-yyyy"), 64, "Message"
                    End If
                End If
                If "" = Trim(CrystalReport_500.Value) Then
                    MsgBox "Transaction Type Required", 64, "Message"
                    Do
                        Do
                            If "" = Trim(vVar_60.Value) Then
                                MsgBox "Tax Code Required", 64, "Message"
                            End If
                        Loop
                        If "" = Trim(vVar_5c.Value) Then
                            MsgBox "Book Name Required", 64, "Message"
                        End If
                    Loop
                End If
                Do
                    MsgBox "All Item Not Connect With Same A/c ..Please Check Item", 64, "Message"
                    If vVar_5c.Value <> "Cash" Then
                        mField_58.MoveFirst
                        mField_58.Find 15 & CrystalReport_4f4.Value & "'"
                    Else
                        mSql.MoveFirst
                        mSql.Find 15 & CrystalReport_4f4.Value & "'"
                    End If
                    CrystalReport_4f4.Value = vVar_80
                    If mField_1f4 = 0x4f52a8 Then
                        mField_108 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                            "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '98' " & _
                            "order by bt,tran_type,vchno"
                        Set mField_70 = New ADODB.Recordset
                        mField_70.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                            "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '98' " & _
                            "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                        mField_108 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                            "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '" & _
                            mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"
                        Set mField_70 = New ADODB.Recordset
                        mField_70.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                            "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '" & _
                            mRsTemp!tran_type & "' " & _
                            "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                        If Not (mField_70.RecordCount) Then
                            MsgBox "Voucher No Already Exist" & "PU" & _
                                "Please Submit Another Voucher No ", 64, "Message"
                        End If
                    End If
                Loop
            Loop
        Loop
    End If
    mRs.BeginTrans
    mRsAux.MoveFirst
    mRsAux.Find "Prog_name = 'PU'"
    mRsAux!no_1 = Val(cbo_37c.Text)
    mRsAux.Update
    If gVar_18931dc = "Y" Then
        If mRsTemp!no_1 > Val(cbo_no_1.Text) Then
            mRsTemp!no_1 = Val(vVar_5c.Text)
        End If
    Else
        If mField_44!no_1 > Val(Mid(mRsTemp!no_1, 7, 4)) Then
            mField_44!no_1 = Val(Mid(mField_44, 7, 4))
        End If
        mField_44.Update
    End If
    mRsAux.MoveFirst
    mRsAux.Find "Prog_name = 'PTLSrNo'"
    mRsAux!no_1 = mField_f8
    mRsAux.Update
    If mField_1f4 = "Edit" Then
        mRs.BeginTrans
    End If
    sVar_2c = mField_1f4
    sVar_44 = "11100111111"
    Call Proc_00706fc0()
    mRs.CommitTrans
    If mField_1f4 = 0x4f52a8 Then
        MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation"
        If MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation" <> 6 Then
            mField_14 = Left(txt_51c.Value, 1)
            Call Proc_00706420()
            mField_18 = ctl_35c.Value
            mField_1f4 = "INQ."
        Else
            mField_1f4 = "INQ."
            mField_6c.MoveFirst
            mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
            mField_6c.Find "vchno = '" & vVar_5c.Text & "'"
            Call Proc_00705630()
            Call Proc_0070dd40(0, 0)
            If mField_1f4 = 0x4f52a8 Then
                CrystalReport_524.Value = vVar_160
            Else
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "SaveRecord_f85170", Err.Number, Err.Description)
End Sub

Private Sub QueryData_f88f40()
    Dim rs_30 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_128 As Variant
    Dim vVar_58 As Variant
    Dim vVar_68 As Variant
    sVar_18 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    CrystalReport_4f4.Value = vVar_58
    CrystalReport_500.Value = vVar_58
    If mField_1e6 = -1 Then
        If "" = "" Then
            MsgBox "Pl. First Connect BOOK With A/c Code  Using Transaction Setup", 64, "Code Not Define"
        End If
    End If
    mField_1b0 = "Pl. First Connect BOOK With A/c Code  Using Transaction Setup"
    ctl_518.Value = "Pl. First Connect BOOK With A/c Code  Using Transaction Setup"
    Do
        cbo_4fc.Value = ""
    Loop
    Do
        mField_68.Find "id_no = '" & cbo_4fc.WindowTitle & "'"
        If cbo_4fc.Value = "id_no = '" & cbo_4fc.WindowTitle Then
            cbo_4fc.Value = cbo_4fc.Value
        End If
    Loop
    cbo_37c.Text = cbo_4fc.Value
    cbo_no_1.Text = mField_6c!VchNo
    cbo_refno.Text = mField_6c!refno
    CrystalReport_4f8.Value = vVar_128
    CrystalReport_4f8.Value = vVar_68
    If IsNull(mField_6c!agentcode) Then
        mField_64.MoveFirst
        mField_64.Find "agentcode = " & mField_6c!agentcode
    End If
    CrystalReport_4f0.Value = vVar_128
    If Not mField_64.EOF Then
        CrystalReport_4f0.Value = vVar_58
    End If
    mField_108 = "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & "  and id_no = '" & _
        mField_6c!id_no & "' " & "order by line_no,line"
    Call OpenRecordsetCon(mField_f0, "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & _
        "  and id_no = '" & mField_6c!id_no & "' " & "order by line_no,line", mRs)
    ctl_4dc.WindowTitle = 0
    ctl_4dc.WindowTitle = 1
    ctl_4d8.WindowTitle = 1
    ctl_4d8.Value = 0x543560
    ctl_4d8.Value = "Meters"
    ctl_4d8.Value = "Weigki Kgs"
    ctl_4d8.Value = "Wgt. Veri."
    ctl_4d8.Value = "Item-Line"
    ctl_4d8.Value = "Weight/Mtr"
    ctl_4d8.Value = 800
    ctl_4d8.Value = 1200
    ctl_4d8.Value = 0
    ctl_4d8.Value = 1200
    Do
        If Not mField_f0.EOF Then
            If 1 <= mField_f0!Line_No Then
                ctl_4d8.WindowTitle = ctl_4d8.WindowTitle
                ctl_4d8.Value = Format(mField_1f8, "JV")
                ctl_4d8.Value = Format(mField_f0!mtrs, "####0.00")
                ctl_4d8.Value = Format(mField_f0!Weight, "####0.000")
                ctl_4d8.Value = Format(mField_f0!Wgt_ver, "####0.000")
            End If
            ctl_4dc.WindowTitle = ctl_4dc.WindowTitle
            ctl_4dc.Value = Format(mField_1f8, "JV")
            ctl_4dc.Value = Format(mField_f0!mtrs, "####0.00")
            ctl_4dc.Value = Format(mField_f0!Weight, "####0.000")
            ctl_4dc.Value = Format(mField_f0!Wgt_ver, "####0.000")
            ctl_4dc.Value = mField_f0!Line_No
            If 0 > mField_f0!mtrs Then
                ctl_4dc.Value = Format((mField_f0!Weight / mField_f0!mtrs), "###0.000")
            End If
            mField_f0.MoveNext
        End If
    Loop
    mField_94.MoveFirst
    mField_108 = "Select * from ExcPla " & "where bt = '" & mField_f0!mtrs & "' " & "  and vchno = '" & _
        IIf("+" = mField_f0!mtrs, "Cash", "Credit") & "' " & "  and tran_type = '98' " & _
        "  and tran_type2 = '" & ctl_4dc!tran_type & "' " & "order by bt,vchno"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from ExcPla " & "where bt = '" & mField_f0!mtrs & "' " & "  and vchno = '" & _
        IIf("+" = mField_f0!mtrs, "Cash", "Credit") & "' " & "  and tran_type = '98' " & _
        "  and tran_type2 = '" & ctl_4dc!tran_type & "' " & _
        "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_30.RecordCount) Then
        cbo_tran_amt.Text = Format(rs_30!tran_amt, "########0.00")
    End If
    mField_108 = "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_a0, "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.addons = b.addons ", mRs)
    mField_108 = "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_a8, "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.addons = b.addons ", mRs)
    mField_108 = "select a.*,b.name from ptl a, item b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode"
    Call OpenRecordsetCon(mField_ac, "select a.*,b.name from ptl a, item b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.itemcode = b.itemcode", mRs)
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    Do
        txt_51c.WindowTitle = ((0 + 1) + 1)
        txt_51c.Value = mField_ac!Name
        txt_51c.Value = mField_ac!UNIT
        txt_51c.Value = Format(mField_ac!tran_qty, "#####0.000")
        txt_51c.Value = Format(mField_ac!tran_nos, "#####0.000")
        txt_51c.Value = Format(mField_ac!pcs, "#####0.000")
        txt_51c.Value = "Qty."
        txt_51c.Value = Format(mField_ac!unit_rate, "######0.00")
        txt_51c.Value = Format(mField_ac!Value, "######0.00")
        txt_51c.Value = mField_ac!itemcode
        txt_51c.Value = mField_ac!acc_code
        txt_51c.Value = Format(mField_ac!OTHER_AMT, "######0.00")
        txt_51c.Value = Format(mField_ac!other_rate, "######0.00")
        txt_51c.Value = Format(mField_ac!gross_qty, "#####0.000")
        txt_51c.Value = mField_ac!Naration
        txt_id_no.Text = Format((Val(txt_id_no.Text) + mField_ac!tran_qty), "#####0.000")
        txt_tran_nos.Text = Format((Val(txt_tran_nos.Text) + mField_ac!tran_nos), "#####0.000")
        txt_Value.Text = Format((Val(txt_Value.Text) + mField_ac!Value), "######0.00")
        mField_158 = mField_ac!acc_code
        mField_1e8 = mField_ac!acc_code
        mField_ac.MoveNext
    Loop
    If mField_1e6 <> 0 Then
        mField_54.MoveFirst
        If Not mField_ac.EOF Then
            CrystalReport_4e4.Value = vVar_58
            txt_Name.Text = mField_54!Name
        Else
            CrystalReport_4e4.Value = vVar_128
        End If
    End If
    ctl_518.WindowTitle = 1
    Do
        If Not mField_e4.EOF Then
            If Left(mField_1b8, 1) = mField_e4!flag Then
                ctl_518.WindowTitle = ((0 + 1) + 1)
                ctl_518.Value = Format((0 + 1), "JV")
                ctl_518.Value = IIf(0x4f9a8c = mField_e4!def_sign, "+ Add", "- Less")
                ctl_518.Value = mField_e4!Name
                ctl_518.Value = CStr(0)
                ctl_518.Value = mField_e4!addons
                ctl_518.Value = mField_e4!acc_code
            End If
            mField_e4.MoveNext
        End If
    Loop
    Do
        ctl_518.Value = Format(mField_a0!uom, "##0.00")
        ctl_518.Value = Format((Val(ctl_518.Value) + mField_a0!amount), "######0.00")
        ctl_518.Value = " "
        ctl_518.Value = IIf(0x4f9a8c = mField_a0!Type, "+ Add", "- Less")
        If Not (0x4f9a8c = mField_a0!Type) Then
            ctl_518.WindowTitle = (((0 + 1) + 1) + 1)
            ctl_518.Value = Format(((0 + 1) + 1), "JV")
            ctl_518.Value = IIf(0x4f9a8c = mField_a0!Type, "+ Add", "- Less")
            ctl_518.Value = mField_a0!Name
            ctl_518.Value = Format(mField_a0!uom, "##0.00")
            ctl_518.Value = Format(mField_a0!amount, "######0.00")
            ctl_518.Value = mField_a0!addons
            ctl_518.Value = mField_a0!acc_code
            ctl_518.Value = " "
        End If
        mField_a0.MoveNext
    Loop
    txt_Type.Text = "0.00"
    Do
        If Not mField_a8.EOF Then
            ctl_52c.WindowTitle = 0
            ctl_52c.Value = Format(mField_156, "JV")
            ctl_52c.Value = IIf(0x4f9a8c = mField_a8!Type, "+ Add", "- Less")
            ctl_52c.Value = mField_a8!Name
            ctl_52c.Value = Format(mField_a8!uom, "##0.00")
            ctl_52c.Value = Format(mField_a8!amount, "######0.00")
            ctl_52c.Value = mField_a8!addons
            If 0x4f9a8c = Left(Trim(ctl_52c.Value), 1) Then
            Else
                txt_Type.Text = CStr(0)
            End If
            mField_a8.MoveNext
        End If
    Loop
    txt_Type.Text = Format(Val(txt_Type.Text), "#####0.00")
    Call Proc_00707b50()
End Sub

Private Sub Proc_00f952f0()
    Call Proc_00705d30()
    txt_51c.WindowTitle = 1
    ctl_518.WindowTitle = 1
    ctl_52c.WindowTitle = 1
    ctl_510.WindowTitle = 1
    ctl_514.WindowTitle = 1
End Sub

Private Sub AddRecord_f954b0()
    Dim sSqlQuery As String
    Dim sVar_7c As String
    Dim sVar_80 As String
    Dim vVar_23c As Variant
    Dim vVar_46c As Variant
    Dim vVar_8c As Variant
    Dim vVar_98 As Variant
    Dim vVar_c8 As Variant
    Dim vVar_d4 As Variant
    On Error GoTo ErrHandler
    CrystalReport_4f4.Value = vVar_23c
    CrystalReport_4f4.ReportFileName = "acc_code"
    mField_4c.MoveFirst
    mField_4c.Find "name = '" & CrystalReport_4f4.Value & "'"
    If mField_4c.EOF Then
        MsgBox "Account Name Not Found In Master", 64, "Message"
    End If
    CrystalReport_4f4.Value = vVar_d4
    If "" <> Trim(cbo_378) Then
        cbo_4fc.Value = 8
    End If
    mRsTemp.MoveFirst
    If mField_4c.EOF = -1 Then
        MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    End If
    mField_1b0 = mField_4c!addon_flag
    If mField_4c!addon_flag = 0x4f792c Then
        mField_4c!addon_flag.Text = "Rate"
    Else
        mField_4c!addon_flag.Text = 0x503568
    End If
    ctl_518.Value = 8
    mField_94.AddNew
    mField_94!bt = CrystalReport_500.Value
    mField_94!id_no = cbo_37c.Text
    mField_94!VchNo = vVar_8c.Text
    mField_94!vchdate = vVar_8c.Value
    mField_94!refno = cbo_refno.Text
    mField_94!refdate = vVar_8c.Value
    mField_94!acc_code = CrystalReport_4f4.Value
    mField_94!goodamt = Val(ctl_514.Value)
    mField_94!AddAmt = Val(ctl_514.Value)
    mField_94!lessamt = Val(ctl_514.Value)
    mField_94!NetAmt = Val(ctl_514.Value)
    mField_94!taxcode = mField_88!taxcode
    mField_94!tran_type = mRsTemp!tran_type
    If CrystalReport_4f0.Value <> 0 Then
        mField_94!agentcode = Val(CrystalReport_4f0.Value)
    End If
    If vVar_8c.Value <> "Cash" Then
    Else
        mField_94!PayMode = "-"
    End If
    mField_94!tran_qty = Val(vVar_8c.Text)
    mField_94!tran_nos = Val(vVar_8c.Text)
    mField_94.Update
    If 0.WindowTitle <> 1 Then
        Do
            If 1 <= vVar_c8 Then
                mField_98.AddNew
                mField_98!bt = vVar_8c.Value
                mField_98!id_no = cbo_37c.Text
                mField_98!VchNo = vVar_8c.Text
                mField_98!Type = Left(0.Value, 1)
                mField_98!addons = 0.Value
                If mField_4c!addon_flag = 0x4f792c Then
                Else
                    mField_98!uom = Val(0.Value)
                End If
                mField_98!amount = Val(0.Value)
                mField_98!acc_code = 0.Value
                mField_98!tran_type = mRsTemp!tran_type
                mField_98.Update
            End If
        Loop
    End If
    If 0.WindowTitle <> 1 Then
        Do
            If 1 <= vVar_46c Then
                mField_a4.AddNew
                mField_a4!bt = vVar_8c.Value
                mField_a4!id_no = cbo_37c.Text
                mField_a4!VchNo = vVar_8c.Text
                mField_a4!Type = Left(0.Value, 1)
                mField_a4!addons = 0.Value
                mField_a4!uom = Val(0.Value)
                mField_a4!amount = Val(0.Value)
                mField_a4!tran_type = mRsTemp!tran_type
                mField_a4.Update
            End If
        Loop
    End If
    mField_6c.AddNew
    mField_6c!bt = vVar_8c.Value
    mField_6c!id_no = cbo_37c.Text
    mField_6c!VchNo = vVar_8c.Text
    mField_6c!vchdate = vVar_8c.Value
    mField_6c!refdate = ctl_380.Value
    mField_6c!refno = cbo_refno.Text
    mField_6c!acc_code = vVar_8c.Value
    mField_6c!Naration = cbo_36c.Text
    mField_6c!tran_type = mRsTemp!tran_type
    mField_6c!entry_date = mRsTemp!tran_type
    mField_6c!taxcode = mField_88!taxcode
    mField_6c!userid = 8
    mField_6c!tran_amt = Val(ctl_514.Value)
    If mField_1b8 = "Purchase" Then
    Else
        mField_6c!dbcr = "C"
    End If
    mField_6c!agentcode = Val(vVar_8c.Value)
    mField_6c.Update
    Do
        If "" <> Trim(cbo_4fc.Value) Then
            mField_68.AddNew
            mField_68!bt = vVar_8c.Value
            mField_68!id_no = cbo_37c.Text
            mField_68!VchNo = vVar_8c.Text
            mField_68!tran_type = mRsTemp!tran_type
            mField_68!remcode = cbo_4fc.Value
            mField_68!remark = cbo_4fc.Value
            mField_68.Update
        End If
    Loop
    Call PostLedgerVoucher()
    mField_108 = 2 & CrystalReport_500.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and vchno = '" & vVar_98.Text & "'"
    Call OpenRecordsetCon(mField_b0, 2 & CrystalReport_500.Value & "' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "  and vchno = '" & vVar_98.Text & "'", mRs)
    If Not (mField_b0.RecordCount) Then
        mField_b0.AddNew
    End If
    mField_b0!bt = CrystalReport_500.Value
    mField_b0!id_no = cbo_37c.Text
    mField_b0!VchNo = vVar_8c.Text
    mField_b0!vchdate = vVar_8c.Value
    mField_b0!refno = cbo_refno.Text
    mField_b0!refdate = vVar_8c.Value
    mField_b0!acc_code = CrystalReport_4f4.Value
    mField_b0!tran_amt = Val(ctl_514.Value)
    mField_b0!tran_type = mRsTemp!tran_type
    If mField_1be <> 0 Then
        mField_b0!adj_amt = mField_1cc
    End If
    mField_b0.Update
    Do
        mField_9c.AddNew
        mField_9c!bt = vVar_8c.Value
        mField_9c!id_no = cbo_37c.Text
        mField_9c!VchNo = vVar_8c.Text
        mField_9c!itemcode = txt_51c.Value
        mField_9c!UNIT = txt_51c.Value
        mField_9c!tran_qty = txt_51c.Value
        mField_9c!tran_nos = Val(txt_51c.Value)
        mField_9c!pcs = Val(txt_51c.Value)
        mField_9c!rate_per = Left(txt_51c.Value, 1)
        mField_9c!unit_rate = txt_51c.Value
        mField_9c!Value = txt_51c.Value
        mField_9c!acc_code = txt_51c.Value
        mField_9c!tran_type = mRsTemp!tran_type
        mField_9c!OTHER_AMT = txt_51c.Value
        mField_9c!other_rate = Val(txt_51c.Value)
        mField_9c!gross_qty = Val(txt_51c.Value)
        mField_9c!Naration = txt_51c.Value
        mField_9c!TopRecNo = txt_51c.Value
        mField_9c!TopCut = Val(txt_51c.Value)
        mField_9c!TopPcs = Val(txt_51c.Value)
        mField_9c!TopMtr = Val(txt_51c.Value)
        mField_9c!BotRecNo = txt_51c.Value
        mField_9c!BotCut = Val(txt_51c.Value)
        mField_9c!BotPcs = Val(txt_51c.Value)
        mField_9c!BotMtr = Val(txt_51c.Value)
        mField_9c!DupRecNo = txt_51c.Value
        mField_9c!DupCut = Val(txt_51c.Value)
        mField_9c!DupPcs = Val(txt_51c.Value)
        mField_9c!DupMtr = Val(txt_51c.Value)
        mField_9c!SRNO = mField_f8
        mField_9c!Line_No = 0
        mField_7c.Find "itemcode = " & txt_51c.Value
        mField_80.AddNew
        mField_80!id_no = cbo_37c.Text
        mField_80!itemcode = txt_51c.Value
        mField_80!bt = CrystalReport_500.Value
        mField_80!tran_type = mRsTemp!tran_type
        mField_80!tran_date = Date
        mField_80!doc_no = cbo_no_1.Text
        mField_80!doc_date = vVar_8c.Value
        mField_80!acc_code = txt_51c.Value
        mField_80!old_bal = mField_7c!cl_st
        mField_80!tran_qty = Val(txt_51c.Value)
        If mField_1b8 = "Purchase" Then
            mField_80!new_bal = (mField_7c!cl_st + Val(txt_51c.Value))
        Else
            mField_80!new_bal = (mField_7c!cl_st - Val(vVar_c8))
        End If
        mField_80!tran_qty_nos = Val(txt_51c.Value)
        If mField_1b8 = "Purchase" Then
            mField_7c!cl_st = (mField_7c!cl_st + Val(txt_51c.Value))
            mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock + Val(txt_51c.Value))
            mField_7c!qtymtrpur = (mField_7c!qtymtrpur + Val(txt_51c.Value))
            mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock + Val(txt_51c.Value))
            mField_7c!qtypcspur = (mField_7c!qtypcspur + Val(txt_51c.Value))
        Else
            mField_7c!cl_st = (mField_7c!cl_st - Val(txt_51c.Value))
            mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock - Val(txt_51c.Value))
            mField_7c!qtymtrpur = (mField_7c!qtymtrpur - Val(txt_51c.Value))
            mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock - Val(txt_51c.Value))
            mField_7c!qtypcspur = (mField_7c!qtypcspur - Val(txt_51c.Value))
        End If
        mField_7c.Update
        Do
            If 1 <= 4 Then
                If ctl_4dc.Value <> "C" Then
                    mField_f0.AddNew
                    mField_f0!bt = vVar_8c.Value
                    mField_f0!id_no = cbo_37c.Text
                    mField_f0!VchNo = vVar_8c.Text
                    mField_f0!itemcode = txt_51c.Value
                    mField_f0!tran_type = mRsTemp!tran_type
                    mField_f0!Line_No = mRsTemp
                    mField_f0!Line = 0
                    mField_f0!mtrs = Val(ctl_4dc.Value)
                    mField_f0!Weight = Val(ctl_4dc.Value)
                    mField_f0!Wgt_ver = Val(ctl_4dc.Value)
                    mField_f0.Update
                End If
            End If
        Loop
    Loop
    Call PostLedgerVoucher()
    If 1 <= 4 Then
        Call PostLedgerVoucher()
    End If
    mField_108 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        vVar_8c.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"
    vVar_8c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        vVar_8c.Text & "' " & "  and tran_type = '98' " & _
        "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_108 = "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & _
        "order by bt,vchno"
    Set mField_c0 = New ADODB.Recordset
    mField_c0.Open "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & _
        "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    If Not (mField_c0.RecordCount) Then
        mField_c0.AddNew
    End If
    mField_c0!bt = CrystalReport_500.Value
    mField_c0!id_no = 0x4f8fd4 & Right(mRsTemp, 9)
    mField_c0!VchNo = cbo_no_1.Text
    mField_c0!tran_type = mField_b4!tran_type
    mField_c0!tran_type2 = mRsTemp!tran_type
    mField_c0!tran_amt = Val(cbo_tran_amt.Text)
    mField_c0.Update
    vVar_8c.AddNew
    vVar_8c!bt = CrystalReport_500.Value
    vVar_8c!id_no = 0x4f8fd4 & Right(mRsTemp, 9)
    vVar_8c!VchNo = cbo_no_1.Text
    vVar_8c!vchdate = vVar_8c.Value
    vVar_8c!refdate = vVar_8c.Value
    vVar_8c!refno = cbo_refno.Text
    vVar_8c!acc_code = vVar_8c.Value
    vVar_8c!Naration = cbo_36c.Text
    vVar_8c!tran_type = mField_b4!tran_type
    vVar_8c!entry_date = mField_b4!tran_type
    vVar_8c!taxcode = mField_88!taxcode
    vVar_8c!userid = 8
    vVar_8c!tran_amt = Val(vVar_8c.Text)
    If mField_1b8 = "Purchase" Then
    Else
        vVar_8c!dbcr = "C"
    End If
    mField_6c!agentcode = Val(CrystalReport_4f0.Value)
    vVar_8c.Update
    sVar_80 = 0x4f8fdc
    sVar_7c = "Exc PLA"
    Call PostLedgerVoucher()
    sVar_80 = 0x4f8fdc
    sVar_7c = "Exc PLA"
    Call PostLedgerVoucher()
    If mField_f4 <> 0 Then
        mField_cc.Close
        mField_cc.Open "Select * from sauda where SaudaDocNo = " & _
            cbo_4ec.Value, mRs, adOpenDynamic, adLockOptimistic
        mField_cc!purlot = txt_51c.Value
        If mField_cc!nooflot >= -3860 Then
            MsgBox "Sauda Is Completed.. " & mField_cc!nooflot & _
                " Mark This Sauda With FINISH Flag ? ", 36, "SAUDA FINISH ?"
            If MsgBox "Sauda Is Completed.. " & mField_cc!nooflot & " Mark This Sauda With FINISH Flag ? ", 36, "SAUDA FINISH ?" <> 6 Then
                mField_cc!0x52c874 = "Y"
            End If
        End If
        mField_cc.Update
        mField_108 = 2 & vVar_8c.Value & "'"
        Set mField_d0 = New ADODB.Recordset
        mField_d0.Open 2 & vVar_8c.Value & "'", gCon, adOpenDynamic, adLockOptimistic
        mField_d0.AddNew
        mField_d0!bt = CrystalReport_500.Value
        mField_d0!id_no = cbo_37c.Text
        mField_d0!VchNo = vVar_8c.Text
        mField_d0!itemcode = txt_51c.Value
        mField_d0!tran_type = mRsTemp!tran_type
        mField_d0!SaudaDocNo = mField_cc!SaudaDocNo
        mField_d0!purlot = Val(txt_51c.Value)
        mField_d0.Update
    End If
    mRsTemp.MoveFirst
    mRsTemp.Find "tran_type = '" & mField_6c!tran_type & "'"
    CrystalReport_538.Value = vVar_d4
    sSqlQuery = "select * from billhist "
    sSqlQuery = "select * from saudatrn where bt = '"
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "AddRecord_f954b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00fa9020()
    txt_51c.WindowTitle = 1
    mField_124 = 0
    Do
        txt_51c.Value = 0.Text
    Loop
    txt_51c.Value = "ITEM CODE"
    txt_51c.Value = "ACC. CODE"
    txt_51c.Value = "Other Amt"
    txt_51c.Value = "Other Rate"
    txt_51c.Value = "Gross Qty."
    txt_51c.Value = "Narration"
    txt_51c.Value = 0
    txt_51c.Value = 1200
    txt_51c.Value = 2000
    txt_51c.Value = 0
    txt_51c.Value = "SAUDA NO"
    ctl_4d8.WindowTitle = 1
    ctl_4d8.Value = 0x543560
    ctl_4d8.Value = "Meters"
    ctl_4d8.Value = "Weigki Kgs"
    ctl_4d8.Value = "Wgt. Veri."
    ctl_4d8.Value = "Item-Line"
    ctl_4d8.Value = "Weight/Mtr"
    ctl_4d8.Value = 800
    ctl_4d8.Value = 1200
    ctl_4d8.Value = 0
    ctl_4d8.Value = 1200
    ctl_518.WindowTitle = 1
    mField_134 = 0
    Do
        ctl_518.Value = 0.Text
    Loop
    ctl_518.Value = "Addons"
    ctl_518.Value = "Acc.Code"
    ctl_518.Value = 0x543af0
    ctl_518.Value = 0
    ctl_518.Value = 500
    ctl_52c.WindowTitle = 1
    mField_134 = 0
    Do
        ctl_52c.Value = 0.Text
    Loop
    ctl_52c.Value = "Addons"
    ctl_52c.Value = 0
    ctl_510.WindowTitle = 1
    ctl_510.Value = "Description"
    ctl_510.Value = "Value"
    ctl_510.Value = "Addons"
    ctl_510.Value = 3000
    ctl_510.Value = 2000
    ctl_514.WindowTitle = 1
    ctl_514.Value = "Description"
    ctl_514.Value = "Value"
    ctl_514.Value = 3000
    ctl_514.Value = 2000
End Sub

Private Sub DeleteRecord_fab460()
    Dim rs_3c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_118 As Variant
    Dim vVar_68 As Variant
    Dim vVar_b8 As Variant
    Dim vVar_f8 As Variant
    On Error GoTo ErrHandler
    mField_108 = "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '" & vVar_b8 & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        mField_210 = mField_48
        mField_214 = vVar_68
        Do
            Call Proc_00707580()
            Call Proc_00707660()
            mField_214 = vVar_68
        Loop
    Loop
    mField_108 = vVar_118
    mField_108 = "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & _
        "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'"
    mField_108 = "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & _
        "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & _
        "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon(mField_c4, "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and doc_no = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & _
        "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & _
        "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & _
        "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & _
        "' " & "order by doc_no,tran_type", mRs)
    mField_108 = "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & _
        "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & _
        "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & _
        "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & _
        "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & _
        "' " & "order by bt,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_108 = "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        mField_210 = mField_48
        mField_214 = "PU"
        Do
            Call Proc_00707580()
            Call Proc_00707660()
            mField_214 = "PU"
        Loop
    Loop
    mField_108 = "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9)
    Set rs_3c = New ADODB.Recordset
    mField_108 = "' "
    Set rs_3c = New ADODB.Recordset
    Do
        Do
            mField_108 = "PU"
            Set rs_3c = New ADODB.Recordset
        Loop
    Loop
    sSqlQuery = "delete * from billhist "
    sSqlQuery = "select * from inf "
    sSqlQuery = "select * from saudatrn "
    sSqlQuery = "select * from sauda "
    sSqlQuery = "where SaudaDocNo = "
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "DeleteRecord_fab460", Err.Number, Err.Description)
End Sub

Private Sub Proc_00fb4660()
    If CrystalReport_4f8.Value = 0 Then
        mField_88.MoveFirst
        mField_88.Find "name = '" & CrystalReport_4f8.Value & "'"
        If mField_88.EOF Then
            MsgBox "Tax Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub DeleteRecord_fb49f0()
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Dim rs_4c As ADODB.Recordset
    On Error GoTo ErrHandler
    mField_108 = "delete from billprn"
    mField_108 = "delete from billprnH"
    MsgBox "Invalid Transaction Type", 64, "Message"
    mField_1b0 = "Invalid Transaction Type"
    ctl_518.Value = 0
    mField_108 = "select * from billprn " & "order by bt,tran_type,vchno"
    Call OpenRecordsetCon(rs_20, "select * from billprn " & "order by bt,tran_type,vchno", mRs)
    mField_108 = "select * from billprnH " & "order by bt,tran_type,vchno"
    Call OpenRecordsetCon(rs_28, "select * from billprnH " & "order by bt,tran_type,vchno", mRs)
    mField_108 = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        "' " & "  and vchno between '" & cbo_no_1 & "' and '" & cbo_no_1 & "' " & "order by bt,vchno"
    Set rs_30 = New ADODB.Recordset
    mField_108 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & "' " & "  and vchno between '" & cbo_no_1 & "' and '" & cbo_no_1 & "' " & _
        "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_24 = New ADODB.Recordset
    mField_108 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & "' " & "  and vchno between '" & cbo_no_1 & "' and '" & "' " & _
        "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_2c = New ADODB.Recordset
    Do
        Do
            mField_108 = "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and tran_type = '" & "' " & "  and vchno = '" & cbo_no_1 & "' " & "order by remCode"
            Set rs_4c = New ADODB.Recordset
        Loop
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseTWS", "DeleteRecord_fb49f0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_fbaaa0()
    Dim vVar_d0 As Variant
    cbo_4fc.WindowTitle = 0
    mField_108 = "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_5c, "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If Not mField_5c.EOF Then
            cbo_4fc.WindowTitle = cbo_4fc.WindowTitle
            cbo_4fc.Value = mField_5c!remcode
            cbo_4fc.Value = mField_5c!ShortName
            cbo_4fc.Value = 315
            mField_5c.MoveNext
        End If
    Loop
    cbo_4fc.Value = 0
    cbo_4fc.Value = 1500
    cbo_4fc.Value = 3500
    mField_108 = "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_60, "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If Not mField_60.EOF Then
            If 0x511ca0 = mField_60!remcode Then
                If 1 = mField_60!Status Then
                    CrystalReport_4f8.Value = vVar_d0
                Else
                    CrystalReport_4f8.Value = vVar_d0
                    If 1 = mField_60!Status Then
                        CrystalReport_4f0.Value = vVar_d0
                    Else
                        CrystalReport_4f0.Value = vVar_d0
                    End If
                End If
            End If
            mField_60.MoveNext
        End If
    Loop
End Sub
