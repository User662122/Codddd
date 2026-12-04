VERSION 5.00
Begin VB.Form frmRecPay2006
   Caption         =   "frmRecPay2006"
   Begin VB.CommandButton cmd_300
   End
   Begin VB.Label lbl_304
   End
   Begin VB.Label lbl_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.CommandButton cmd_318
   End
   Begin VB.ComboBox cbo_320
   End
   Begin MSComCtl2.DTPicker dtp_324
   End
   Begin MSComctlLib.ProgressBar prg_328
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.CommandButton cmd_340
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.ComboBox cbo_348
   End
   Begin VB.ComboBox cbo_350
   End
   Begin VB.ComboBox cbo_358
   End
   Begin VB.CommandButton cmd_370
   End
   Begin VB.TextBox txt_374
   End
   Begin VB.Label lbl_378
   End
   Begin VB.ComboBox cbo_37c
   End
   Begin VB.ComboBox cbo_380
   End
   Begin VB.ComboBox cbo_390
   End
   Begin VB.ComboBox cbo_394
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_39c
   End
   Begin VB.ComboBox cbo_acc_code
   End
   Begin VB.TextBox txt_3b0
   End
   Begin VB.ComboBox cbo_3b4
   End
   Begin MSComCtl2.DTPicker dtp_name
   End
   Begin VB.TextBox txt_3c4
   End
   Begin VB.TextBox txt_3c8
   End
   Begin VB.TextBox txt_3cc
   End
   Begin VB.TextBox txt_3d0
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_3f4
   End
   Begin Crystal.CrystalReport CrystalReport_3f8
   End
   Begin Crystal.CrystalReport CrystalReport_400
   End
   Begin Crystal.CrystalReport CrystalReport_404
   End
   Begin VB.ComboBox cbo_408
   End
   Begin Crystal.CrystalReport CrystalReport_410
   End
   Begin Crystal.CrystalReport CrystalReport_414
   End
   Begin Crystal.CrystalReport CrystalReport_418
   End
End
Attribute VB_Name = "frmRecPay2006"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRecPay2006 (Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm)
' SQL/ADO Procs : 47 (Total Procedures in Binary: 91)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_108 As Variant
Private mField_10c As Variant
Private mField_110 As Variant
Private mField_114 As Variant
Private mField_118 As Variant
Private mField_11c As Variant
Private mField_120 As Variant
Private mField_128 As Variant
Private mField_12c As Variant
Private mField_130 As Variant
Private mField_134 As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_13e As Variant
Private mField_148 As Variant
Private mField_14c As Variant
Private mField_150 As Variant
Private mField_154 As Variant
Private mField_158 As Variant
Private mField_15c As Variant
Private mField_15e As Variant
Private mField_160 As Variant
Private mField_1a4 As Variant
Private mField_1e4 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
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
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_da As Variant
Private mField_dc As Variant
Private mField_de As Variant
Private mField_e0 As Variant
Private mField_e2 As Variant
Private mField_e4 As Variant
Private mField_e6 As Variant
Private mField_e8 As Variant
Private mField_ea As Variant
Private mField_ec As Variant
Private mField_ee As Variant
Private mField_f0 As Variant
Private mField_f2 As Variant
Private mField_f4 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_015bebc0()
    If ctl_40c.Value = "" Then
        mField_64.MoveFirst
        mField_114 = ctl_40c!Name
    End If
End Sub

Public Sub cboAcc_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_44 As Variant
    Dim vVar_48 As Variant
    Dim vVar_50 As Variant
    Dim vVar_58 As Variant
    If ctl_40c.Value <> CrystalReport_404.Value Then
        MsgBox "Same Account Not Allowed", 64, "Message"
    End If
    mField_64.MoveFirst
    mField_64.Find "name = '" & ctl_40c.Value & "'"
    If mField_64.EOF = -1 Then
        MsgBox "Account Not Found In Master", 64, "Message"
    End If
    If "Y" = Trim(CrystalReport_404) Then
        MsgBox "Do Not Use Account Master ..Account Lock ", 64, "Message"
    End If
    If mField_d8 = 1 Then
        If CrystalReport_404 <> mField_f4 Then
            Me = "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
                "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_44 & "' " & _
                "  and acc_code = '" & mField_f4 & "' " & "order by format(vchdate,'yyyymmdd'),refno"
            Set rs_3c = New ADODB.Recordset
            mField_a8.Open mField_d4, 16, adOpenDynamic, adLockOptimistic
            If mField_a8.RecordCount > 0 Then
                MsgBox "BILL2BILL EXIST .. CAN NOT CHANGE PARTY", 64, "NESSAGE"
            End If
        End If
    End If
    Me = mField_4c
    txt_3cc.Text = Format(mField_4c, "##,##,##,##0.00") & IIf("C" = vVar_48, " Debit", " Credit")
    mRsAux.MoveFirst
    mRsAux.Find "parent_code = '" & "'"
    If Not mRsAux.EOF Then
        MsgBox "Group Account Not Allowed In Transaction", 0
    Else
        txt_374.Text = ""
        If mField_c0.RecordCount > 0 Then
            mField_c0.MoveFirst
            mField_c0.Find "acc_code = '" & "'"
            If Not mField_c0.EOF Then
                txt_374.Text = vVar_48 & "C" = vVar_48 & vVar_50 & Format(mField_4c, "##,##,##,##0.00") & _
                    IIf("C" = vVar_48, " Debit", " Credit") & vVar_58
            End If
        End If
        sVar_30 = "cboAcc_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cboAccHead_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    mField_68.MoveFirst
    mField_68.Find "name = '" & CrystalReport_404.Value & "'"
    If mField_68.EOF Then
        MsgBox "Account Name Not Found In Master", 64, "Message"
    End If
    If 0x4f9dc0 <> vVar_40 Then
    Else
        mField_e6 = 65535
        If mField_108 = "Payment" Then
            dtp_name.Value = 0x68030009
            Me = "select * from control " & "where prog_name = '" & dtp_name & "'"
            Call OpenRecordsetCon("select * from control " & "where prog_name = '" & dtp_name & _
                "'", "select * from control " & "where prog_name = '" & dtp_name & "'", gCon)
            If mField_44.RecordCount <= 0 Then
                mField_44.AddNew
                mField_44!prog_name = 10
                mField_44!no_1 = 7
                mField_44!Series = 12
                mField_44.Update
                mField_44.Requery
            End If
            Me = "select * from effline " & "where bt = 'PA' " & "  and bankname = '" & mField_68!acc_code & "'"
            Set rs_3c = New ADODB.Recordset
            mField_9c.Open mField_d4, 96, adOpenDynamic, adLockOptimistic
        End If
    End If
    sVar_30 = "cboAccHead_Validate"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub AddRecord_15c4d80()
    dtp_name.Value = 0
    If dtp_name.Value <> "" Then
        If Not (mField_c4.RecordCount) Then
            mField_c4.MoveFirst
        End If
        mField_c4.Find (("name = '" + UCase(dtp_name.Value)) + "'")
        If mField_c4.EOF Then
            MsgBox "Bank Name Not Found In Master, Add In Master ?", 36, "Data Add In Master"
            mField_c4.AddNew
            mField_c4!name = dtp_name.Value
            mField_c4.Update
            dtp_name.Value = 0
        End If
    End If
End Sub

Private Sub Proc_015c54f0()
    If Not ("" = Trim(CrystalReport1.Value)) Then
        mField_74.MoveFirst
        mField_74.Find "acc_code = '" & CrystalReport1.Value & "'"
        If mField_74.EOF Then
            MsgBox "Account Name Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_015c58c0()
    If mField_118 = 0x4f52a8 Then
        cbo_39c.Text = GetSeries()
    End If
End Sub

Private Sub Proc_015c5ab0()
    mField_4c.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
End Sub

Public Sub cbotranType_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    mField_4c.MoveFirst
    mField_4c.Find "name = '" & CrystalReport_410.Value & "'"
    If mField_4c.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        Me = "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and tran_type = '" & _
            vVar_40 & "' " & "order by bt,tran_type,vchno"
        Set rs_3c = New ADODB.Recordset
        mField_84.Open mField_d4, -16, adOpenDynamic, adLockOptimistic
        sVar_30 = "cbotranType_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cboVchNo_LostFocus()
    Dim sVar_34 As String
    Dim vVar_ac As Variant
    If "" = Trim(ctl_3fc) Then
        CrystalReport_410.Value = vVar_ac
    Else
        mField_80.MoveFirst
        mField_80.Find "tran_type = '" & ctl_3fc & "'"
        mField_80.Find "vchno = '" & ctl_3fc.Value & "'"
        If mField_80.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
        CrystalReport_410.Value = vVar_ac
        Call Proc_0070dd40(ctl_33c, 0)
        sVar_34 = "cboVchNo_LostFocus"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Bill2Bill_Click()
    Dim sVar_30 As String
    If mField_118 = "INQ." Then
    Else
        If "" = Trim(ctl_40c.Value) Then
        Else
            txt_334.Text = cbo_37c.Text
            txt_330.Text = "0.00"
            txt_334.Text = Format(Val(cbo_37c.Text), "#######0.00")
            sVar_30 = "Bill2Bill_Click"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cmdBill2Bill_LostFocus()
    Dim sVar_30 As String
    If mField_118 <> "Edit" Then
    Else
        Call Proc_0070dd40(ctl_33c, 4)
        txt_3c4.Text = CStr(0)
        mField_13c = 1
        Do
            txt_3c4.Text = CStr(Val(txt_3c4.Text))
        Loop
        sVar_30 = "cmdBill2Bill_LostFocus"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cmdDisc_Click()
    Dim sSqlQuery As String
    Dim sVar_38 As String
    MsgBox "Discount Entry Pending", 64, "Message"
    MsgBox "Whole Bill Adjusted", 64, "Message"
    Me = ctl_3e8.Value & "' " & "order by vchno"
    Me = ctl_3e4.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(ctl_3e4.Value & "' " & "order by vchno", ctl_3e4.Value & "' " & "order by vchno", gCon)
    If mField_b8.RecordCount > 0 Then
        mField_11c = 1
        If ctl_3e4.Value <> ctl_3e4 Then
            MsgBox "JV Already Present You Cannot Create Auto", 0
        End If
    End If
    mField_bc.Requery
    Me = Trim(Format((ctl_3e4 + 1), "#########0"))
    Me = Trim(Trim(Format((ctl_3e4 + 1), "#########0")))
    If Len(mField_120) <= 9 Then
        Me = Trim(Trim(Format((ctl_3e4 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((ctl_3e4 + 1), "#########0"))))
    End If
    mField_bc!no_1 = 516
    mField_bc.Update
    mField_bc.Requery
    Me = ctl_3e4
    ctl_3dc.WindowTitle = 1
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_120 & "' " & "  and id_no = '" & ctl_3e4 & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_120 & "' " & "  and id_no = '" & ctl_3e4 & "' ", "select * from inf " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "' " & _
        "  and id_no = '" & ctl_3e4 & "' ", gCon)
    If mField_b4.RecordCount > 0 Then
        mField_b4.Delete
    End If
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_120 & "'  and id_no = '" & ctl_3e4 & "' "
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_120 & "'  and id_no = '" & ctl_3e4 & "' ", "select * from eff " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "'  and id_no = '" & _
        ctl_3e4 & "' ", gCon)
    Do
        If CrystalReport_414.Value <> ctl_3e4 Then
            mField_78.MoveFirst
            mField_78.Find "acc_code = '" & ctl_3e4 & "'"
            ctl_3dc.WindowTitle = "acc_code = '" & ctl_3e4
            If 0 = ctl_3e4 Then
                ctl_3dc.Value = "- Less"
            Else
                ctl_3dc.Value = "+ Add"
            End If
            ctl_3dc.Value = CStr(Me)
            ctl_3dc.Value = ctl_3e4
        End If
        mField_78.Requery
        mField_7c.Requery
        mField_7c.MoveFirst
        mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
        Me = ctl_3e4
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & mField_148 & "'"
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
            If Not mField_7c.EOF Then
                If "C" = ctl_3e4 Then
                    mField_7c!db_amt = 1308
                Else
                    mField_7c!cr_amt = 1372
                End If
                Call Proc_00707580()
                mField_7c!cl_bal = 1460
                Call Proc_00707660()
                mField_7c!cl_dbcr = 1504
                If 0 < ctl_3e4 Then
                    mField_7c!cl_bal = 1568
                End If
                mField_7c.Update
            End If
            Me = ctl_3e4
            If "A000000000" = ctl_3e4 Then
                mField_13e = 1
            Else
            End If
            mField_13e = 1
        Loop
        mField_b0.Delete
        mField_b0.MoveNext
    Loop
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_120 & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_120 & "' ", "select * from inf " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "' ", gCon)
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_120 & "'"
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_120 & "'", "select * from eff " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "'", gCon)
    If mField_74.RecordCount > 0 Then
        mField_74.MoveFirst
    End If
    Do
        ctl_3dc.WindowTitle = ctl_3dc.WindowTitle
        ctl_3dc.Value = "- Less"
        ctl_3dc.Value = CStr(ctl_3dc.WindowTitle)
        ctl_3dc.Value = ctl_3dc
        ctl_3dc.Value = CStr(0)
        ctl_3dc.Value = ctl_3dc
        ctl_3dc.Value = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
            "  and vchno = '" & mField_120 & "'"
        ctl_3dc.Value = ctl_3e8.Value
        mField_74.MoveNext
    Loop
    sVar_38 = "cmdDisc_Click"
    sSqlQuery = "select * from jvxref "
    sSqlQuery = "where bt1 = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cmdDiscReturn_Click()
    Dim sVar_30 As String
    MsgBox "First Clear Discount/Excess Entry", 64, "Message"
    mField_b4.Close
    mField_b0.Close
    sVar_30 = "cmdDiscReturn_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_15d2c90()
    mField_d4 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.bt = d.bt " & "  and a.id_no = d.id_no "
    If CrystalReport_3f4.Value <> "" Then
        mField_d4 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & _
            CrystalReport_3f4.Value & "' "
    End If
    If CrystalReport_3f8.Value <> "" Then
        mField_d4 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & _
            CrystalReport_3f4.Value & "' " & "  and d.acc_code = '" & CrystalReport_3f8.Value & "' "
    End If
    If cbo_358.Text <> "" Then
        mField_d4 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & _
            CrystalReport_3f4.Value & "' " & "  and d.acc_code = '" & CrystalReport_3f8.Value & "' " & _
            "  and trim(a.vchno) = '" & cbo_358.Text & "' "
    End If
    If cbo_350.Text <> "" Then
        mField_d4 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & _
            CrystalReport_3f4.Value & "' " & "  and d.acc_code = '" & CrystalReport_3f8.Value & "' " & _
            "  and trim(a.vchno) = '" & cbo_358.Text & "' " & "  and trim(a.refno) = '" & cbo_350.Text & _
            "' "
    End If
    mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
        "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
        "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
        "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
        "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
        "                        ON (INF.ID_NO = EFF.ID_NO) " & _
        "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' "
    If CrystalReport_3f4.Value <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' "
    End If
    If CrystalReport_3f8.Value <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
            CrystalReport_3f8.Value & "' "
    End If
    If cbo_358.Text <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
            CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' "
    End If
    If cbo_350.Text <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
            CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & _
            "  and trim(inf.refno) = '" & cbo_350.Text & "' "
    End If
    If cbo_348.Text <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
            CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & _
            "  and trim(inf.refno) = '" & cbo_350.Text & "' " & "  and trim(effline.chqno) = '" & _
            cbo_348.Text & "' "
    End If
    If ctl_35c.Text <> "" Then
        mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
            "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
            "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
            "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
            "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
            "                        ON (INF.ID_NO = EFF.ID_NO) " & _
            "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
            "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
            CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & _
            "  and trim(inf.refno) = '" & cbo_350.Text & "' " & "  and trim(effline.chqno) = '" & _
            cbo_348.Text & "' " & "  and format(effline.chqdate,'yyyymmdd') = '" & _
            Format(ctl_35c.Text, "yyyymmdd") & "' "
    End If
    mField_d4 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
        "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
        "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
        "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
        "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
        "                        ON (INF.ID_NO = EFF.ID_NO) " & _
        "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
        "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
        CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & _
        "  and trim(inf.refno) = '" & cbo_350.Text & "' " & "  and trim(effline.chqno) = '" & cbo_348.Text & _
        "' " & "  and format(effline.chqdate,'yyyymmdd') = '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
        "  and eff.tran_amt = " & cbo_344.Text & " "
    Call OpenRecordset(mField_d0, "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & _
        "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
        "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
        "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & _
        "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
        "                        ON (INF.ID_NO = EFF.ID_NO) " & _
        "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & _
        "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & _
        CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & _
        "  and trim(inf.refno) = '" & cbo_350.Text & "' " & "  and trim(effline.chqno) = '" & cbo_348.Text & _
        "' " & "  and format(effline.chqdate,'yyyymmdd') = '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & _
        "  and eff.tran_amt = " & cbo_344.Text & " ")
End Sub

Private Sub PrintReport_15d4eb0()
    Dim vVar_220 As Variant
    Dim vVar_7c As Variant
    Dim vVar_ac As Variant
    CrystalReport_418.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_bob_boxdt.rpt"
    CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_union.rpt"
    CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_hdfc.rpt"
    CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_icici.rpt"
    CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_INDU.rpt"
    If -1 = 0 Then
        CrystalReport_418.ReportFileName = App.Path & "\Reports\chq_bob_boxdt.rpt"
        If -1 <> 0 Then
            CrystalReport_418.SelectionFormula = "{EFF.BT} = '" & App.Path & "\Reports\chq_bob_boxdt.rpt" & _
                "' and {EFF.Tran_Type} = '" & vVar_7c & "' and {EFF.VchNo} = '" & vVar_ac & _
                "' and {EFF.DBCR} = 'C'"
            CrystalReport_418.Value = gConStr
            CrystalReport_418.UserName = "admin"
            CrystalReport_418.Password = App.Path & "\Reports\chq_bob_boxdt.rpt" & gDbPassword
            Call Proc_0071ce80()
            CrystalReport_418.Value = "mamt = '" & UCase(mField_80!tran_amt) & " ONLY'"
            MsgBox "A/C PAYEE'S Cheque ?", 36, "MARK AS A/C PAYEE'S ?"
            If MsgBox "A/C PAYEE'S Cheque ?", 36, "MARK AS A/C PAYEE'S ?" <> 6 Then
                CrystalReport_418.Value = "macpay = 1"
                If "" = Trim(CrystalReport_414.Value) Then
                    CrystalReport_418.Value = "macpay = 0"
                    If 0x4f2078 = Trim(0x18930ec) Then
                        CrystalReport_418.Value = "mpartyname = 'SELF'"
                    Else
                        CrystalReport_418.Value = "mpartyname = 'BY CASH'"
                        CrystalReport_418.Value = "mpartyname = '" & UCase(CrystalReport_414.Value) & "'"
                        CrystalReport_418.Value = "mpartyname = 'SELF'"
                        CrystalReport_418.Value = "mpartyname = '" & UCase(CrystalReport_414.Value) & "'"
                    End If
                End If
            End If
            Me = Format(mField_80!vchdate, "ddmmyyyy")
            Me = Mid(Format(mField_80!vchdate, "ddmmyyyy"), 1, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 2, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 3, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 4, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 5, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 6, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 7, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 8, 1)
            CrystalReport_418.Value = "mDate = '" & Mid(Format(mField_80!vchdate, "ddmmyyyy"), 1, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 2, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 3, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 4, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 5, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 6, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 7, 1) & " " & _
                Mid(Format(mField_80!vchdate, "ddmmyyyy"), 8, 1) & "'"
            CrystalReport_418.Action = 1
        Else
            MsgBox "Cheque Not Print Use Manual Writing", vVar_220
        End If
    End If
End Sub

Private Sub AddRecord_15d71c0()
    Dim rs_54 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_128 As Variant
    If cmd_318 <> 0 Then
        MsgBox "Discount Entry Pending", 64, "Message"
    End If
    MsgBox "Adjusted Amount Is Less Then " & mField_108 & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Less Adjustment"
    MsgBox "Adjusted Amount Is More Then " & mField_108 & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Excess Adjustment"
    mField_d4 = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & _
        "  and acc_code = '" & mField_110 & "' " & "order by vchno"
    mField_d4 = "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_54 = New ADODB.Recordset
    mField_d4 = "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & _
        "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & mField_110 & "' " & _
        "order by vchno"
    Set rs_54 = New ADODB.Recordset
    mField_d4 = "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_110 & "' " & _
        "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        If mField_58 = 0 Then
            mField_d4 = "vchno = '" & mField_4c & "'"
        End If
    Loop
    mField_d4 = "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "' " & "  and Acc_code = '" & "' " & "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        If rs_54 = 0 Then
            mField_d4 = "vchno = '" & "'"
        End If
    Loop
    Do
        If -1 <> 0 Then
        Else
            ctl_3ec.WindowTitle = ctl_3ec.WindowTitle
        End If
        ctl_3ec.Value = mField_64!acc_code
        ctl_3ec.Value = ctl_3e4.Value
        mField_d4 = "update inf " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        gCon.Execute "update inf " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        mField_d4 = "update eff " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "' " & "  and acc_code = '" & ctl_3e4.Value & "'"
        gCon.Execute "update eff " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "' " & "  and acc_code = '" & ctl_3e4.Value & "'"
        mField_d4 = "update eff " & "set acc_code2 = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "' " & "  and acc_code2 = '" & ctl_3e4.Value & "'"
        gCon.Execute "update eff " & "set acc_code2 = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "' " & "  and acc_code2 = '" & ctl_3e4.Value & "'"
        mField_d4 = "update pth " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        gCon.Execute "update pth " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        mField_d4 = "update billhist " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        gCon.Execute "update billhist " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & _
            ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & _
            ctl_3e4.Value & "'"
        If Not (rs_54.RecordCount) Then
            rs_54.MoveFirst
        End If
        rs_54.Find "vchno = '" & ctl_3e4.Value & "'"
        If rs_54.EOF Then
            rs_54.AddNew
        End If
        rs_54!bt = mField_150
        rs_54!bt = ctl_3e4.Value
        rs_54!id_no = cbo_39c.Text
        rs_54!VchNo = ctl_3e4.Value
        rs_54!vchdate = ctl_3e4.Value
        rs_54!refno = ctl_3e4.Value
        If IsNull(ctl_3e4.Value) Then
            rs_54!refdate = ctl_3e4.Value
        End If
        rs_54!uid = ctl_3e4.Value
        rs_54!our_uid = mField_12c
        rs_54!our_vchno = cbo_no_1.Text
        rs_54!our_vchdate = ctl_38c.Text
        rs_54!our_tran_type = mField_4c!tran_type
        rs_54!tran_type = ctl_3e4.Value
        If Not (rs_54.RecordCount) Then
            mField_d4 = "bt = '" & ctl_3e4.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & _
                rs_54!tran_type & "'"
            mField_a0.Filter = "bt = '" & ctl_3e4.Value & "' and vchno = '" & rs_54!VchNo & _
                "' and tran_type = '" & rs_54!tran_type & "'"
        Else
        End If
        If Not mField_a0.EOF Then
            rs_54!bill_amt = mField_a0!tran_amt
        Else
            rs_54!bill_amt = Val(ctl_3e4.Value)
        End If
        mField_a0.Filter = ""
        rs_54!total_amt = Val(txt_334.Text)
        rs_54!adj_amt = Val(ctl_3e4.Value)
        rs_54!disc_amt = Val(ctl_3e4.Value)
        rs_54!excess_amt = Val(ctl_3e4.Value)
        rs_54.Update
        rs_54.AddNew
        rs_54!bt = ctl_3e4.Value
        rs_54!bt = IIf(0, "RE", "PA")
        rs_54!id_no = cbo_39c.Text
        rs_54!VchNo = cbo_no_1.Text
        rs_54!vchdate = ctl_38c.Text
        rs_54!refno = ctl_3e4.Value
        If IsNull(ctl_3e4.Value) Then
            rs_54!refdate = ctl_3e4.Value
        End If
        rs_54!uid = mField_12c
        rs_54!our_uid = ctl_3e4.Value
        rs_54!our_vchno = ctl_3e4.Value
        rs_54!our_vchdate = ctl_3e4.Value
        rs_54!our_tran_type = ctl_3e4.Value
        rs_54!tran_type = mField_4c!tran_type
        rs_54!acc_code = mField_64!acc_code
        rs_54!bill_amt = Val(ctl_3e4.Value)
        rs_54!total_amt = Val(txt_334.Text)
        rs_54!adj_amt = Val(ctl_3e4.Value)
        rs_54!disc_amt = Val(ctl_3e4.Value)
        rs_54!excess_amt = Val(ctl_3e4.Value)
        rs_54.Update
        If mField_108 = "Receipt" Then
            If 0 <= Trim(ctl_3e4.Value) Then
                If 0 <= Trim(ctl_3e4.Value) Then
                    cbo_acc_code.Text = cbo_acc_code.Text & Trim(ctl_3e4.Value) & "'"
                End If
            End If
        End If
    Loop
    If Not (rs_54.RecordCount) Then
        Do
            Do
                If Not mField_a0.EOF Then
                    mField_d4 = "vchno = '" & ctl_3e4.Value & "'"
                End If
            Loop
        Loop
    End If
    Call Proc_0070dd40(ctl_33c, 4)
    sSqlQuery = "where bt <> 'CN' "
End Sub

Private Sub Proc_015e4b10()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_d0.RecordCount > 0 Then
        mField_4c.MoveFirst
        mField_4c.Find "tran_type = '" & vVar_24 & "'"
        If mField_4c.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmRecPay2006", "Proc_015e4b10", Err.Number, Err.Description)
End Sub

Private Sub QueryData_15e6230()
    Dim rs_18 As ADODB.Recordset
    mField_d4 = "select * from billhist " & "where bt = '" & ctl_3e8.Value & "' " & "  and vchno = '" & _
        ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'"
    Call OpenRecordset(rs_18, "select * from billhist " & "where bt = '" & ctl_3e8.Value & "' " & _
        "  and vchno = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'")
    mField_e0 = cmd_300
    ctl_3e8.Value = rs_18!VchNo
    ctl_3e8.Value = Format(rs_18!vchdate, "dd/mm/yyyy")
    ctl_3e8.Value = IIf(8, "", rs_18!refno)
    ctl_3e8.Value = Format(rs_18!refdate, "dd/mm/yyyy")
    ctl_3e8.Value = Format(rs_18!tran_amt, "#######0.00")
    ctl_3e8.Value = Format(rs_18!adj_amt, "#######0.00")
    ctl_3e8.Value = rs_18!bt
    ctl_3e8.Value = rs_18!tran_type
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    mField_d4 = "select * from trantype " & "where bt = '" & rs_18!bt & "' " & "  and tran_type ='" & _
        rs_18!tran_type & "'"
    Call OpenRecordsetCon(mField_54, "select * from trantype " & "where bt = '" & rs_18!bt & "' " & _
        "  and tran_type ='" & rs_18!tran_type & "'", gCon)
    If Not (mField_54.RecordCount) Then
        ctl_3e8.Value = mField_54!ShortName
    End If
    rs_18.Close
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_44 As String
    Dim vVar_9c As Variant
    Dim vVar_d0 As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If mField_118 = "INQ." Then
        CrystalReport_414.Value = vVar_d0
    End If
    If 0x1893150 = CrystalReport_414 Then
        If "CBOACC" = UCase(vVar_9c) Then
            Call Proc_00708900()
        Else
            Call Proc_00708900()
        End If
    End If
    If 0x1893170 = 9 Then
        mField_68.Requery
        mField_6c.Requery
        mField_64.Requery
        mField_74.Requery
        mRsAux.Requery
        Me = CrystalReport_404.Value
        CrystalReport_404.Value = vVar_d0
        CrystalReport_404.ReportFileName = "acc_code"
        CrystalReport_404.Value = vVar_d0
        Me = CrystalReport1.Value
        CrystalReport1.Value = vVar_d0
        CrystalReport1.ReportFileName = "acc_code"
        Me = CrystalReport1.Value
        txt_330.Text = CStr(0)
        mField_13c = 1
        Do
            txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
        Loop
        txt_334.Text = Format(0, "######0.00")
    Else
        If Me = gVar_1893180 Then
            If "CBOACC" = UCase(CrystalReport_414.Value) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    Call Proc_00708900()
                Else
                    If "CBOACCHEAD" = UCase(New Object) Then
                        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                        Else
                            Call Proc_007074d0()
                            sVar_44 = "Form_KeyDown"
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
    Dim rs_3c As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_2c As Variant
    Dim vVar_58 As Variant
    Dim vVar_b8 As Variant
    Dim vVar_c0 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = gDefaultTranType
    Me = IIf(0, "RE", "PA")
    If mField_108 = "Receipt" Then
        sVar_24 = "Receipt"
        Call CheckUserFormRights()
        txt_3b0.Text = "SLIP Dt."
    Else
        sVar_24 = "Payment"
        Call CheckUserFormRights()
        txt_3b0.Text = "Ref. Dt."
    End If
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_d4, "Bank  /  Cash  " & mField_108 & "  Maintanence", "All Party", Me
    Me = "select * from control where prog_name = 'JV'"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_d4, "Bank  /  Cash  " & mField_108, vVar_2c, Me
    Me = "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_80.Open mField_d4, 0, adOpenForwardOnly, 0
    Me = "select * from addr "
    Call OpenRecordset("select * from addr ", "select * from addr ")
    Me = "Select * from infrem " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_88.Open mField_d4, vVar_c0, vVar_b8, adLockOptimistic
    Me = "Select * from eff " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by vchno,tran_type"
    Set rs_3c = New ADODB.Recordset
    mField_8c.Open mField_d4, 4, adOpenDynamic, adLockOptimistic
    Me = "Select * from eff " & "where bt = 'JV'" & "  and tran_type = '00' " & "order by vchno,tran_type"
    Set rs_3c = New ADODB.Recordset
    mField_b0.Open mField_d4, 36, adOpenDynamic, adLockOptimistic
    Me = "Select * from inf " & "where bt = 'JV'" & "  and tran_type = '00' " & "order by vchno,tran_type"
    Set rs_3c = New ADODB.Recordset
    mField_b4.Open mField_d4, 68, adOpenDynamic, adLockOptimistic
    Me = "Select * from effline " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,id_no,tran_type"
    Set rs_3c = New ADODB.Recordset
    mField_94.Open mField_d4, 100, adOpenDynamic, adLockOptimistic
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_d4, 132, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_64.Open mField_d4, 164, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    mField_7c.Open mField_d4, 196, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_78.Open mField_d4, 228, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    mField_70.Open mField_d4, 260, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & _
        "where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))" & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_d4, 292, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_b8
    CrystalReport1.ReportFileName = "acc_code"
    Me = "Select * from accmst " & "where acc_type between '03' and '05' " & "  and grp_flag <> 'Y' " & _
        "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_6c.Open mField_d4, vVar_c0, vVar_b8, ""
    CrystalReport_404.Value = vVar_b8
    CrystalReport_404.ReportFileName = "acc_code"
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_d4, vVar_c0, vVar_b8, ""
    CrystalReport_404.ReportFileName = "acc_code"
    Me = "Select * from trantype " & "where bt = 'JV' " & "  and tran_type = '00'"
    Set rs_3c = New ADODB.Recordset
    mField_bc.Open mField_d4, vVar_c0, vVar_b8, ""
    Me = "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mField_4c.Open mField_d4, vVar_b8, adOpenDynamic, adLockOptimistic
    CrystalReport_400.Value = vVar_b8
    CrystalReport_400.ReportFileName = 0x4f783c
    If mField_4c.RecordCount = 1 Then
        CrystalReport_400.Value = vVar_58
    End If
    CrystalReport_410.Value = vVar_b8
    CrystalReport_410.ReportFileName = 0x4f783c
    CrystalReport_3f4.Value = vVar_b8
    CrystalReport_3f4.ReportFileName = "tran_type"
    CrystalReport_3f8.Value = vVar_b8
    CrystalReport_3f8.ReportFileName = "Acc_code"
    Me = "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mSql.Open mField_d4, vVar_c0, vVar_b8, "Name"
    Me = "select name from bank order by name"
    Set rs_3c = New ADODB.Recordset
    mField_c4.Open mField_d4, vVar_b8, vVar_b8, "Name"
    If mField_c4.RecordCount > 0 Then
        mField_c4.MoveFirst
    End If
    Do
        If Not mField_c4.EOF Then
            mField_c4.MoveNext
        End If
    Loop
    If mField_80.RecordCount > 0 Then
        mField_80.MoveLast
    End If
    Call Proc_00705630()
    If mField_80.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    CrystalReport_414.Value = vVar_b8
    mField_e4 = 65535
    If -1 = 0x1893138 Then
        CrystalReport_410.Value = vVar_b8
    End If
    Me = "INQ."
    Me = ""
    sVar_30 = "Form_Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_015ef990()
    Dim vVar_28 As Variant
    Dim vVar_88 As Variant
    CrystalReport_414.WindowTitle = 1
    CrystalReport_414.Value = vVar_28
    CrystalReport_414.Value = CrystalReport_414
    CrystalReport_414.Value = vVar_88
    CrystalReport_414.Value = 1200
    CrystalReport_414.Value = 0
    CrystalReport_414.Value = "Account Name"
    CrystalReport_414.Value = "Narration"
    CrystalReport_414.Value = "Amount"
    CrystalReport_414.Value = "Bank Name"
    CrystalReport_414.Value = "Cheque No."
    CrystalReport_414.Value = "Cheque Date"
    CrystalReport_414.Value = "Account Code"
    CrystalReport_414.Value = "Bank Date"
    ctl_3ec.WindowTitle = 0
    mField_e2 = 65535
End Sub

Private Sub Proc_015f0240()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
End Sub

Public Sub msfBill_DblClick()
    Dim sVar_44 As String
    Dim vVar_24c As Variant
    MsgBox "Discount Entry Pending", 64, "Message"
    If lbl_30c <> ctl_3e8.Value Then
        MsgBox "Party Change In BILL....Continue ?", 36, "Confirmation For Party Change"
        If MsgBox "Party Change In BILL....Continue ?", 36, "Confirmation For Party Change" <> 6 Then
            If lbl_30c <> ctl_3e8.Value Then
                MsgBox "Party Group Not Match ....  Still Continue ?", 36, "Confirmation For Party Group Change"
            End If
        Else
        End If
    End If
    If ctl_3e4.WindowTitle <> 1 Then
        Do
            If 0 <> ctl_3e8.Value Then
                mField_de = Me
            Else
            End If
        Loop
    End If
    cbo_310.Text = Format(Val(ctl_3e8.Value), "#######0.00")
    cbo_310.Text = Format(Val(txt_334.Text), "#######0.00")
    cbo_310.AddItem vVar_24c
    sVar_44 = "msfBill_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_15f2ff0(ByRef pArg1 As Variant)
    Dim rs_18 As ADODB.Recordset
    If pArg1 = 2 Then
        MsgBox "Do You Want To Edit Bill : " & ctl_3e8.Value & "   ?", 36, "Confermation"
        If MsgBox "Do You Want To Edit Bill : " & ctl_3e8.Value & "   ?", 36, "Confermation" <> 6 Then
            If ctl_3e8.Value <> "PU" Then
                Me = "select id_no from inf " & "where bt = '" & ctl_3e8.Value & "' " & "  and vchno = '" & _
                    ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'"
                Call OpenRecordsetCon(rs_18, "select id_no from inf " & "where bt = '" & ctl_3e8.Value & _
                    "' " & "  and vchno = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & _
                    "'", gCon)
                rs_18.Close
                Me = "select name from trantype " & "where bt = '" & ctl_3e8.Value & "' " & _
                    "  and tran_type = '" & ctl_3e8.Value & "'"
                Call OpenRecordsetCon(rs_18, "select name from trantype " & "where bt = '" & ctl_3e8.Value & _
                    "' " & "  and tran_type = '" & ctl_3e8.Value & "'", gCon)
            End If
            MsgBox "You Can Edit Only BILLS", 64, "Bills Require"
        End If
    End If
End Sub

Public Sub msfBillSele_DblClick()
    Dim rs_90 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_68 As String
    Dim vVar_1b0 As Variant
    Dim vVar_558 As Variant
    MsgBox "Discount Entry Pending", 64, "Message"
    mField_de = cmd_318
    MsgBox "Delete Current Line   From Selection ? ", 4, "Confirmation For Delete Bill From Selection"
    Me = vVar_1b0 & ctl_3e4.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(Me, Me, gCon)
    Do
        ctl_3dc.WindowTitle = 1
        Me = "select * from inf " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & _
            "' " & "  and vchno = '" & ctl_3e4 & "' "
        Call OpenRecordsetCon("select * from inf " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & _
            mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & "' ", "select * from inf " & "where bt = '" & _
            ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & _
            "' ", gCon)
        If mField_b4.RecordCount > 0 Then
            mField_b4.Delete
        End If
        Me = "select * from eff " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & _
            "' " & "  and vchno = '" & ctl_3e4 & "' "
        Call OpenRecordsetCon("select * from eff " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & _
            mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & "' ", "select * from eff " & "where bt = '" & _
            ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & _
            "' ", gCon)
        Do
            If mField_f4 <> ctl_3e4 Then
                mField_78.MoveFirst
                mField_78.Find "acc_code = '" & ctl_3e4 & "'"
                ctl_3dc.WindowTitle = "acc_code = '" & ctl_3e4
                ctl_3dc.Value = CStr(Me)
                ctl_3dc.Value = ctl_3e4
            End If
            mField_78.Requery
            mField_7c.Requery
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
            Me = ctl_3e4
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
                If "C" = ctl_3e4 Then
                    mField_7c!db_amt = 596
                Else
                    mField_7c!cr_amt = 660
                End If
                Call Proc_00707580()
                mField_7c!cl_bal = 748
                Call Proc_00707660()
                mField_7c!cl_dbcr = 792
                If 0 < ctl_3e4 Then
                    mField_7c!cl_bal = 856
                End If
                mField_7c.Update
                Me = ctl_3e4
                If "A000000000" = ctl_3e4 Then
                    mField_13e = 1
                Else
                End If
                mField_13e = 1
            Loop
            mField_b0.Delete
            mField_b0.MoveNext
        Loop
        Do
            If 0 <> ctl_3dc.Value Then
                ctl_3dc.Value = ""
            End If
        Loop
        Do
            Do
                If ctl_3dc.Value <> "" Then
                    Do
                        Do
                            ctl_3dc.Value = ctl_3dc.Value
                        Loop
                    Loop
                    ctl_3dc.WindowTitle = vVar_558
                Else
                End If
            Loop
        Loop
        mField_b8.Delete
        mField_b8.MoveNext
    Loop
    Do
        If 0 <> ctl_3e4.Value Then
            txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
            txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
            ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
        Else
        End If
    Loop
    Me = ctl_3e4.Value & "' " & "  and acc_code = '" & ctl_3e8 & "' " & "  and vchno = '" & ctl_3e4.Value & _
        "' " & "  and tran_type = '" & ctl_3e4.Value & "' " & "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_90 = New ADODB.Recordset
    mField_a4.Open mField_d4, 1792, adOpenDynamic, adLockOptimistic
    mField_a4.MoveFirst
    mField_a4.Find "vchno = '" & ctl_3e4.Value & "'"
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    mField_e0 = ctl_3e8
    ctl_3e8.Value = ctl_3e8
    ctl_3e8.Value = Format(ctl_3e8, "dd/mm/yyyy")
    ctl_3e8.Value = IIf("", "", ctl_3e8)
    ctl_3e8.Value = Format(0, "dd/mm/yyyy")
    ctl_3e8.Value = Format(0, "#######0.00")
    ctl_3e8.Value = Format(((0 - Val(ctl_3e4.Value)) - Val(ctl_3e4.Value)), "#######0.00")
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & ctl_3e8 & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & ctl_3e8 & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & ctl_3e8 & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3e8.Value = ctl_3e8
    End If
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & ctl_3e8 & "'"
    If Not mField_70.EOF Then
        ctl_3e8.Value = ctl_3e8
    End If
    ctl_3e8.Value = ctl_3e8
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    mField_e0 = ctl_3e8
    ctl_3e8.Value = ctl_3e4.Value
    ctl_3e8.Value = CStr(0)
    ctl_3e8.Value = ctl_3e4.Value
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    ctl_3e8.Value = ctl_3e4.Value
    Me = ctl_3e4.Value & "'"
    Call OpenRecordsetCon(ctl_3e4.Value & "'", ctl_3e4.Value & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3e8.Value = ctl_3e8
    End If
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
    ctl_3e4.Value = ctl_3e4.Value
    ctl_3e4.WindowTitle = ctl_3e4.WindowTitle
    mField_de = ctl_3e4
    sVar_68 = "msfBillSele_DblClick"
    sSqlQuery = "select * from jvxref "
    sSqlQuery = "where bt1 =  '"
    sSqlQuery = "select * from billhist "
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfDisc_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_f0 = 1 Then
    Else
        mField_f0 = 1
        mField_f2 = ctl_3dc
        dtp_324.Value = ctl_3dc.Value
        CrystalReport1.Value = vVar_68
        cbo_320.Text = ctl_3dc.Value
        mField_74.MoveFirst
        mField_74.Find "name = '" & CrystalReport1.Value & "'"
        If mField_74.EOF Then
            MsgBox "Data Error", 64, "Message"
        Else
            sVar_44 = "msfDisc_DblClick"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016061c0()
    Dim vVar_38 As Variant
    Dim vVar_9c As Variant
    Dim vVar_f0 As Variant
    If CrystalReport_414.Value <> 1 Then
        If CrystalReport_414.WindowTitle <> 1 Then
            CrystalReport_414.Value = vVar_9c
        End If
    End If
    If mField_d8 = 1 Then
        CrystalReport_414.Value = vVar_9c
    End If
    mField_d8 = 1
    CrystalReport_414.Value = vVar_9c
    mField_da = CrystalReport_414
    cbo_3b4.Text = CrystalReport_414.Value
    cbo_37c.Text = CrystalReport_414.Value
    dtp_name.Value = CrystalReport_414.Value
    cbo_380.Text = CrystalReport_414.Value
    CrystalReport_414.Value = vVar_9c
    mField_64.MoveFirst
    mField_64.Find "name = '" & ctl_40c.Value & "'"
    If mField_64.EOF = -1 Then
        MsgBox "Please Not Save This Entry " & ctl_40c.Value & "Contect System Developer", 64, "Message"
    End If
    Me = vVar_38
    MsgBox CStr(vVar_f0) & " :- " & "name = '" & ctl_40c.Value, 16, "Error"
End Sub

Private Sub Proc_01609390()
    If "" = Trim(cbo_37c) Then
        cbo_37c.Text = "0.00"
    End If
    If cbo_37c <> 0 Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        cbo_37c.Text = Format(Val(cbo_37c.Text), "######0.00")
    End If
End Sub

Public Sub txtBillTrn_LostFocus()
    Dim sVar_44 As String
    txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    ctl_3e4.WindowTitle = ctl_3e4.WindowTitle
    ctl_3e4.Value = ctl_3e8.Value
    ctl_3e4.Value = cbo_310.Text
    ctl_3e4.Value = ctl_3e8.Value
    ctl_3e4.Value = Format(Val(ctl_3e4.Value), "#######0.00")
    ctl_3e4.Value = ctl_3e8.Value
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    cbo_310.Text = ""
    sVar_44 = "txtBillTrn_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0160eff0()
    If mField_108 = "Payment" Then
        If mField_e6 = -1 Then
            mField_9c.Find "chqno = '" & cbo_380.Text & "'"
            If Not mField_9c.EOF Then
                MsgBox "Chaque No All Ready Exist In system" & cbo_380 & _
                    "Still Add This No. ?", 36, "Duplicate Chq. No"
            End If
        End If
    End If
End Sub

Public Sub txtDiscAcc_LostFocus()
    Dim sVar_34 As String
    Dim vVar_98 As Variant
    If mField_f0 = 1 Then
        ctl_3dc.Value = dtp_324.Value
        ctl_3dc.Value = Format(0, "JV")
        ctl_3dc.Value = CrystalReport1.Value
        ctl_3dc.Value = CStr(Val(cbo_320.Text))
        ctl_3dc.Value = CrystalReport1.Value
        ctl_3dc.Value = 0
        ctl_3dc.Value = ctl_3e8.Value
        Do
            Do
                ctl_3dc.Value = ctl_3dc.Value
            Loop
        Loop
        ctl_3dc.WindowTitle = ctl_3dc.WindowTitle
        mField_f2 = ctl_3dc
    Else
    End If
    ctl_3dc.WindowTitle = ctl_3dc.WindowTitle
    mField_f2 = ctl_3dc
    ctl_3dc.Value = dtp_324.Value
    ctl_3dc.Value = Format(0, "JV")
    ctl_3dc.Value = CrystalReport1.Value
    ctl_3dc.Value = CStr(Val(cbo_320.Text))
    ctl_3dc.Value = CrystalReport1.Value
    ctl_3dc.Value = 0
    ctl_3dc.Value = ctl_3e8.Value
    CrystalReport1.Value = vVar_98
    cbo_320.Text = ""
    sVar_34 = "txtDiscAcc_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01612050()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_39c)) Then
        If mField_118 = "Edit" Then
            mField_80.Find "id_no = '" & cbo_39c.Text & "'"
            If mField_80.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_118 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub AddRecord_1613270()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mField_4c!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_d4 = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_38c.Text, "yyyymm") & "'", gCon)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mField_4c!bt
        mField_48!tran_type = mField_4c!tran_type
        mField_48!ser_val = Format(ctl_38c.Text, "yyyymm")
        mField_48!no_1 = 0
        mField_48.Update
    End If
    mField_d4 = "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_38c.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_38c.Text, "yymmdd") & "'", gCon)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mField_4c!bt
        mField_48!tran_type = mField_4c!tran_type
        mField_48!ser_val = Format(ctl_38c.Text, "yymmdd")
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub QueryData_1615140()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_38 As Variant
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If mField_118 = 0x4f52a8 Then
            cbo_no_1.Text = Trim(cbo_no_1)
            If cbo_no_1 <> 0 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
            Else
            End If
        End If
        If mField_118 = 0x4f52a8 Then
            mField_d4 = "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
                "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mField_4c!tran_type & _
                "' " & "order by bt,vchno"
            Set rs_20 = New ADODB.Recordset
            rs_20.Open "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & _
                cbo_no_1.Text & "' " & "  and tran_type = '" & mField_4c!tran_type & "' " & _
                "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
            If Not (rs_20.RecordCount) Then
                MsgBox "Voucher No Already Exist" & "RE" & "Please Submit Another Voucher No ", 64, "Message"
                cbo_no_1.AddItem vVar_38
            End If
        End If
    End If
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_50 As Variant
    Dim vVar_a4 As Variant
    If mField_6c.RecordCount <= 0 Then
        MsgBox "No Bank / Cash Data Define" & vVar_50 & "First Define Bank / Cash Data", 64, "Message"
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_68.Requery
            mField_6c.Requery
            mField_64.Requery
            mRsAux.Requery
            CrystalReport_404.Value = vVar_a4
            CrystalReport_404.ReportFileName = "acc_code"
        Else
            sVar_24 = "00011000001"
            Call Proc_00706fc0()
            Me = CrystalReport_404.Value
            CrystalReport_404.Value = vVar_a4
            mField_ee = 1
            txt_3c4.Text = "N"
            Me = 0x4f52a8
            Call Proc_00705630()
            mRs.BeginTrans
            gCon.BeginTrans
            sVar_30 = "Add_Pro"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Cancel_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    sVar_24 = "11100111111"
    Call Proc_00706fc0()
    Me = "INQ."
    Call Proc_00705630()
    mRs.RollbackTrans
    gCon.RollbackTrans
    mField_e4 = 65535
    Call Proc_0070dd40(ctl_33c, 0)
    sVar_30 = "Cancel_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_84 As Variant
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_24 = "00011000001"
        Call Proc_00706fc0()
        Me = "Edit"
        Call Proc_00705630()
        CrystalReport_400.Value = vVar_84
        CrystalReport_414.Value = vVar_84
        mRs.BeginTrans
        gCon.BeginTrans
        sVar_30 = "Edit_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01617d10()
    Dim vVar_18 As Variant
    CrystalReport_3f8.Value = vVar_18
    CrystalReport_3f4.Value = vVar_18
    mField_118 = "INQ."
    mField_80.MoveFirst
End Sub

Public Sub Delete_Pro()
    Dim sVar_280 As String
    Dim sVar_34 As String
    Dim vVar_44 As Variant
    Dim vVar_4c As Variant
    Dim vVar_54 As Variant
    Dim vVar_5c As Variant
    Dim vVar_8c As Variant
    MsgBox "Do You Want To Delete Current Record " & cbo_no_1 & vVar_8c & "Voucher No. :  " & _
        vVar_44, 36, "Confirmation"
    mRs.BeginTrans
    gCon.BeginTrans
    mField_88.Requery
    If mField_88.RecordCount > 0 Then
        mField_88.MoveFirst
        mField_88.Find "id_no = '" & vVar_44 & "'"
        If Not mField_88.EOF Then
            Do
                If vVar_4c = vVar_44 Then
                    mField_88.Delete
                    mField_88.Update
                    mField_88.MoveNext
                End If
            Loop
        End If
    End If
    Me = "select * from payhist " & "where bt = '" & vVar_44 & "' " & "  and our_vchno = '" & vVar_4c & "' " & _
        "  and our_tran_type = '" & vVar_54 & "' " & "order by vchno"
    Call OpenRecordsetCon("select * from payhist " & "where bt = '" & vVar_44 & "' " & "  and our_vchno = '" & _
        vVar_4c & "' " & "  and our_tran_type = '" & vVar_54 & "' " & _
        "order by vchno", "select * from payhist " & "where bt = '" & vVar_44 & "' " & "  and our_vchno = '" & _
        vVar_4c & "' " & "  and our_tran_type = '" & vVar_54 & "' " & "order by vchno", gCon)
    Do
        If Not mField_a8.EOF Then
            Me = "select * from billhist " & "where bt = '" & vVar_44 & "' " & "  and vchno = '" & vVar_4c & _
                "' " & "  and tran_type = '" & vVar_54 & "' " & "  and acc_code = '" & vVar_5c & "'"
            Call OpenRecordsetCon("select * from billhist " & "where bt = '" & vVar_44 & "' " & _
                "  and vchno = '" & vVar_4c & "' " & "  and tran_type = '" & vVar_54 & "' " & _
                "  and acc_code = '" & vVar_5c & "'", "select * from billhist " & "where bt = '" & vVar_44 & _
                "' " & "  and vchno = '" & vVar_4c & "' " & "  and tran_type = '" & vVar_54 & "' " & _
                "  and acc_code = '" & vVar_5c & "'", gCon)
            Do
                If Not mField_a0.EOF Then
                    mField_a0!adj_amt = 244
                    mField_a0.Update
                    mField_a0.MoveNext
                End If
            Loop
        End If
        mField_a8.Delete
        mField_a8.MoveNext
    Loop
    mField_64.Requery
    mField_90.MoveFirst
    Do
        mField_64.MoveFirst
        mField_64.Find "acc_code = '" & vVar_44 & "'"
        Me = vVar_44
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & mField_148 & "'"
            mField_64.MoveFirst
            mField_64.Find "acc_code = '" & vVar_44 & "'"
            If Not mField_64.EOF Then
                If "C" = vVar_44 Then
                    mField_64!db_amt = 444
                Else
                    mField_64!cr_amt = 508
                End If
                Call Proc_00707580()
                mField_64!cl_bal = 596
                Call Proc_00707660()
                mField_64!cl_dbcr = 640
                If 0 < vVar_44 Then
                    mField_64!cl_bal = 704
                End If
                mField_64.Update
            End If
            Me = vVar_44
            If "A000000000" = vVar_44 Then
                mField_13e = 1
            Else
            End If
            mField_13e = 1
        Loop
        mField_90.Delete
        mField_90.MoveNext
    Loop
    If mField_98.RecordCount > 0 Then
        mField_98.MoveFirst
        Do
            If Not mField_98.EOF Then
                mField_98.Delete
                mField_98.MoveNext
            End If
        Loop
    End If
    Me = "select * from jvxref " & "where bt2 = '" & vVar_44 & "' " & "  and vchno2 = '" & vVar_4c & "' " & _
        "  and tran_type2 = '" & vVar_54 & "' " & "order by vchno"
    Call OpenRecordsetCon("select * from jvxref " & "where bt2 = '" & vVar_44 & "' " & "  and vchno2 = '" & _
        vVar_4c & "' " & "  and tran_type2 = '" & vVar_54 & "' " & "order by vchno", "select * from jvxref " & _
        "where bt2 = '" & vVar_44 & "' " & "  and vchno2 = '" & vVar_4c & "' " & "  and tran_type2 = '" & _
        vVar_54 & "' " & "order by vchno", gCon)
    Do
        Me = "select * from inf " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & _
            "  and vchno = '" & vVar_54 & "' "
        Call OpenRecordsetCon("select * from inf " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & _
            vVar_4c & "' " & "  and vchno = '" & vVar_54 & "' ", "select * from inf " & "where bt = '" & _
            vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and vchno = '" & vVar_54 & _
            "' ", gCon)
        If mField_b4.RecordCount > 0 Then
            mField_b4.Delete
        End If
        Me = "select * from eff " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & _
            "  and vchno = '" & vVar_54 & "' "
        Call OpenRecordsetCon("select * from eff " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & _
            vVar_4c & "' " & "  and vchno = '" & vVar_54 & "' ", "select * from eff " & "where bt = '" & _
            vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and vchno = '" & vVar_54 & _
            "' ", gCon)
        Do
            mField_78.Requery
            mField_7c.Requery
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & vVar_44 & "'"
            Me = vVar_44
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & vVar_44 & "'"
                If Not mField_7c.EOF Then
                    If "C" = vVar_44 Then
                        mField_7c!db_amt = 1080
                    Else
                        mField_7c!cr_amt = 1144
                    End If
                    Call Proc_00707580()
                    mField_7c!cl_bal = 1232
                    Call Proc_00707660()
                    mField_7c!cl_dbcr = 1276
                    If 0 < vVar_44 Then
                        mField_7c!cl_bal = 1340
                    End If
                    mField_7c.Update
                End If
                Me = vVar_44
                If "A000000000" = vVar_44 Then
                    mField_13e = 1
                Else
                End If
                mField_13e = 1
            Loop
            mField_b0.Delete
            mField_b0.MoveNext
        Loop
        mField_b8.Delete
        mField_b8.MoveNext
    Loop
    sVar_280 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        If mField_7c = Val(cbo_no_1.Text) Then
            mField_4c!no_1 = 1468
            mField_4c.Update
        End If
    Else
        If gVar_18931dc = 0x4f0e7c Then
            Me = "select * from trantypeser " & "where bt = '" & mField_4c & "' " & "  and tran_type = '" & _
                vVar_4c & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "'"
            Call OpenRecordsetCon("select * from trantypeser " & "where bt = '" & mField_4c & "' " & _
                "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & _
                Format(ctl_38c.Text, "yyyymm") & "'", "select * from trantypeser " & "where bt = '" & _
                mField_4c & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & _
                Format(ctl_38c.Text, "yyyymm") & "'", gCon)
            If mField_48.RecordCount > 0 Then
                If mField_4c = Val(Right(cbo_no_1, 4)) Then
                    mField_48!no_1 = 1596
                    mField_48.Update
                End If
            End If
        Else
            If gVar_18931dc = "C" Then
                Me = "select * from trantypeser " & "where bt = '" & mField_4c & "' " & _
                    "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & _
                    Format(ctl_38c.Text, "yymmdd") & "'"
                Call OpenRecordsetCon("select * from trantypeser " & "where bt = '" & mField_4c & "' " & _
                    "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & _
                    Format(ctl_38c.Text, "yymmdd") & "'", "select * from trantypeser " & "where bt = '" & _
                    mField_4c & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & _
                    Format(ctl_38c.Text, "yymmdd") & "'", gCon)
                If mField_48.RecordCount > 0 Then
                    If mField_4c = Val(Right(cbo_no_1, 4)) Then
                        mField_48!no_1 = 1724
                        mField_48.Update
                    End If
                End If
            End If
        End If
    End If
    mField_80.Delete
    mRs.CommitTrans
    gCon.CommitTrans
    mField_80.MoveNext
    If mField_80.EOF = -1 Then
        If Not mField_80.BOF Then
            If mField_80.BOF = -1 Then
                Call Proc_00707b50()
            Else
                If mField_80.RecordCount <> 0 Then
                    mField_80.MoveLast
                End If
            End If
        Else
            Call Proc_00707b50()
        End If
    End If
    sVar_34 = "Delete_Pro"
    mField_118 = "INQ."
    mField_80.MoveLast
    mField_118 = "INQ."
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub DeleteRecord_16236d0()
    Dim rs_68 As ADODB.Recordset
    Dim sVar_30 As String
    Dim sVar_50 As String
    Dim vVar_0 As Variant
    Dim vVar_218 As Variant
    Dim vVar_70 As Variant
    Dim vVar_74 As Variant
    Dim vVar_94 As Variant
    Dim vVar_d4 As Variant
    MsgBox "Please Complite Transaction For BILL-TO-BILL", 64, "Message"
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_d4, "dd/mm/yyyy"), 64, "Message"
    MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    If "" = Trim(cbo_no_1) Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem cmd_300
    End If
    If "" = Trim(CrystalReport_400.Value) Then
        MsgBox "Transaction Type Required", 64, "Message"
    End If
    If "" = Trim(CrystalReport_404.Value) Then
        MsgBox "Book Name Required", 64, "Message"
    End If
    If ctl_40c.Value <> "" Then
        MsgBox "Incomplite Transaction", 64, "Message"
    End If
    If CrystalReport_414.WindowTitle <> 2 Then
        MsgBox "No Liner data ..", 64, "Message"
    End If
    Me = "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_70 & "' " & "order by bt,vchno"
    Set rs_68 = New ADODB.Recordset
    mField_84.Open mField_d4, 0x1893078, vVar_218, 0
    If mField_84.RecordCount > 0 Then
        MsgBox "Voucher No Already Exist" & "RE" & "Please Submit Another Voucher No ", 64, "Message"
        cbo_no_1.AddItem vVar_94
    End If
    mRsCheck!no_1 = vVar_0
    mRsCheck.Update
    If mField_108 = "Payment" Then
        mField_44!no_1 = 52
        mField_44.Update
    End If
    If gVar_18931dc = "Y" Then
        If vVar_70 > Val(cbo_no_1.Text) Then
            mField_4c!no_1 = 132
        End If
        mField_4c.Update
    Else
        If mField_4c > Val(Mid(cbo_no_1, 7, 4)) Then
            mField_48!no_1 = 212
        End If
        mField_48.Update
    End If
    mField_80.AddNew
    mField_64.Requery
    mField_90.MoveFirst
    Do
        mField_64.MoveFirst
        mField_64.Find "acc_code = '" & mField_4c & "'"
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & mField_4c & "'"
            mField_64.MoveFirst
            mField_64.Find "acc_code = '" & mField_4c & "'"
            If Not mField_64.EOF Then
                If "C" = mField_4c Then
                    mField_64!db_amt = 440
                Else
                    mField_64!cr_amt = 504
                End If
                Call Proc_00707580()
                mField_64!cl_bal = 592
                Call Proc_00707660()
                mField_64!cl_dbcr = 636
                If 0 < mField_4c Then
                    mField_64!cl_bal = 700
                End If
                mField_64.Update
            End If
        Loop
        mField_90.Delete
        mField_90.MoveNext
    Loop
    If mField_98.RecordCount > 0 Then
        Me = "delete from effline " & "where bt = '" & mField_4c & "' " & "  and id_no = '" & vVar_74 & "' "
        gCon.Execute mField_d4
        mField_98.Requery
    End If
    If mField_88.RecordCount > 0 Then
        Me = "delete * from infrem " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and id_no = '" & _
            mField_4c & "'"
        gCon.Execute mField_d4
        mField_88.Requery
    End If
    sVar_50 = "11100111111"
    Call Proc_00706fc0()
    sVar_30 = mField_118
    Me = "INQ."
    mRs.CommitTrans
    gCon.CommitTrans
    mField_80.MoveFirst
    mField_80.Find "tran_type = '" & cbo_37c & "'"
    mField_80.Find "vchno = '" & cbo_no_1.Text & "'"
    Call Proc_00705630()
    mField_e4 = 65535
    If mField_118 = 0x4f52a8 Then
        cbo_acc_code.Text = cbo_acc_code.Text
        cbo_394.Text = cbo_394.Text
        Call Proc_0070dd40(ctl_33c, 0)
    Else
        Call Proc_0070dd40(ctl_33c, 0)
    End If
End Sub

Public Sub Data_Assign()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_34 As String
    Dim vVar_4c As Variant
    Dim vVar_60 As Variant
    If mField_80.RecordCount <= 0 Then
        Call Proc_00707b50()
    End If
    If mField_80.EOF Then
        Call Proc_00707b50()
    End If
    mField_68.MoveFirst
    mField_68.Find "acc_code = '" & "'"
    If Not mField_68.EOF Then
        CrystalReport_404.Value = vVar_60
        If 0x4f9dc0 = 0 Then
            mField_e6 = 65535
        End If
    End If
    If mField_4c.RecordCount > 0 Then
        mField_4c.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mField_4c.Find "tran_type = '" & "'"
    If Not mField_4c.EOF Then
        CrystalReport_400.Value = vVar_60
    End If
    Do
        cbo_408.Value = ""
    Loop
    If mField_88.RecordCount > 0 Then
        Do
            mField_88.MoveFirst
            mField_88.Find "id_no = '" & "'"
            mField_88.Find "remcode = '" & cbo_408.Value & "'"
            If Not mField_88.EOF Then
                If vVar_4c = 0 Then
                    cbo_408.Value = 0
                End If
            End If
        Loop
    End If
    cbo_39c.Text = 0
    cbo_no_1.Text = 0
    cbo_394.Text = ""
    cbo_acc_code.Text = ""
    Me = "select * from effline " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' "
    Set rs_40 = New ADODB.Recordset
    mField_98.Open mField_d4, 396, adOpenDynamic, adLockOptimistic
    Me = "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' " & "order by line_no"
    Set rs_40 = New ADODB.Recordset
    mField_90.Open mField_d4, 460, adOpenDynamic, adLockOptimistic
    Do
        mField_64.MoveFirst
        mField_64.Find "acc_code = '" & "'"
        txt_3c4.Text = CStr(0)
        mField_dc = Me
        CrystalReport_414.WindowTitle = rs_40
        CrystalReport_414.Value = 0
        CrystalReport_414.Value = ""
        CrystalReport_414.Value = Format(0, "######0.00")
        txt_3c4.Text = (Val(txt_3c4.Text) + mField_80)
        If mField_98.RecordCount > 0 Then
            mField_98.MoveFirst
            mField_98.Find "line_no = '" & mField_90 & "'"
            If Not mField_90.EOF Then
                CrystalReport_414.Value = mField_90
                If IsNull(mField_90) Then
                    CrystalReport_414.Value = 0
                End If
                CrystalReport_414.Value = 2500
                CrystalReport_414.Value = 2000
                CrystalReport_414.Value = 1200
            End If
        End If
        mField_90.MoveNext
    Loop
    mField_e6 = 65535
    Call Proc_00707b50()
    sVar_34 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Repl_Data()
    Dim rs_5c As ADODB.Recordset
    Dim sVar_50 As String
    If "" <> Trim(cbo_390) Then
        cbo_408.Value = cbo_390.Text
    End If
    mField_4c.MoveFirst
    mField_4c.Find "name = '" & CrystalReport_400.Value & "'"
    If mField_4c.EOF = -1 Then
        MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    End If
    Do
        mField_8c.AddNew
        mField_8c!bt = 56
        mField_8c!id_no = 88
        mField_8c!VchNo = 120
        mField_8c!uid = 152
        mField_8c!tran_type = 200
        mField_8c!vchdate = 232
        mField_8c!acc_code = 296
        mField_8c!tran_amt = 360
        If mField_108 = "Receipt" Then
            mField_8c!dbcr = 392
        Else
            mField_8c!dbcr = 424
        End If
        mField_8c!Naration = 488
        mField_8c!acc_code2 = 520
        mField_8c!Line_No = 552
        mField_8c.Update
        If mField_e6 = -1 Then
            mField_94.AddNew
            mField_94!bt = 680
            mField_94!VchNo = 712
            mField_94!uid = 744
            mField_94!tran_type = 792
            mField_94!id_no = 824
            mField_94!acc_code = 888
            mField_94!BankName = 952
            mField_94!ChqNo = 1016
            mField_94!ChqDate = 1080
            If CrystalReport_414.Value <> "" Then
                mField_94!bankdate = 1176
            End If
            mField_94!Line_No = 1208
            mField_94.Update
        End If
        mField_64.Requery
        mField_64.MoveFirst
        mField_64.Find "acc_code = '" & CrystalReport_414.Value & "'"
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & cbo_408 & "'"
            mField_64.MoveFirst
            mField_64.Find "acc_code = '" & cbo_408 & "'"
            If Not mField_64.EOF Then
                If mField_108 <> "Receipt" Then
                    mField_64!db_amt = 1424
                Else
                    mField_64!cr_amt = 1504
                End If
                Call Proc_00707580()
                mField_64!cl_bal = 1592
                Call Proc_00707660()
                mField_64!cl_dbcr = 1636
                If 0 < cbo_408 Then
                    mField_64!cl_bal = 1700
                End If
                mField_64.Update
            End If
        Loop
    Loop
    mField_8c.AddNew
    mField_8c!bt = 1828
    mField_8c!id_no = 1860
    mField_8c!VchNo = 1892
    mField_8c!uid = 1924
    mField_8c!tran_type = 1972
    mField_8c!vchdate = 2004
    mField_8c!acc_code = 2036
    mField_8c!tran_amt = 2068
    If mField_108 = "Receipt" Then
        mField_8c!dbcr = 2100
        If CrystalReport_414.WindowTitle <> 2 Then
            mField_8c!acc_code2 = 2164
        Else
            mField_8c!acc_code2 = 2196
        End If
    Else
        mField_8c!dbcr = 2228
        If CrystalReport_414.WindowTitle <> 2 Then
            mField_8c!acc_code2 = 2292
        Else
            mField_8c!acc_code2 = 2324
        End If
    End If
    mField_8c!Naration = 2356
    mField_8c.Update
    Me = "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and our_vchno = '" & _
        cbo_no_1.Text & "' " & "  and our_tran_type = '" & mField_64 & "'"
    Set rs_5c = New ADODB.Recordset
    mField_ac.Open mField_d4, 2424, adOpenDynamic, adLockOptimistic
    Do
        If Not mField_ac.EOF Then
            mField_ac.MoveNext
        End If
    Loop
    mField_80!bt = 2500
    mField_80!id_no = 2532
    mField_80!VchNo = 2564
    mField_80!uid = 2596
    mField_80!vchdate = 2628
    mField_80!refdate = 2660
    mField_80!refno = 2692
    mField_80!acc_code = 2724
    mField_80!Naration = 2756
    mField_80!tran_type = 2804
    mField_80!entry_date = 2832
    mField_80!userid = 2856
    mField_80!tran_amt = 2888
    If mField_108 = "Receipt" Then
        mField_80!dbcr = 2920
    Else
        mField_80!dbcr = 2952
    End If
    mField_80!adj_amt = 2984
    mField_80.Update
    Do
        If "" <> Trim(cbo_408.Value) Then
            mField_88.AddNew
            mField_88!bt = 3116
            mField_88!id_no = 3148
            mField_88!VchNo = 3180
            mField_88!uid = 3212
            mField_88!tran_type = 3260
            mField_88!remcode = 3324
            mField_88!remark = 3388
            mField_88.Update
        End If
    Loop
    mField_64.Requery
    mField_64.MoveFirst
    mField_64.Find "acc_code = '" & mField_4c & "'"
    Do
        mRsAux.MoveFirst
        mRsAux.Find "compon_code = '" & mField_4c & "'"
        mField_64.MoveFirst
        mField_64.Find "acc_code = '" & mField_4c & "'"
        If Not mField_64.EOF Then
            If mField_108 = "Receipt" Then
                mField_64!db_amt = 3564
            Else
                mField_64!cr_amt = 3612
            End If
            Call Proc_00707580()
            mField_64!cl_bal = 3700
            Call Proc_00707660()
            mField_64!cl_dbcr = 3744
            If 0 < mField_4c Then
                mField_64!cl_bal = 3808
            End If
            mField_64.Update
        End If
    Loop
    mField_80.Requery
    mField_8c.Requery
    sVar_50 = "Repl_Data"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Grd_Process()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_34 As String
    Dim vVar_150 As Variant
    Dim vVar_44 As Variant
    Dim vVar_48 As Variant
    Dim vVar_4c As Variant
    Dim vVar_54 As Variant
    CrystalReport_414.Value = vVar_150
    CrystalReport_414.Value = ctl_40c.Value
    CrystalReport_414.Value = cbo_3b4.Text
    CrystalReport_414.Value = Format(Val(cbo_37c.Text), "######0.00")
    CrystalReport_414.Value = dtp_name.Value
    CrystalReport_414.Value = cbo_380.Text
    CrystalReport_414.Value = ctl_3b8.Text
    CrystalReport_414.Value = vVar_44
    CrystalReport_414.Value = vVar_150
    Me = "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and our_vchno = '" & _
        cbo_no_1.Text & "' " & "  and Acc_code = '" & vVar_48 & "' " & "order by vchno"
    Set rs_40 = New ADODB.Recordset
    mField_a8.Open mField_d4, vVar_150, vVar_150, 0xffffff
    If mField_108 = "Receipt" Then
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "
        Me = mField_d4 & "  and acc_code = '" & mField_64 & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "
        Me = mField_d4 & "  and acc_code = '" & mField_64 & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_40 = New ADODB.Recordset
    mField_a0.Open mField_d4, vVar_150, vVar_150, 0
    Do
        mField_a0.MoveFirst
        mField_a0.Find "vchno = '" & mField_64 & "'"
        If Not mField_a0.EOF Then
            mField_a0!adj_amt = 356
            mField_a0.Update
        End If
        Me = "select * from jvxref " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno2 = '" & _
            cbo_no_1.Text & "' " & "  and tran_type2 = '" & mField_a8 & "' "
        Me = mField_d4 & "  and bt1 = '" & mField_4c & "' " & "  and vchno1 = '" & vVar_4c & "' " & _
            "  and tran_type1 = '" & vVar_54 & "' " & "order by vchno"
        Call OpenRecordsetCon(mField_d4 & "  and bt1 = '" & mField_4c & "' " & "  and vchno1 = '" & vVar_4c & _
            "' " & "  and tran_type1 = '" & vVar_54 & "' " & "order by vchno", mField_d4 & "  and bt1 = '" & _
            mField_4c & "' " & "  and vchno1 = '" & vVar_4c & "' " & "  and tran_type1 = '" & vVar_54 & "' " & _
            "order by vchno", gCon)
        Do
            Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
                mField_4c & "' "
            Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
                "  and vchno = '" & mField_4c & "' ", "select * from inf " & "where bt = 'JV' " & _
                "  and tran_type = '00' " & "  and vchno = '" & mField_4c & "' ", gCon)
            If mField_b4.RecordCount > 0 Then
                mField_b4.Delete
            End If
            Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
                mField_4c & "' "
            Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
                "  and vchno = '" & mField_4c & "' ", "select * from eff " & "where bt = 'JV' " & _
                "  and tran_type = '00' " & "  and vchno = '" & mField_4c & "' ", gCon)
            Do
                mField_78.Requery
                mField_7c.Requery
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & mField_4c & "'"
                Me = mField_4c
                Do
                    mRsAux.MoveFirst
                    mRsAux.Find "compon_code = '" & mField_148 & "'"
                    mField_7c.MoveFirst
                    mField_7c.Find "acc_code = '" & mField_4c & "'"
                    If Not mField_7c.EOF Then
                        If "C" = mField_4c Then
                            mField_7c!db_amt = 652
                        Else
                            mField_7c!cr_amt = 716
                        End If
                        Call Proc_00707580()
                        mField_7c!cl_bal = 804
                        Call Proc_00707660()
                        mField_7c!cl_dbcr = 848
                        If 0 < mField_4c Then
                            mField_7c!cl_bal = 912
                        End If
                        mField_7c.Update
                    End If
                    Me = mField_4c
                    If "A000000000" = mField_4c Then
                        mField_13e = 1
                    Else
                    End If
                    mField_13e = 1
                Loop
                mField_b0.Delete
                mField_b0.MoveNext
            Loop
            mField_b8.Delete
            mField_b8.MoveNext
        Loop
        mField_a8.Delete
        mField_a8.MoveNext
    Loop
    mField_a8.Requery
    Do
        Do
            CrystalReport_414.Value = CrystalReport_414.Value
        Loop
    Loop
    CrystalReport_414.WindowTitle = 8
    If mField_108 = "Payment" Then
        If mField_e6 = -1 Then
            If mField_9c.RecordCount > 0 Then
                mField_9c.MoveFirst
            End If
            mField_9c.Find "chqno = '" & cbo_380.Text & "'"
            If Not mField_9c.EOF Then
                MsgBox "Chaque No All Ready Exist In system", 64, "Duplicate Chq. No"
            End If
        End If
    End If
    CrystalReport_414.WindowTitle = "Chaque No All Ready Exist In system"
    CrystalReport_414.Value = ctl_40c.Value
    If "" = Trim(cbo_3b4) Then
        CrystalReport_414.Value = ""
    Else
        CrystalReport_414.Value = cbo_3b4.Text
    End If
    CrystalReport_414.Value = Format(Val(cbo_37c.Text), "######0.00")
    CrystalReport_414.Value = dtp_name.Value
    CrystalReport_414.Value = cbo_380.Text
    CrystalReport_414.Value = ctl_3b8.Text
    CrystalReport_414.Value = mField_4c
    CrystalReport_414.Value = vVar_150
    cbo_37c.Text = ""
    CrystalReport_414.Value = vVar_150
    sVar_34 = "Grd_Process"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01645300()
    Dim sVar_1c As String
    sVar_1c = 0x4fac14
    sVar_1c = 0x534efc
End Sub

Public Sub Crea_BillList()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_40 As String
    Dim vVar_0 As Variant
    Dim vVar_2c As Variant
    Dim vVar_5c As Variant
    Dim vVar_64 As Variant
    Me = "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & _
        cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & _
        "' " & "order by format(vchdate,'yyyymmdd'),refno"
    Set rs_54 = New ADODB.Recordset
    mField_a8.Open mField_d4, vVar_0, adOpenDynamic, adLockOptimistic
    ctl_3e4.WindowTitle = 1
    ctl_3e4.Value = 0
    ctl_3e4.Value = 800
    ctl_3e4.Value = 1200
    ctl_3e4.Value = 1400
    ctl_3e4.Value = 1200
    ctl_3e4.Value = 600
    ctl_3e4.Value = "Vch.No."
    ctl_3e4.Value = "Vch.Date"
    ctl_3e4.Value = "Bill No"
    ctl_3e4.Value = "Bill Date"
    ctl_3e4.Value = "Tran.Amt"
    ctl_3e4.Value = "Adj. Amt"
    ctl_3e4.Value = "bt"
    ctl_3e4.Value = "Tran2"
    ctl_3e4.Value = "Short2"
    ctl_3e4.Value = "Disc."
    ctl_3e4.Value = "Ac Name"
    ctl_3e4.Value = "Ac Code"
    ctl_3e4.Value = "Grp Code"
    ctl_3e4.Value = 0x534fe4
    ctl_3e4.Value = "Excess"
    txt_330.Text = "0.00"
    Do
        ctl_3e4.WindowTitle = ctl_3e4.WindowTitle
        ctl_3e4.Value = mField_4c
        ctl_3e4.Value = Format(mField_4c, "dd/mm/yyyy")
        ctl_3e4.Value = 0
        ctl_3e4.Value = Format(0, "dd/mm/yyyy")
        ctl_3e4.Value = Format(0, "#######0.00")
        ctl_3e4.Value = 0
        ctl_3e4.Value = ""
        ctl_3e4.Value = Format(0, "#####0.00")
        mSql.MoveFirst
        mSql.Find "tran_type = '" & "'"
        If Not mSql.EOF Then
            ctl_3e4.Value = ""
        End If
        mField_70.MoveFirst
        mField_70.Find "acc_code = '" & "'"
        If Not mField_70.EOF Then
            ctl_3e4.Value = ""
        End If
        txt_330.Text = CStr(Val(txt_330.Text))
        ctl_3e4.Value = mField_a8
        mField_a8.MoveNext
    Loop
    txt_334.Text = Format(Val(cbo_37c.Text), "#######0.00")
    ctl_3e8.WindowTitle = 1
    ctl_3e8.Value = 0
    ctl_3e8.Value = 800
    ctl_3e8.Value = 1200
    ctl_3e8.Value = 1400
    ctl_3e8.Value = 450
    ctl_3e8.Value = "Vch.No."
    ctl_3e8.Value = "Vch.Date"
    ctl_3e8.Value = "Bill No"
    ctl_3e8.Value = "Bill Date"
    ctl_3e8.Value = "Bill Amt"
    ctl_3e8.Value = "Adj. Amt"
    ctl_3e8.Value = "bt"
    ctl_3e8.Value = "Tran Type"
    ctl_3e8.Value = "Short Name"
    ctl_3e8.Value = "Bal.Amt."
    ctl_3e8.Value = "Ac Name"
    ctl_3e8.Value = "Ac Code"
    ctl_3e8.Value = "Grp Code"
    ctl_3e8.Value = 0x534fe4
    If mField_108 = "Receipt" Then
        Me = "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "
        Me = mField_d4 & "  and acc_code = '" & txt_330 & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "
        Me = mField_d4 & "  and acc_code = '" & txt_330 & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_58.Open mField_d4, 3028, adOpenDynamic, adLockOptimistic
    Do
        mField_70.MoveFirst
        mField_70.Find "acc_code = '" & txt_330 & "'"
        ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
        ctl_3e8.Value = txt_330
        ctl_3e8.Value = Format(txt_330, "dd/mm/yyyy")
        ctl_3e8.Value = IIf("", "", mField_a8)
        If IsNull(0) Then
            ctl_3e8.Value = Format(0, "dd/mm/yyyy")
        End If
        ctl_3e8.Value = Format(0, "#######0.00")
        ctl_3e8.Value = 0
        ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
        Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
        Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
            "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
        If mField_54.RecordCount > 0 Then
            ctl_3e8.Value = ""
        End If
        mField_70.MoveFirst
        mField_70.Find "acc_code = '" & "'"
        If Not mField_70.EOF Then
            ctl_3e8.Value = ""
        End If
        ctl_3e8.Value = 0
        mField_58.MoveNext
    Loop
    Me = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00' "
    If mField_108 = "Receipt" Then
        Me = mField_d4 & "  and acc_code = '" & "' "
    End If
    Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    If mField_108 = "Receipt" Then
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "
        Me = mField_d4 & "  and acc_code = '" & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "
        Me = mField_d4 & "  and acc_code = '" & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_a0.Open mField_d4, 4288, adOpenDynamic, adLockOptimistic
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(0, "dd/mm/yyyy")
    ctl_3e8.Value = IIf(8, "", 0)
    ctl_3e8.Value = Format(0, "dd/mm/yyyy")
    ctl_3e8.Value = Format(0, "#######0.00")
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3e8.Value = ""
    End If
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    If Not mField_70.EOF Then
        ctl_3e8.Value = ""
    End If
    ctl_3e8.Value = CStr(Val(""))
    mField_a0.MoveNext
    Me = "select * from eff " & "where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "' "
    If mField_108 = "Receipt" Then
        Me = mField_d4 & "  and acc_code = '" & "' "
    End If
    Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    Call OpenRecordsetCon(mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno", mField_d4 & _
        "order by format(vchdate,'yyyymmdd'),vchno", gCon)
    Me = "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & _
        "' " & "  and our_tran_type = '" & txt_330 & "' "
    Me = mField_d4 & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_cc.Open mField_d4, 5564, adOpenDynamic, adLockOptimistic
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(0, "dd/mm/yyyy")
    ctl_3e8.Value = Format(0, "#######0.00")
    ctl_3e8.Value = Format(vVar_2c, "#######0.00")
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3e8.Value = ""
    End If
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    If Not mField_70.EOF Then
        ctl_3e8.Value = ""
    End If
    ctl_3e8.Value = 0
    mField_c8.MoveNext
    If mField_108 = "Receipt" Then
        Me = "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "
        Me = mField_d4 & "  and acc_code = '" & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "
        Me = mField_d4 & "  and acc_code = '" & "' "
        Me = mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Call OpenRecordsetCon(mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno", mField_d4 & _
        "order by format(vchdate,'yyyymmdd'),vchno", gCon)
    Me = "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & _
        "  and tran_type = '" & txt_330 & "' "
    Me = mField_d4 & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_cc.Open mField_d4, 6712, adOpenDynamic, adLockOptimistic
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(0, "dd/mm/yyyy")
    ctl_3e8.Value = Format(0, "#######0.00")
    ctl_3e8.Value = Format(vVar_2c, "#######0.00")
    ctl_3e8.Value = 0
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3e8.Value = ""
    End If
    mField_70.MoveFirst
    mField_70.Find "acc_code = '" & "'"
    If Not mField_70.EOF Then
        ctl_3e8.Value = ""
    End If
    ctl_3e8.Value = 0
    mField_c8.MoveNext
    mField_13c = 1
    mField_10c = 1
    mField_e0 = Me
    ctl_3e8.WindowTitle = ctl_3e8.WindowTitle
    ctl_3e8.Value = ctl_3e4.Value
    ctl_3e8.Value = CStr(Val(0))
    ctl_3e8.Value = ctl_3e4.Value
    ctl_3e8.Value = CStr(Val(ctl_3e8.Value))
    ctl_3e8.Value = ctl_3e4.Value
    ctl_3dc.WindowTitle = 1
    ctl_3dc.Value = "Type"
    ctl_3dc.Value = "Line"
    ctl_3dc.Value = "A/c Name"
    ctl_3dc.Value = "Value"
    ctl_3dc.Value = "A/c Code"
    ctl_3dc.Value = "Vch.No"
    ctl_3dc.Value = "BillVch.No"
    ctl_3dc.Value = "BillVch.D"
    ctl_3dc.Value = 800
    ctl_3dc.Value = 0
    ctl_3dc.Value = 1500
    ctl_3dc.Value = 1200
    ctl_3dc.Value = 0
    sVar_40 = "Crea_BillList"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Disc_JV()
    Dim sVar_4c As String
    Dim vVar_38 As Variant
    Dim vVar_64 As Variant
    If ctl_3dc.WindowTitle <> 1 Then
        If mField_b0.RecordCount > 0 Then
            Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_d4
            Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_d4
        End If
        ctl_3dc.WindowTitle = 1
    End If
    If mField_e0 > 0 Then
        If Format(Val(ctl_3e8.Value), "#########0.00") <> Format(Val(ctl_3e8.Value), "#########0.00") Then
            MsgBox "Balance : " & Format(Val(ctl_3e8.Value), "#######0.00") & _
                " Remain Canoti Return", 64, "Message"
        End If
    End If
    If mField_b0.RecordCount > 0 Then
        Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_d4
        Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_d4
    End If
    mField_b0.Requery
    mField_b4.Requery
    Do
        mRsTemp.Requery
        Me = Trim(ctl_3e8) & Format(Val(vVar_64), "000000000")
        mRsTemp!no_1 = 292
        mRsTemp.Update
        mRsTemp.Requery
        Do
            mField_b0.AddNew
            mField_b0!bt = 488
            mField_b0!id_no = 520
            mField_b0!VchNo = 552
            mField_b0!tran_type = 584
            mField_b0!vchdate = 616
            mField_b0!acc_code = 680
            mField_b0!tran_amt = 744
            mField_b0!dbcr = 776
            mField_b0!Naration = 808
            mField_b0!acc_code2 = 872
            mField_b0.Update
            mField_78.Requery
            mField_7c.Requery
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & ctl_3dc.Value & "'"
            Me = 0
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & "'"
                If Not mField_7c.EOF Then
                    If "C" = IIf(0, "C", "D") Then
                        mField_7c!db_amt = 1088
                    Else
                        mField_7c!cr_amt = 1168
                    End If
                    Call Proc_00707580()
                    mField_7c!cl_bal = 1256
                    Call Proc_00707660()
                    mField_7c!cl_dbcr = 1300
                    If 0 < 0 Then
                        mField_7c!cl_bal = 1364
                    End If
                    mField_7c.Update
                End If
                Me = 0
            Loop
            ctl_3dc.Value = ""
            mField_b0.AddNew
            mField_b0!bt = 1572
            mField_b0!id_no = 1604
            mField_b0!VchNo = 1636
            mField_b0!tran_type = 1668
            mField_b0!vchdate = 1700
            mField_b0!acc_code = 1764
            mField_b0!tran_amt = 1796
            mField_b0!dbcr = 1828
            mField_b0!Naration = 1860
            mField_b0!acc_code2 = 1924
            mField_b0.Update
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & CrystalReport_414.Value & "'"
            Me = 0
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & "'"
                If Not mField_7c.EOF Then
                    If "D" = IIf(0, "C", "D") Then
                        mField_7c!db_amt = 2108
                    Else
                        mField_7c!cr_amt = 2156
                    End If
                    Call Proc_00707580()
                    mField_7c!cl_bal = 2244
                    Call Proc_00707660()
                    mField_7c!cl_dbcr = 2288
                    If 0 < 0 Then
                        mField_7c!cl_bal = 2352
                    End If
                    mField_7c.Update
                End If
                Me = 0
            Loop
        Loop
        If mField_b8.RecordCount <= 0 Then
            mField_b8.AddNew
            mField_b8!bt = 2480
            mField_b8!id_no = 2512
            mField_b8!VchNo = 2544
            mField_b8!tran_type = 2576
            mField_b8!0x5202f8 = 2640
            mField_b8!ID_NO1 = 2672
            mField_b8!vchno1 = 2736
            mField_b8!tran_type1 = 2800
            mField_b8!bt = 2832
            mField_b8!ID_NO2 = 2864
            mField_b8!VCHNO2 = 2896
            mField_b8!tran_type2 = 2944
            mField_b8.Update
        End If
        mField_b4.AddNew
        mField_b4!bt = 3040
        mField_b4!id_no = 3072
        mField_b4!VchNo = 3104
        mField_b4!vchdate = 3136
        mField_b4!refdate = 3164
        mField_b4!refno = 3196
        mField_b4!acc_code = 3260
        mField_b4!tran_amt = 3292
        mField_b4!Naration = 3324
        mField_b4!tran_type = 3356
        mField_b4!entry_date = 3384
        mField_b4!userid = 3408
        mField_b4.Update
    Loop
    ctl_3e4.Value = Format(vVar_38, "####0.00")
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    ctl_3dc.WindowTitle = 1
    sVar_4c = "Disc_JV"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Disc_JV_166cf90()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_6c As String
    Dim vVar_48 As Variant
    Dim vVar_5c As Variant
    Dim vVar_c4 As Variant
    If ctl_3dc.WindowTitle <> 1 Then
        If mField_b0.RecordCount > 0 Then
            Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_d4
            Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_d4
        End If
        ctl_3dc.WindowTitle = 1
    End If
    If mField_e0 > 0 Then
        MsgBox "Please Check Discount / Excess Amt.. Not Match With Bill Amt", 64, "Message"
        MsgBox "Adjust More then Receipt...Not Allowed", 64, "Message"
    End If
    If mField_b0.RecordCount > 0 Then
        Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_d4
        Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_d4
    End If
    mField_b0.Requery
    mField_b4.Requery
    Do
        If mField_b8.RecordCount <= 0 Then
            mRsTemp.Requery
            Me = Trim(CrystalReport_414) & Format(Val(vVar_c4), "0000000000")
            mRsTemp!no_1 = 496
            mRsTemp.Update
            mRsTemp.Requery
        Else
            Me = 0
        End If
        Do
            mField_b0.AddNew
            mField_b0!bt = 896
            mField_b0!id_no = 928
            mField_b0!uid = 960
            mField_b0!VchNo = 992
            mField_b0!tran_type = 1024
            mField_b0!vchdate = 1056
            mField_b0!acc_code = 1120
            mField_b0!tran_amt = 1184
            If "-" = Left(ctl_3dc.Value, 1) Then
                mField_b0!dbcr = 1248
                mField_b0!gross_qty = 1280
                Me = "DISCOUNT FOR "
            Else
                mField_b0!dbcr = 1312
                mField_b0!gross_qty = 1344
                Me = "EXCESS IN "
            End If
            If ctl_3e4.Value <> "PU" Then
                If "" <> Trim(ctl_3e4.Value) Then
                    mField_b0!Naration = 1472
                Else
                    mField_b0!Naration = 1536
                End If
            Else
                mField_b0!Naration = 1600
            End If
            mField_b0!acc_code2 = 1632
            mField_b0.Update
            mField_78.Requery
            mField_7c.Requery
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & ctl_3dc.Value & "'"
            Me = ctl_3e4
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
                If Not mField_7c.EOF Then
                    If "C" = ctl_3e4 Then
                        mField_7c!db_amt = 1864
                    Else
                        mField_7c!cr_amt = 1944
                    End If
                    Call Proc_00707580()
                    mField_7c!cl_bal = 2032
                    Call Proc_00707660()
                    mField_7c!cl_dbcr = 2076
                    If 0 < ctl_3e4 Then
                        mField_7c!cl_bal = 2140
                    End If
                    mField_7c.Update
                End If
                Me = ctl_3e4
            Loop
            ctl_3dc.Value = ""
            mField_b0.AddNew
            mField_b0!bt = 2348
            mField_b0!id_no = 2380
            mField_b0!uid = 2412
            mField_b0!VchNo = 2444
            mField_b0!tran_type = 2476
            mField_b0!vchdate = 2508
            mField_b0!acc_code = 2540
            mField_b0!tran_amt = 2572
            If "-" = Left(ctl_3dc.Value, 1) Then
                mField_b0!dbcr = 2636
                mField_b0!gross_qty = 2668
            Else
                mField_b0!dbcr = 2700
                mField_b0!gross_qty = 2732
            End If
            If ctl_3e4.Value <> "PU" Then
                If "" <> Trim(ctl_3e4.Value) Then
                    mField_b0!Naration = 2860
                Else
                    mField_b0!Naration = 2924
                End If
            Else
                mField_b0!Naration = 2988
            End If
            mField_b0!acc_code2 = 3052
            mField_b0.Update
            mField_7c.MoveFirst
            mField_7c.Find "acc_code = '" & mField_f4 & "'"
            Me = ctl_3e4
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_148 & "'"
                mField_7c.MoveFirst
                mField_7c.Find "acc_code = '" & ctl_3e4 & "'"
                If Not mField_7c.EOF Then
                    If "D" = ctl_3e4 Then
                        mField_7c!cr_amt = 3220
                    Else
                        mField_7c!db_amt = 3268
                    End If
                    Call Proc_00707580()
                    mField_7c!cl_bal = 3356
                    Call Proc_00707660()
                    mField_7c!cl_dbcr = 3400
                    If 0 < ctl_3e4 Then
                        mField_7c!cl_bal = 3464
                    End If
                    mField_7c.Update
                End If
                Me = ctl_3e4
            Loop
        Loop
        If mField_b8.RecordCount <= 0 Then
            mField_b8.AddNew
            mField_b8!bt = 3592
            mField_b8!id_no = 3624
            mField_b8!VchNo = 3656
            mField_b8!tran_type = 3688
            mField_b8!0x5202f8 = 3752
            mField_b8!ID_NO1 = 3784
            mField_b8!vchno1 = 3848
            mField_b8!tran_type1 = 3912
            mField_b8!bt = 3944
            mField_b8!ID_NO2 = 3976
            mField_b8!VCHNO2 = 4008
            mField_b8!tran_type2 = 4056
            mField_b8.Update
        End If
        If mField_b4.RecordCount <= 0 Then
            mField_b4.AddNew
        End If
        mField_b4!bt = 4152
        mField_b4!id_no = 4184
        mField_b4!uid = 4216
        mField_b4!VchNo = 4248
        mField_b4!vchdate = 4280
        If mField_160 <> "Y" Then
            mField_b4!refdate = 4312
            mField_b4!refno = 4344
        End If
        mField_b4!acc_code = 4376
        mField_b4!tran_amt = 4408
        mField_b4!Naration = 4440
        mField_b4!tran_type = 4472
        mField_b4!entry_date = 4500
        mField_b4!userid = 4524
        mField_b4.Update
        mField_b4.Requery
    Loop
    Me = ctl_3e8.Value & "' " & "  and not (our_vchno = '" & cbo_no_1.Text & "' " & "  and bt  = '" & _
        mField_150 & "' " & "  and our_tran_type  = '" & gVar_18935ac & " "
    Me = ctl_3e8.Value & "' " & "  and not (our_vchno = '" & cbo_no_1.Text & "' " & "  and bt  = '" & _
        mField_150 & "' " & "  and our_tran_type  = '" & gVar_18931c8 & " "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open mField_d4, 4768, adOpenDynamic, adLockOptimistic
    ctl_3e4.Value = Format(vVar_5c, "####0.00")
    ctl_3e8.Value = CStr(Val(ctl_3e8))
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    ctl_3e8.Value = Format(Val(ctl_3e4.Value), "#######0.00")
    ctl_3e8.Value = Format(Val(ctl_3e8.Value), "#######0.00")
    txt_330.Text = CStr(Val(txt_330.Text))
    txt_334.Text = CStr(Val(txt_334.Text))
    ctl_3e4.Value = Format(vVar_48, "####0.00")
    txt_330.Text = CStr(Val(txt_330.Text))
    txt_334.Text = CStr(Val(txt_334.Text))
    txt_330.Text = CStr(Val(CrystalReport_414.Value))
    txt_334.Text = CStr(0)
    ctl_3dc.WindowTitle = 1
    mField_15e = 65535
    sVar_6c = "Disc_JV"
    sSqlQuery = "select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist "
    sSqlQuery = "where vchno = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub
