VERSION 5.00
Begin VB.Form frmJv1new
   Caption         =   "frmJv1new"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.CommandButton cmd_304
   End
   Begin MSComCtl2.DTPicker dtp_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.Label lbl_320
   End
   Begin VB.Label lbl_328
   End
   Begin VB.TextBox txt_32c
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.CommandButton cmd_338
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.CommandButton cmd_350
   End
   Begin VB.Label lbl_358
   End
   Begin VB.ComboBox cbo_35c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.ComboBox cbo_370
   End
   Begin VB.ComboBox cbo_acc_code
   End
   Begin VB.ComboBox cbo_378
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.TextBox txt_394
   End
   Begin VB.TextBox txt_398
   End
   Begin VB.TextBox txt_3a0
   End
   Begin VB.TextBox txt_3a4
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin VB.TextBox txt_3ac
   End
   Begin Crystal.CrystalReport CrystalReport_3b8
   End
   Begin Crystal.CrystalReport CrystalReport_3cc
   End
   Begin Crystal.CrystalReport CrystalReport_3d0
   End
   Begin VB.ComboBox cbo_3ec
   End
   Begin VB.TextBox txt_3f4
   End
End
Attribute VB_Name = "frmJv1new"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJv1new (Forms/Transactions_Banking_JV_Cash/frmJv1new.frm)
' SQL/ADO Procs : 39 (Total Procedures in Binary: 77)
' =============================================================================

Private mField_100 As Variant
Private mField_102 As Variant
Private mField_104 As Variant
Private mField_106 As Variant
Private mField_108 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_118 As Variant
Private mField_11c As Variant
Private mField_120 As Variant
Private mField_124 As Variant
Private mField_128 As Variant
Private mField_130 As Variant
Private mField_134 As Variant
Private mField_13c As Variant
Private mField_140 As Variant
Private mField_142 As Variant
Private mField_144 As Variant
Private mField_1a4 As Variant
Private mField_1e8 As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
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
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c2 As Variant
Private mField_c4 As Variant
Private mField_c6 As Variant
Private mField_c8 As Variant
Private mField_ca As Variant
Private mField_cc As Variant
Private mField_d2 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e2 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f2 As Variant
Private mField_f4 As Variant
Private mField_f6 As Variant
Private mField_f8 As Variant
Private mField_fa As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00cdb900()
    On Error GoTo ErrHandler
    mField_54.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "Proc_00cdb900", Err.Number, Err.Description)
End Sub

Public Sub cmdBill2Bill_click()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_48 As Variant
    On Error GoTo ErrHandler
    MsgBox "At Present Please Use Sp. Transection Bill2Bill Option", 0
    txt_32c.Text = Format(Val(cbo_364.Text), "#######0.00")
    Me = "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mField_44.Open mField_bc, 0, 0x428cb6, adLockOptimistic
    If "04'" = vVar_48 Then
        Me = "select * from billhist " & "where bt <> 'CN' " & "  and acc_code = '" & txt_330 & "' " & _
            "order by vchno"
    Else
        Me = "select * from billhist " & "where bt <> 'DN' " & "  and acc_code = '" & txt_330 & "' " & _
            "order by vchno"
    End If
    Set rs_3c = New ADODB.Recordset
    mField_78.Open mField_bc, 44, adOpenDynamic, adLockOptimistic
    ctl_3c0.WindowTitle = 1
    ctl_3c0.Value = 0
    ctl_3c0.Value = 800
    ctl_3c0.Value = 1200
    ctl_3c0.Value = 0
    ctl_3c0.Value = 1500
    ctl_3c0.Value = 500
    ctl_3c0.Value = 1500
    ctl_3c0.Value = "Vch.No."
    ctl_3c0.Value = "Vch.Date"
    ctl_3c0.Value = "Ref.No."
    ctl_3c0.Value = "Ref.Date"
    ctl_3c0.Value = "Bill Amt"
    ctl_3c0.Value = "Adj. Amt"
    ctl_3c0.Value = "bt"
    ctl_3c0.Value = "Tran Type"
    ctl_3c0.Value = "Short Name"
    ctl_3c0.Value = "Bal.Amt."
    Do
        ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
        ctl_3c0.Value = txt_330
        ctl_3c0.Value = Format(txt_330, "dd/mm/yyyy")
        ctl_3c0.Value = IIf(8, "", vVar_48)
        ctl_3c0.Value = Format(0, "dd/mm/yyyy")
        ctl_3c0.Value = Format(0, "#######0.00")
        ctl_3c0.Value = 0
        ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
        mField_44.MoveFirst
        mField_44.Find "tran_type ='" & "'"
        If Not mField_44.EOF Then
            ctl_3c0.Value = ""
        End If
        mField_78.MoveNext
    Loop
    ctl_3b4.WindowTitle = 1
    ctl_3b4.Value = "Line"
    ctl_3b4.Value = "A/c Name"
    ctl_3b4.Value = "Value"
    ctl_3b4.Value = "A/c Code"
    ctl_3b4.Value = "Vch.No"
    txt_32c.Text = Format(Val(cbo_364.Text), "#######0.00")
    sVar_30 = "cmdBill2Bill_click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00ce57f0()
    If Not ("" = Trim(CrystalReport_3b8.Value)) Then
        mField_8c.MoveFirst
        mField_8c.Find "acc_code = '" & CrystalReport_3b8.Value & "'"
        If mField_8c.EOF Then
            MsgBox "Account Name Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Public Sub cmdDisc_Click()
    Dim sSqlQuery As String
    Dim sVar_38 As String
    MsgBox "Discount Entry Pending", 64, "Message"
    MsgBox "Whole Bill Adjusted", 64, "Message"
    Me = ctl_3c0.Value & "' " & "order by vchno"
    Me = ctl_3bc.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(ctl_3bc.Value & "' " & "order by vchno", ctl_3bc.Value & "' " & "order by vchno", gCon)
    If mField_80.RecordCount > 0 Then
        mField_108 = 1
        If ctl_3bc.Value <> ctl_3bc Then
            MsgBox "JV Already Present You Cannot Create Auto", 0
        End If
    End If
    mField_a0.Requery
    Me = Trim(Format((ctl_3bc + 1), "#########0"))
    Me = Trim(Trim(Format((ctl_3bc + 1), "#########0")))
    If Len(mField_10c) <= 9 Then
        Me = Trim(Trim(Format((ctl_3bc + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((ctl_3bc + 1), "#########0"))))
    End If
    mField_a0!no_1 = 516
    mField_a0.Update
    mField_a0.Requery
    Me = ctl_3bc
    ctl_3b4.WindowTitle = 1
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_10c & "' " & "  and id_no = '" & ctl_3bc & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_10c & "' " & "  and id_no = '" & ctl_3bc & "' ", "select * from inf " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "' " & _
        "  and id_no = '" & ctl_3bc & "' ", gCon)
    If mField_84.RecordCount > 0 Then
        mField_84.Delete
    End If
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_10c & "'  and id_no = '" & ctl_3bc & "' "
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_10c & "'  and id_no = '" & ctl_3bc & "' ", "select * from eff " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "'  and id_no = '" & _
        ctl_3bc & "' ", gCon)
    Do
        If txt_3f4.Value <> ctl_3bc Then
            mField_90.MoveFirst
            mField_90.Find "acc_code = '" & ctl_3bc & "'"
            ctl_3b4.WindowTitle = "acc_code = '" & ctl_3bc
            If 0 = ctl_3bc Then
                ctl_3b4.Value = "- Less"
            Else
                ctl_3b4.Value = "+ Add"
            End If
            ctl_3b4.Value = CStr(Me)
            ctl_3b4.Value = ctl_3bc
        End If
        mField_90.Requery
        mField_94.Requery
        mField_94.MoveFirst
        mField_94.Find "acc_code = '" & ctl_3bc & "'"
        mField_fa = mField_94
        Me = ctl_3bc
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & mField_fc & "'"
            mField_94.MoveFirst
            mField_94.Find "acc_code = '" & ctl_3bc & "'"
            If "C" = ctl_3bc Then
                mField_94!db_amt = 1312
            Else
                mField_94!cr_amt = 1376
            End If
            Call Proc_00707580()
            mField_94!cl_bal = 1464
            Call Proc_00707660()
            mField_94!cl_dbcr = 1508
            If 0 < ctl_3bc Then
                mField_94!cl_bal = 1572
            End If
            mField_94.Update
            Me = ctl_3bc
            If "A000000000" = ctl_3bc Then
                mField_f6 = 1
            Else
            End If
            mField_f6 = 1
        Loop
        mField_88.Delete
        mField_88.MoveNext
    Loop
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_10c & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_10c & "' ", "select * from inf " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "' ", gCon)
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_10c & "'"
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_10c & "'", "select * from eff " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "'", gCon)
    If mField_8c.RecordCount > 0 Then
        mField_8c.MoveFirst
    End If
    Do
        ctl_3b4.WindowTitle = ctl_3b4.WindowTitle
        ctl_3b4.Value = "- Less"
        ctl_3b4.Value = CStr(ctl_3b4.WindowTitle)
        ctl_3b4.Value = ctl_3b4
        ctl_3b4.Value = CStr(0)
        ctl_3b4.Value = ctl_3b4
        ctl_3b4.Value = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
            "  and vchno = '" & mField_10c & "'"
        ctl_3b4.Value = ctl_3c0.Value
        mField_8c.MoveNext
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
    mField_84.Close
    mField_88.Close
    sVar_30 = "cmdDiscReturn_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_ceecf0()
    mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport_3cc.Value <> "" Then
        mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3cc.Value & "' "
    End If
    If CrystalReport_3d0.Value <> "" Then
        mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' "
    End If
    If cbo_33c.Text <> "" Then
        mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' " & _
            "  and trim(vchno) = '" & cbo_33c.Text & "' "
    End If
    If cbo_344.Text <> "" Then
        mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' " & _
            "  and trim(vchno) = '" & cbo_33c.Text & "' " & "  and trim(refno) = '" & cbo_344.Text & "' "
    End If
    mField_bc = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
        CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' " & _
        "  and trim(vchno) = '" & cbo_33c.Text & "' " & "  and trim(refno) = '" & cbo_344.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_b8, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
        CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' " & _
        "  and trim(vchno) = '" & cbo_33c.Text & "' " & "  and trim(refno) = '" & cbo_344.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub AddRecord_cf0040()
    Dim rs_54 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_128 As Variant
    If cmd_304 <> 0 Then
        MsgBox "Discount Entry Pending", 64, "Message"
    End If
    MsgBox "Adjusted Amount Is Less Then " & mField_130 & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Less Adjustment"
    MsgBox "Adjusted Amount Is More Then " & mField_130 & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Excess Adjustment"
    mField_bc = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & _
        "  and acc_code = '" & mField_134 & "' " & "order by vchno"
    mField_bc = "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_54 = New ADODB.Recordset
    mField_bc = "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & _
        "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & mField_134 & "' " & _
        "order by vchno"
    Set rs_54 = New ADODB.Recordset
    mField_bc = "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_134 & "' " & _
        "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        If mField_a4 = 0 Then
            mField_bc = "vchno = '" & mRsTemp & "'"
        End If
    Loop
    mField_bc = "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "' " & "  and Acc_code = '" & "' " & "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        If rs_54 = 0 Then
            mField_bc = "vchno = '" & "'"
        End If
    Loop
    Do
        If -1 <> 0 Then
        Else
            ctl_3c4.WindowTitle = ctl_3c4.WindowTitle
        End If
        ctl_3c4.Value = mField_54!acc_code
        ctl_3c4.Value = ctl_3bc.Value
        mField_bc = "update inf " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        gCon.Execute "update inf " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        mField_bc = "update eff " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "' " & "  and acc_code = '" & ctl_3bc.Value & "'"
        gCon.Execute "update eff " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "' " & "  and acc_code = '" & ctl_3bc.Value & "'"
        mField_bc = "update eff " & "set acc_code2 = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "' " & "  and acc_code2 = '" & ctl_3bc.Value & "'"
        gCon.Execute "update eff " & "set acc_code2 = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "' " & "  and acc_code2 = '" & ctl_3bc.Value & "'"
        mField_bc = "update pth " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        gCon.Execute "update pth " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        mField_bc = "update billhist " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        gCon.Execute "update billhist " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & _
            ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & _
            ctl_3bc.Value & "'"
        If Not (rs_54.RecordCount) Then
            rs_54.MoveFirst
        End If
        rs_54.Find "vchno = '" & ctl_3bc.Value & "'"
        If rs_54.EOF Then
            rs_54.AddNew
        End If
        rs_54!bt = mField_13c
        rs_54!bt = ctl_3bc.Value
        rs_54!id_no = cbo_370.Text
        rs_54!VchNo = ctl_3bc.Value
        rs_54!vchdate = ctl_3bc.Value
        rs_54!refno = ctl_3bc.Value
        If IsNull(ctl_3bc.Value) Then
            rs_54!refdate = ctl_3bc.Value
        End If
        rs_54!uid = ctl_3bc.Value
        rs_54!our_uid = mField_e8
        rs_54!our_vchno = cbo_no_1.Text
        rs_54!our_vchdate = ctl_3e4.Text
        rs_54!our_tran_type = mRsTemp!tran_type
        rs_54!tran_type = ctl_3bc.Value
        If Not (rs_54.RecordCount) Then
            mField_bc = "bt = '" & ctl_3bc.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & _
                rs_54!tran_type & "'"
            mField_78.Filter = "bt = '" & ctl_3bc.Value & "' and vchno = '" & rs_54!VchNo & _
                "' and tran_type = '" & rs_54!tran_type & "'"
        Else
        End If
        If Not mField_78.EOF Then
            rs_54!bill_amt = mField_78!tran_amt
        Else
            rs_54!bill_amt = Val(ctl_3bc.Value)
        End If
        mField_78.Filter = ""
        rs_54!total_amt = Val(txt_32c.Text)
        rs_54!adj_amt = Val(ctl_3bc.Value)
        rs_54!disc_amt = Val(ctl_3bc.Value)
        rs_54!excess_amt = Val(ctl_3bc.Value)
        rs_54.Update
        rs_54.AddNew
        rs_54!bt = ctl_3bc.Value
        rs_54!bt = IIf(0, "RE", "PA")
        rs_54!id_no = cbo_370.Text
        rs_54!VchNo = cbo_no_1.Text
        rs_54!vchdate = ctl_3e4.Text
        rs_54!refno = ctl_3bc.Value
        If IsNull(ctl_3bc.Value) Then
            rs_54!refdate = ctl_3bc.Value
        End If
        rs_54!uid = mField_e8
        rs_54!our_uid = ctl_3bc.Value
        rs_54!our_vchno = ctl_3bc.Value
        rs_54!our_vchdate = ctl_3bc.Value
        rs_54!our_tran_type = ctl_3bc.Value
        rs_54!tran_type = mRsTemp!tran_type
        rs_54!acc_code = mField_54!acc_code
        rs_54!bill_amt = Val(ctl_3bc.Value)
        rs_54!total_amt = Val(txt_32c.Text)
        rs_54!adj_amt = Val(ctl_3bc.Value)
        rs_54!disc_amt = Val(ctl_3bc.Value)
        rs_54!excess_amt = Val(ctl_3bc.Value)
        rs_54.Update
        If mField_130 = "Receipt" Then
            If 0 <= Trim(ctl_3bc.Value) Then
                If 0 <= Trim(ctl_3bc.Value) Then
                    cbo_acc_code.Text = cbo_acc_code.Text & Trim(ctl_3bc.Value) & "'"
                End If
            End If
        End If
    Loop
    If Not (rs_54.RecordCount) Then
        Do
            Do
                If Not mField_78.EOF Then
                    mField_bc = "vchno = '" & ctl_3bc.Value & "'"
                End If
            Loop
        Loop
    End If
    Call Proc_0070dd40(ctl_3d4, 4)
    sSqlQuery = "where bt <> 'CN' "
End Sub

Private Sub Proc_00cfd6c0()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_b8.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "Proc_00cfd6c0", Err.Number, Err.Description)
End Sub

Public Sub msgBill_DblClick()
    Dim sVar_44 As String
    Dim vVar_ac As Variant
    On Error GoTo ErrHandler
    mField_d2 = lbl_320
    cbo_300.Text = Format(Val(ctl_3c0.Value), "#######0.00")
    cbo_300.Text = Format(Val(txt_32c.Text), "#######0.00")
    cbo_300.AddItem vVar_ac
    sVar_44 = "msgBill_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_cff770()
    Dim rs_80 As ADODB.Recordset
    On Error GoTo ErrHandler
    mField_d4 = Me
    MsgBox "Delete Current Line   From Selection ? ", 4, "Confirmation For Delete Bill From Selection"
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    txt_32c.Text = Format(Val(ctl_3bc.Value), "#######0.00")
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    mField_bc = "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & _
        "' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and tran_type = '" & ctl_3bc.Value & "' " & _
        "order by vchno"
    Set rs_80 = New ADODB.Recordset
    rs_80.Open "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & _
        "' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and tran_type = '" & ctl_3bc.Value & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    rs_80.MoveFirst
    rs_80.Find "vchno = '" & ctl_3bc.Value & "'"
    ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
    mField_d2 = ctl_3c0
    ctl_3c0.Value = rs_80!VchNo
    ctl_3c0.Value = Format(rs_80!vchdate, "dd/mm/yyyy")
    ctl_3c0.Value = IIf(8, "", rs_80!refno)
    ctl_3c0.Value = Format(rs_80!refdate, "dd/mm/yyyy")
    ctl_3c0.Value = Format(rs_80!tran_amt, "#######0.00")
    ctl_3c0.Value = Format(((rs_80!adj_amt - Val(ctl_3bc.Value)) - Val(ctl_3bc.Value)), "#######0.00")
    ctl_3c0.Value = rs_80!bt
    ctl_3c0.Value = rs_80!tran_type
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    mField_44.MoveFirst
    If Not (IsNull(rs_80!refno)) Then
        ctl_3c0.Value = rs_80!ShortName
    End If
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    txt_32c.Text = Format(Val(ctl_3bc.Value), "#######0.00")
    Do
        Do
            ctl_3bc.Value = ctl_3bc.Value
        Loop
    Loop
    ctl_3bc.WindowTitle = ctl_3bc.WindowTitle
    mField_d4 = ctl_3bc
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "QueryData_cff770", Err.Number, Err.Description)
End Sub

Public Sub msfDisc_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_102 = 1 Then
    Else
        mField_102 = 1
        mField_f8 = ctl_3b4
        dtp_308.Value = ctl_3b4.Value
        CrystalReport_3b8.Value = vVar_68
        cbo_30c.Text = ctl_3b4.Value
        mField_8c.MoveFirst
        mField_8c.Find "name = '" & CrystalReport_3b8.Value & "'"
        If mField_8c.EOF Then
            MsgBox "Data Error", 64, "Message"
        Else
            sVar_44 = "msfDisc_DblClick"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtBillTrn_LostFocus()
    Dim sVar_44 As String
    txt_32c.Text = Format(Val(txt_32c.Text), "#######0.00")
    txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
    ctl_3bc.WindowTitle = ctl_3bc.WindowTitle
    ctl_3bc.Value = ctl_3c0.Value
    ctl_3bc.Value = cbo_300.Text
    ctl_3bc.Value = ctl_3c0.Value
    ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
    ctl_3bc.Value = ctl_3c0.Value
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    cbo_300.Text = ""
    sVar_44 = "txtBillTrn_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtDiscAcc_LostFocus()
    Dim sVar_34 As String
    Dim vVar_98 As Variant
    If mField_102 = 1 Then
        ctl_3b4.Value = dtp_308.Value
        ctl_3b4.Value = Format(0, "JV")
        ctl_3b4.Value = CrystalReport_3b8.Value
        ctl_3b4.Value = CStr(Val(cbo_30c.Text))
        ctl_3b4.Value = CrystalReport_3b8.Value
        ctl_3b4.Value = 0
        ctl_3b4.Value = ctl_3c0.Value
        Do
            Do
                ctl_3b4.Value = ctl_3b4.Value
            Loop
        Loop
        ctl_3b4.WindowTitle = ctl_3b4.WindowTitle
        mField_f8 = ctl_3b4
    Else
    End If
    ctl_3b4.WindowTitle = ctl_3b4.WindowTitle
    mField_f8 = ctl_3b4
    ctl_3b4.Value = dtp_308.Value
    ctl_3b4.Value = Format(0, "JV")
    ctl_3b4.Value = CrystalReport_3b8.Value
    ctl_3b4.Value = CStr(Val(cbo_30c.Text))
    ctl_3b4.Value = CrystalReport_3b8.Value
    ctl_3b4.Value = 0
    ctl_3b4.Value = ctl_3c0.Value
    CrystalReport_3b8.Value = vVar_98
    cbo_30c.Text = ""
    sVar_34 = "txtDiscAcc_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00d0df10()
    If gVar_1893274 = 0 Then
        If "" <> Trim(ctl_3dc.Value) Then
            cbo_364.Text = txt_3a4.Text
            If mField_c0 <> 1 Then
                If txt_3a0.Text <> "Credit" Then
                Else
                    CrystalReport1.Value = 0
                End If
            End If
            mField_54.MoveFirst
            MsgBox "Account Not Found In Master", 64, "Restriction"
            txt_398.Text = Format(cbo_364, "##,##,##,##0.00") & IIf("C" = "", " Debit", " Credit")
        Else
            If mField_e2 = 0 Then
                Call Proc_0070dd40(lbl_358, 4)
            End If
        End If
    End If
End Sub

Private Sub Proc_00d10550()
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & ctl_3e8.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        If ctl_3e8.Value <> "AUTO JV" Then
            MsgBox "Auto JV Can Not Add/Edit", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_d10ac0()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_38 As Variant
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    mField_bc = vVar_38 & ctl_3f0!tran_type & "' " & "order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open vVar_38 & ctl_3f0!tran_type & "' " & _
        "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    sSqlQuery = "Select * from inf "
    sSqlQuery = "where bt = 'JV' "
End Sub

Private Sub Proc_00d11240()
    If "" = Trim(ctl_3d8) Then
    Else
        mField_64.Find "tran_type = '" & ctl_3d8!tran_type & "'"
        mField_64.Find "vchno = '" & ctl_3d8.Value & "'"
        If mField_64.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
        Call Proc_0070dd40(ctl_3d4, 0)
    End If
End Sub

Private Sub Proc_00d11bc0()
    If mField_e4 = "Edit" Then
        If ctl_3e4.Text = 0 Then
            If 0 < mRsTemp!adj_amt Then
                MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub PrintReport_d12140(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_68 As Variant
    If pArg1 = 13 Then
        If cbo_36c <> 0 Then
            If "MSFBILL" <> UCase(cbo_36c) Then
                If pArg2 = 3 Then
                    Call GetHelpNar()
                Else
                End If
                If 0x1893150 = 32770 Then
                    If "CBOACC" = UCase(App) Then
                        Call Proc_00708900()
                    End If
                End If
                If 0x1893170 = 9 Then
                    CrystalReport_3b8.Value = vVar_68
                    CrystalReport_3b8.ReportFileName = "acc_code"
                Else
                    If CrystalReport_3b8 = gVar_1893180 Then
                        If "CBOACC" = UCase(ctl_3d4) Then
                            MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                            Call Proc_00708900()
                            mField_58.Requery
                            mField_54.Requery
                            mRsAux.Requery
                        End If
                    End If
                    If ctl_3f0.Value = 0 Then
                        If pArg2 = 4 Then
                            Call Proc_007074d0()
                        End If
                        If pArg2 = 2 Then
                            Call Proc_007074d0()
                        End If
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
    Dim vVar_0 As Variant
    Dim vVar_3c As Variant
    Dim vVar_78 As Variant
    Dim vVar_80 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    sVar_24 = "Journal Vouchar"
    Call CheckUserFormRights()
    Me = "select * from Control " & "where prog_name = 'INTAC'"
    Call OpenRecordsetCon("select * from Control " & "where prog_name = 'INTAC'", "select * from Control " & _
        "where prog_name = 'INTAC'", "select * from Control " & "where prog_name = 'INTAC'")
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_bc, Left(gDataPath, Len(gDataPath)), Me, vVar_3c
    Me = "select * from addr "
    Call OpenRecordset("select * from addr ", "select * from addr ")
    Me = "Select * from inf " & "where bt = 'JV' " & "order by bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_64.Open mField_bc, rs_3c, adOpenForwardOnly, 0x428cb6
    Me = "Select * from infrem " & "where bt = 'JV' " & "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_bc, vVar_80, vVar_78, vVar_0
    Me = "Select * from eff " & "where bt = 'JV' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_70.Open mField_bc, 8, adOpenDynamic, adLockOptimistic
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_bc, 40, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_bc, 72, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_58.Open mField_bc, 104, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    mField_94.Open mField_bc, vVar_80, vVar_78, "Name"
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_90.Open mField_bc, 156, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type > '02' and  acc_type not in ('51','52')) " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_8c.Open mField_bc, 188, adOpenDynamic, adLockOptimistic
    CrystalReport_3b8.Value = vVar_78
    CrystalReport_3b8.ReportFileName = "acc_code"
    Me = "Select * from trantype " & "where BT = 'JV' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_bc, vVar_80, vVar_78, ""
    CrystalReport_3cc.Value = vVar_78
    CrystalReport_3cc.ReportFileName = "tran_type"
    CrystalReport_3d0.Value = vVar_78
    CrystalReport_3d0.ReportFileName = "Acc_code"
    If mField_64.RecordCount > 0 Then
        mField_64.MoveLast
    End If
    Call Proc_00705630()
    If mField_64.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_c6 = 65535
    Me = "INQ."
    sVar_24 = "JV"
    Call GetHelpToolTip()
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00d15f90()
    txt_3f4.WindowTitle = 0
    txt_3f4.Value = txt_3f4
    txt_3f4.Value = 0
    mField_c4 = 65535
End Sub

Private Sub Proc_00d16350()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "Proc_00d16350", Err.Number, Err.Description)
End Sub

Private Sub Proc_00d16830()
    If mField_c0 = 1 Then
    Else
        If mField_e4 = 0x4f52a8 Then
            mField_c0 = 1
            mField_c2 = txt_3f4
            If Not ("" = Trim(txt_3f4.Value)) Then
                cbo_35c.Text = txt_3f4.Value
                cbo_364.Text = txt_3f4.Value
                CrystalReport1.Value = 15
                mField_54.MoveFirst
                mField_54.Find "name = '" & ctl_3dc.Value & "'"
                If mField_54.EOF = -1 Then
                    MsgBox "Please Not Save This Entry " & ctl_3dc.Value & _
                        "Contect System Developer", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00d18460()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_370)) Then
        If mField_e4 = "Edit" Then
            mField_64.Find "id_no = '" & cbo_370.Text & "'"
            If mField_64.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_e4 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub Proc_00d193b0()
    If mField_e4 = "Edit" Then
        If "" = 0 Then
            If 0 < mRsTemp!adj_amt Then
                MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub AddRecord_d19860()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_bc = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_3e4.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3e4.Text, "yyyymm") & "'", mRs)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mRsTemp!bt
        mField_48!tran_type = mRsTemp!tran_type
        mField_48!ser_val = Format(ctl_3e4.Text, "yyyymm")
        mField_48!no_1 = 0
        mField_48.Update
    End If
    mField_bc = "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3e4.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3e4.Text, "yymmdd") & "'", mRs)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mRsTemp!bt
        mField_48!tran_type = mRsTemp!tran_type
        mField_48!ser_val = Format(ctl_3e4.Text, "yymmdd")
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub Proc_00d1b610()
    Dim rs_30 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If mField_e4 = 0x4f52a8 Then
            cbo_no_1.Text = Trim(cbo_no_1)
            If Len(cbo_no_1.Text) <> 9 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
            End If
        End If
        mRsTemp.Find "name = '" & ctl_3e8.Value & "'"
        mField_bc = "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '" & mRsTemp!tran_type & "' "
        Set rs_30 = New ADODB.Recordset
        mField_e0 = 65535
        Call Proc_0070dd40(ctl_3d4, 0)
    End If
End Sub

Private Sub Proc_00d1c040()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    If mField_cc = 0 Then
        mField_cc = 1
    Else
    End If
    mField_e4 = 0x4f52a8
    Call Proc_00705630()
    sVar_14 = "JV"
    cbo_370.Text = GetSeries()
    txt_3ac.Text = "0.00"
    txt_acc_code.Text = "0.00"
    CrystalReport1.Value = ctl_3e4
    mRs.BeginTrans
End Sub

Private Sub Proc_00d1c500()
    Dim sVar_14 As String
    If mField_e4 <> "INQ." Then
        sVar_14 = "11100111111"
        Call Proc_00706fc0()
        mRs.RollbackTrans
        mField_e4 = "INQ."
        Call Proc_00705630()
        mField_c6 = 65535
        txt_3a4.Text = ""
        txt_3a0.Text = ""
        Call Proc_0070dd40(ctl_3d4, 0)
    End If
End Sub

Private Sub DeleteRecord_d1c7d0()
    Dim sVar_14 As String
    Dim vVar_a8 As Variant
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        mField_bc = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
            "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_7c, "select * from payhist " & "where bt = 'JV' " & _
            "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & _
            "' ", mRs)
        If Not (mField_7c.RecordCount) Then
            MsgBox "Jv Contain Bill2Bill Adj. Data" & mRsTemp!tran_type & _
                "If You Edit Then All Bill2Bill Adj. Will Lost And You Have To Reenter It" & _
                "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
                "  and our_tran_type = '" & mRsTemp!tran_type & "' " & vVar_a8 & _
                "DO YOU WANT TO CONTINUE ? ", 292, "Confirmation"
            If MsgBox "Jv Contain Bill2Bill Adj. Data" & mRsTemp!tran_type & "If You Edit Then All Bill2Bill Adj. Will Lost And You Have To Reenter It" & "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' " & vVar_a8 & "DO YOU WANT TO CONTINUE ? ", 292, "Confirmation" <> 6 Then
                Do
                    If Not mField_7c.EOF Then
                        mField_bc = "update billhist set adj_amt = adj_amt - " & mField_7c!adj_amt & " " & _
                            "where bt = '" & mField_7c!bt & "' " & "  and vchno = '" & mField_7c!VchNo & _
                            "' " & "  and tran_type = '" & mField_7c!tran_type & "'"
                        mRs.Execute "update billhist set adj_amt = adj_amt - " & mField_7c!adj_amt & " " & _
                            "where bt = '" & mField_7c!bt & "' " & "  and vchno = '" & mField_7c!VchNo & _
                            "' " & "  and tran_type = '" & mField_7c!tran_type & "'"
                        mField_7c.Delete
                        mField_7c.Update
                        mField_7c.MoveNext
                    End If
                Loop
            End If
            mField_bc = "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
                "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
            mRs.Execute "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
                "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
            sVar_14 = "00011000001"
            Call Proc_00706fc0()
            mField_e4 = "Edit"
            Call Proc_00705630()
            mRs.BeginTrans
        End If
    End If
End Sub

Private Sub Proc_00d1da80()
    Dim vVar_18 As Variant
    CrystalReport_3d0.Value = vVar_18
    CrystalReport_3cc.Value = vVar_18
    mField_e4 = "INQ."
    mField_64.MoveFirst
End Sub

Private Sub DeleteRecord_d1dce0()
    Dim sSqlQuery As String
    Dim sVar_2bc As String
    Dim vVar_248 As Variant
    On Error GoTo ErrHandler
    If ctl_3e8.Value <> "AUTO JV" Then
        MsgBox "Auto JV Can Not Delete", 64, "Message"
    End If
    If "Auto JV Can Not Delete" = 0 <> 8 Then
        If 8 < "Auto JV Can Not Delete" <> 8 Then
            MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
        End If
    End If
    MsgBox "Do You Want To Delete Current Record " & "Interest JV Can Not Add/Edit" & _
        "Voucher No. :  ", 36, "Confirmation"
    mField_bc = "delete from billhist " & "where bt = '" & "' " & "  and tran_type = '" & "' " & _
        "  and vchno = '" & "'"
    mField_bc = "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & _
        "  and our_vchno = '" & "'"
    Call OpenRecordsetCon(mField_7c, "select * from payhist " & "where bt = '" & "' " & _
        "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "'", mRs)
    Do
        If mField_68 = 0 Then
            mField_bc = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & _
                "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & _
                "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '" & "'"
        End If
    Loop
    mField_bc = "delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'"
    sVar_2bc = gVar_18931dc
    If gVar_18931dc = "Y" Then
        If "" = Val("delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'") Then
            If gVar_18931dc = 0x4f0e7c Then
                mField_bc = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & _
                    "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & _
                    "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '"
                Call OpenRecordsetCon(mField_48, "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & _
                    "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & _
                    "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & _
                    "  and vchno = '", mRs)
                If "delete from inf " & "where bt = '" = Val(Right(cbo_no_1, 4)) Then
                    If gVar_18931dc = "C" Then
                        mField_bc = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & _
                            "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & _
                            "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & _
                            "' " & "  and vchno = '"
                        Call OpenRecordsetCon(mField_48, "update billhist set adj_amt = adj_amt - " & _
                            (0 + "") & " " & "where bt = '" & "' " & "  and tran_type = '" & _
                            "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & _
                            "' " & "  and our_vchno = '" & "' " & "  and vchno = '", mRs)
                    End If
                End If
            End If
        End If
    End If
    If mField_48 <> vVar_248 Then
        Do
            If mField_48 = 0 Then
                mField_fa = mField_54
                mField_fc = 0
                Do
                    If mField_f6 = 0 Then
                        If mField_48 = 0 Then
                            If mField_54 = 0 Then
                                Call Proc_00707580()
                                Call Proc_00707660()
                            End If
                            mField_fc = 0
                        End If
                    End If
                Loop
            End If
            mField_f6 = 1
        Loop
    End If
    Call Proc_00707b50()
    mField_e4 = "INQ."
    mField_64.MoveLast
    mField_e4 = "INQ."
    sSqlQuery = "select * from trantypeser "
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "DeleteRecord_d1dce0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00d22c00()
    Dim rs_6c As ADODB.Recordset
    Dim sVar_34 As String
    Dim sVar_54 As String
    Dim vVar_d8 As Variant
    On Error GoTo ErrHandler
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_d8, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If mField_e4 = "Edit" Then
        If "Do You Want To Save Current Entry ?" = 0 Then
            If 0 < "Do You Want To Save Current Entry ?" Then
                MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
            End If
        End If
    End If
    Do
        MsgBox "DEBIT And CREDIT  Must be Equal For JV", 64, "Balance Not Equal"
        If "" = Trim(cbo_no_1) Then
            MsgBox "Voucher No. Required", 64, "Message"
            Do
                Do
                    If "" = Trim(ctl_3e8.Value) Then
                        MsgBox "Transaction Type Required", 64, "Message"
                    End If
                    MsgBox "Zero amount Transaction . . . Can't save", 64, "Restriction"
                Loop
                If mField_e4 = 0x4f52a8 Then
                    mField_bc = "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & "' " & _
                        "  and tran_type = '" & txt_3f4.Value & "' " & "order by bt,vchno"
                    Set rs_6c = New ADODB.Recordset
                    MsgBox "Voucher No. Already Exist" & txt_3f4.Value & _
                        "Please Submit Another Voucher No ", 64, "Message"
                End If
            Loop
        End If
    Loop
    Do
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    mField_bc = "delete * from infrem " & "where bt = 'JV' " & "  and id_no = '" & cbo_no_1 & "'"
    mField_bc = "delete * from billhist " & "where bt = 'JV' " & "  and id_no = '" & "'"
    sVar_54 = "11100111111"
    Call Proc_00706fc0()
    sVar_34 = mField_e4
    mField_e4 = "INQ."
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_3d4, 0)
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "Proc_00d22c00", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_48 As Variant
    On Error GoTo ErrHandler
    If mField_64.EOF Then
        Call Proc_00707b50()
    End If
    If mRsTemp.RecordCount > 0 Then
        mRsTemp.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mRsTemp.Find "tran_type = '" & "'"
    Do
        cbo_3ec.Value = ""
    Loop
    If mField_68.RecordCount > 0 Then
        Do
            mField_68.MoveFirst
            mField_68.Find "id_no = '" & "'"
            mField_68.Find "remcode = '" & cbo_3ec.Value & "'"
            If Not mField_68.EOF Then
                If vVar_48 = 0 Then
                    cbo_3ec.Value = 0
                End If
            End If
        Loop
    End If
    cbo_370.Text = 0
    cbo_no_1.Text = 0
    If IsNull(0) Then
        cbo_378.Text = 0
    Else
        cbo_378.Text = ""
    End If
    cbo_acc_code.Text = ""
    Me = "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & "' " & "order by line_no"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_bc, 332, adOpenDynamic, adLockOptimistic
    Do
        If Not mField_74.EOF Then
            mField_54.MoveFirst
            mField_54.Find "acc_code = '" & "'"
            mField_c4 = Me
            txt_3f4.WindowTitle = rs_3c
            txt_3f4.Value = 0
            txt_3f4.Value = Format(0, "######0.00")
            txt_3f4.Value = IIf("C" = 0, "Debit", "Credit")
            If "C" = 0 Then
                txt_acc_code.Text = CStr(Val(txt_acc_code.Text))
            Else
                txt_3ac.Text = CStr(Val(txt_3ac.Text))
            End If
            mField_74.MoveNext
        End If
    Loop
    txt_3a4.Text = Format(Val(txt_3ac.Text), "######0.00")
    txt_3a0.Text = "Credit"
    txt_3a4.Text = Format(Val(txt_acc_code.Text), "######0.00")
    txt_3a0.Text = "Debit"
    txt_3a4.Text = "0.00"
    txt_3a0.Text = ""
    Call Proc_00707b50()
    sVar_30 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub AddRecord_d2be70()
    Dim rs_70 As ADODB.Recordset
    Dim sVar_34 As String
    Dim sVar_38 As String
    Dim sVar_48 As String
    Dim vVar_17c As Variant
    On Error GoTo ErrHandler
    If "" <> Trim(cbo_36c) Then
        cbo_3ec.Value = cbo_36c.Text
    End If
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & ctl_3e8.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    End If
    Do
        If "" <> Trim(cbo_3ec.Value) Then
            mField_68.AddNew
            mField_68!bt = "JV"
            mField_68!id_no = cbo_370.Text
            mField_68!uid = mField_e8
            mField_68!VchNo = cbo_no_1.Text
            mField_68!tran_type = mRsTemp!tran_type
            mField_68!remcode = cbo_3ec.Value
            mField_68!remark = cbo_3ec.Value
            mField_68.Update
        End If
    Loop
    sVar_48 = "*From JV*"
    sVar_34 = "*From JV*"
    Do
        sVar_48 = "*From JV*"
    Loop
    sVar_38 = "C"
    Do
        mField_70.AddNew
        mField_70!bt = "JV"
        mField_70!id_no = cbo_370.Text
        mField_70!uid = mField_e8
        mField_70!VchNo = cbo_no_1.Text
        mField_70!tran_type = mRsTemp!tran_type
        mField_70!vchdate = ctl_3e4.Text
        mField_70!acc_code = txt_3f4.Value
        mField_70!tran_amt = Val(txt_3f4.Value)
        mField_70!dbcr = Left(txt_3f4.Value, 1)
        If "D" = vVar_17c Then
            mField_bc = "select * from billhist " & "where bt = '" & ctl_3e8.Value & "' " & _
                "  and tran_type = '" & "02" = txt_3f4.Value & "' " & "  and vchno = '" & "'"
            Call OpenRecordsetCon(mField_78, "select * from billhist " & "where bt = '" & ctl_3e8.Value & _
                "' " & "  and tran_type = '" & "02" = txt_3f4.Value & "' " & "  and vchno = '" & "'", mRs)
            If Not (mField_78.RecordCount) Then
                mField_78.AddNew
            End If
            mField_78!bt = "JV"
            mField_78!id_no = cbo_370.Text
            mField_78!uid = mField_e8
            mField_78!VchNo = cbo_no_1.Text
            mField_78!vchdate = ctl_3e4.Text
            mField_78!refno = cbo_378.Text
            mField_78!refdate = ctl_3e0.Text
            mField_78!acc_code = mField_54!acc_code
            mField_78!tran_amt = Val(txt_3f4.Value)
            mField_78!tran_type = mRsTemp!tran_type
            mField_78.Update
        End If
        Do
            If Not mRsTemp.EOF Then
                If Not mRsTemp.EOF Then
                    If "C" = Left(txt_3f4.Value, 1) Then
                    Else
                        mField_54!cr_amt = (mField_54!cr_amt + Val(txt_3f4.Value))
                    End If
                    Call Proc_00707580()
                    Call Proc_00707660()
                Else
                End If
            End If
        Loop
    Loop
    mField_bc = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
        "  and our_tran_type = '" & mRsTemp!tran_type & "' " & "order by refno"
    Set rs_70 = New ADODB.Recordset
    rs_70.Open "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
        "  and our_tran_type = '" & mRsTemp!tran_type & "' " & _
        "order by refno", mRs, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_70.EOF Then
            rs_70.MoveNext
        End If
    Loop
    mField_64!bt = "JV"
    mField_64!id_no = cbo_370.Text
    mField_64!uid = mField_e8
    mField_64!VchNo = cbo_no_1.Text
    mField_64!vchdate = ctl_3e4.Text
    mField_64!refdate = ctl_3e0.Text
    mField_64!refno = cbo_378.Text
    mField_64!acc_code = txt_3f4.Value
    mField_64!Naration = cbo_acc_code.Text
    mField_64!tran_type = mRsTemp!tran_type
    mField_64!entry_date = mRsTemp!tran_type
    mField_64!tran_amt = Val(txt_3f4.Value)
    mField_64!dbcr = Left(txt_3f4.Value, 1)
    mField_64!userid = 0
    mField_64!adj_amt = (0 + (rs_70!adj_amt + rs_70!disc_amt))
    mField_64!uid = mField_e8
    mField_64.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1new", "AddRecord_d2be70", Err.Number, Err.Description)
End Sub

Private Sub Proc_00d32df0()
    Dim sVar_14 As String
    Dim sVar_1c As String
    sVar_14 = "JV"
    sVar_1c = 0x4fac14
    sVar_14 = "JV"
    sVar_1c = 0x534efc
    sVar_14 = "JV"
    sVar_1c = 0x534f08
    sVar_14 = "JV"
    sVar_1c = 0x534f14
    sVar_14 = "JV"
End Sub

Private Sub Proc_00d335a0()
    If mField_c0 = 1 Then
        If txt_3f4.Value <> "Debit" Then
        Else
            txt_3ac.Text = CStr(Val(txt_3ac.Text))
        End If
        txt_3f4.Value = ctl_3dc.Value
        txt_3f4.Value = cbo_35c.Text
        txt_3f4.Value = cbo_364.Text
        txt_3f4.Value = CrystalReport1.Value
        txt_3f4.Value = mField_54!acc_code
        Do
            If 39 <= txt_3f4.Value Then
                txt_3f4.Value = txt_3f4.Value
            End If
        Loop
    End If
    mField_c4 = 1
    txt_3f4.WindowTitle = 0
    txt_3f4.Value = ctl_3dc.Value
    txt_3f4.Value = cbo_35c.Text
    txt_3f4.Value = Format(Val(cbo_364.Text), "######0.00")
    txt_3f4.Value = CrystalReport1.Value
    txt_3f4.Value = mField_54!acc_code
    txt_acc_code.Text = "N"
    txt_3ac.Text = "N"
    Do
        If txt_3f4.Value <> "Debit" Then
        Else
            txt_3ac.Text = CStr(Val(txt_3ac.Text))
        End If
    Loop
    txt_3a4.Text = Format(Val(txt_3ac.Text), "######0.00")
    txt_3a4.Text = Format(Val(txt_acc_code.Text), "######0.00")
    txt_3a0.Text = "Debit"
    txt_3a4.Text = "0.00"
    txt_3a0.Text = ""
    cbo_35c.Text = ""
    cbo_364.Text = ""
End Sub

Public Sub Crea_BillList()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_40 As String
    Dim vVar_0 As Variant
    Dim vVar_2c As Variant
    Dim vVar_5c As Variant
    Dim vVar_64 As Variant
    Me = "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & _
        cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & _
        "' " & "order by format(vchdate,'yyyymmdd'),refno"
    Set rs_54 = New ADODB.Recordset
    mField_7c.Open mField_bc, vVar_0, adOpenDynamic, adLockOptimistic
    ctl_3bc.WindowTitle = 1
    ctl_3bc.Value = 0
    ctl_3bc.Value = 800
    ctl_3bc.Value = 1200
    ctl_3bc.Value = 1400
    ctl_3bc.Value = 1200
    ctl_3bc.Value = 600
    ctl_3bc.Value = "Vch.No."
    ctl_3bc.Value = "Vch.Date"
    ctl_3bc.Value = "Bill No"
    ctl_3bc.Value = "Bill Date"
    ctl_3bc.Value = "Tran.Amt"
    ctl_3bc.Value = "Adj. Amt"
    ctl_3bc.Value = "bt"
    ctl_3bc.Value = "Tran2"
    ctl_3bc.Value = "Short2"
    ctl_3bc.Value = "Disc."
    ctl_3bc.Value = "Ac Name"
    ctl_3bc.Value = "Ac Code"
    ctl_3bc.Value = "Grp Code"
    ctl_3bc.Value = 0x534fe4
    ctl_3bc.Value = "Excess"
    txt_330.Text = "0.00"
    Do
        ctl_3bc.WindowTitle = ctl_3bc.WindowTitle
        ctl_3bc.Value = mRsTemp
        ctl_3bc.Value = Format(mRsTemp, "dd/mm/yyyy")
        ctl_3bc.Value = 0
        ctl_3bc.Value = Format(0, "dd/mm/yyyy")
        ctl_3bc.Value = Format(0, "#######0.00")
        ctl_3bc.Value = 0
        ctl_3bc.Value = ""
        ctl_3bc.Value = Format(0, "#####0.00")
        mField_44.MoveFirst
        mField_44.Find "tran_type = '" & "'"
        If Not mField_44.EOF Then
            ctl_3bc.Value = ""
        End If
        mField_60.MoveFirst
        mField_60.Find "acc_code = '" & "'"
        If Not mField_60.EOF Then
            ctl_3bc.Value = ""
        End If
        txt_330.Text = CStr(Val(txt_330.Text))
        ctl_3bc.Value = mField_7c
        mField_7c.MoveNext
    Loop
    txt_32c.Text = Format(Val(cbo_364.Text), "#######0.00")
    ctl_3c0.WindowTitle = 1
    ctl_3c0.Value = 0
    ctl_3c0.Value = 800
    ctl_3c0.Value = 1200
    ctl_3c0.Value = 1400
    ctl_3c0.Value = 450
    ctl_3c0.Value = "Vch.No."
    ctl_3c0.Value = "Vch.Date"
    ctl_3c0.Value = "Bill No"
    ctl_3c0.Value = "Bill Date"
    ctl_3c0.Value = "Bill Amt"
    ctl_3c0.Value = "Adj. Amt"
    ctl_3c0.Value = "bt"
    ctl_3c0.Value = "Tran Type"
    ctl_3c0.Value = "Short Name"
    ctl_3c0.Value = "Bal.Amt."
    ctl_3c0.Value = "Ac Name"
    ctl_3c0.Value = "Ac Code"
    ctl_3c0.Value = "Grp Code"
    ctl_3c0.Value = 0x534fe4
    If mField_130 = "Receipt" Then
        Me = "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "
        Me = mField_bc & "  and acc_code = '" & txt_330 & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "
        Me = mField_bc & "  and acc_code = '" & txt_330 & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_a4.Open mField_bc, 3028, adOpenDynamic, adLockOptimistic
    Do
        mField_60.MoveFirst
        mField_60.Find "acc_code = '" & txt_330 & "'"
        ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
        ctl_3c0.Value = txt_330
        ctl_3c0.Value = Format(txt_330, "dd/mm/yyyy")
        ctl_3c0.Value = IIf("", "", mField_7c)
        If IsNull(0) Then
            ctl_3c0.Value = Format(0, "dd/mm/yyyy")
        End If
        ctl_3c0.Value = Format(0, "#######0.00")
        ctl_3c0.Value = 0
        ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
        Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
        Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
            "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
        If mField_a8.RecordCount > 0 Then
            ctl_3c0.Value = ""
        End If
        mField_60.MoveFirst
        mField_60.Find "acc_code = '" & "'"
        If Not mField_60.EOF Then
            ctl_3c0.Value = ""
        End If
        ctl_3c0.Value = 0
        mField_a4.MoveNext
    Loop
    Me = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00' "
    If mField_130 = "Receipt" Then
        Me = mField_bc & "  and acc_code = '" & "' "
    End If
    Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    If mField_130 = "Receipt" Then
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "
        Me = mField_bc & "  and acc_code = '" & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "
        Me = mField_bc & "  and acc_code = '" & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_78.Open mField_bc, 4288, adOpenDynamic, adLockOptimistic
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(0, "dd/mm/yyyy")
    ctl_3c0.Value = IIf(8, "", 0)
    ctl_3c0.Value = Format(0, "dd/mm/yyyy")
    ctl_3c0.Value = Format(0, "#######0.00")
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_a8.RecordCount > 0 Then
        ctl_3c0.Value = ""
    End If
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    If Not mField_60.EOF Then
        ctl_3c0.Value = ""
    End If
    ctl_3c0.Value = CStr(Val(""))
    mField_78.MoveNext
    Me = "select * from eff " & "where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "' "
    If mField_130 = "Receipt" Then
        Me = mField_bc & "  and acc_code = '" & "' "
    End If
    Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    Call OpenRecordsetCon(mField_bc & "order by format(vchdate,'yyyymmdd'),vchno", mField_bc & _
        "order by format(vchdate,'yyyymmdd'),vchno", gCon)
    Me = "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & _
        "' " & "  and our_tran_type = '" & txt_330 & "' "
    Me = mField_bc & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_b4.Open mField_bc, 5564, adOpenDynamic, adLockOptimistic
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(0, "dd/mm/yyyy")
    ctl_3c0.Value = Format(0, "#######0.00")
    ctl_3c0.Value = Format(vVar_2c, "#######0.00")
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_a8.RecordCount > 0 Then
        ctl_3c0.Value = ""
    End If
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    If Not mField_60.EOF Then
        ctl_3c0.Value = ""
    End If
    ctl_3c0.Value = 0
    mField_b0.MoveNext
    If mField_130 = "Receipt" Then
        Me = "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "
        Me = mField_bc & "  and acc_code = '" & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "
        Me = mField_bc & "  and acc_code = '" & "' "
        Me = mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Call OpenRecordsetCon(mField_bc & "order by format(vchdate,'yyyymmdd'),vchno", mField_bc & _
        "order by format(vchdate,'yyyymmdd'),vchno", gCon)
    Me = "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & _
        "  and tran_type = '" & txt_330 & "' "
    Me = mField_bc & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_b4.Open mField_bc, 6712, adOpenDynamic, adLockOptimistic
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(0, "dd/mm/yyyy")
    ctl_3c0.Value = Format(0, "#######0.00")
    ctl_3c0.Value = Format(vVar_2c, "#######0.00")
    ctl_3c0.Value = 0
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_a8.RecordCount > 0 Then
        ctl_3c0.Value = ""
    End If
    mField_60.MoveFirst
    mField_60.Find "acc_code = '" & "'"
    If Not mField_60.EOF Then
        ctl_3c0.Value = ""
    End If
    ctl_3c0.Value = 0
    mField_b0.MoveNext
    mField_f4 = 1
    mField_142 = 1
    mField_d2 = Me
    ctl_3c0.WindowTitle = ctl_3c0.WindowTitle
    ctl_3c0.Value = ctl_3bc.Value
    ctl_3c0.Value = CStr(Val(0))
    ctl_3c0.Value = ctl_3bc.Value
    ctl_3c0.Value = CStr(Val(ctl_3c0.Value))
    ctl_3c0.Value = ctl_3bc.Value
    ctl_3b4.WindowTitle = 1
    ctl_3b4.Value = "Type"
    ctl_3b4.Value = "Line"
    ctl_3b4.Value = "A/c Name"
    ctl_3b4.Value = "Value"
    ctl_3b4.Value = "A/c Code"
    ctl_3b4.Value = "Vch.No"
    ctl_3b4.Value = "BillVch.No"
    ctl_3b4.Value = 800
    ctl_3b4.Value = 0
    ctl_3b4.Value = 1500
    ctl_3b4.Value = 1200
    ctl_3b4.Value = 0
    sVar_40 = "Crea_BillList"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Disc_JV()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_60 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    Dim vVar_b8 As Variant
    If ctl_3b4.WindowTitle <> 1 Then
        If mField_88.RecordCount > 0 Then
            Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_bc
            Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_bc
        End If
        ctl_3b4.WindowTitle = 1
    End If
    If mField_d2 > 0 Then
        MsgBox "Please Check Discount / Excess Amt.. Not Match With Bill Amt", 64, "Message"
        MsgBox "Adjust More then Receipt...Not Allowed", 64, "Message"
    End If
    If mField_88.RecordCount > 0 Then
        Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_bc
        Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_bc
    End If
    mField_88.Requery
    mField_84.Requery
    Do
        If mField_80.RecordCount <= 0 Then
            mField_ac.Requery
            Me = Trim(txt_3f4) & Format(Val(vVar_b8), "0000000000")
            mField_ac!no_1 = 408
            mField_ac.Update
            mField_ac.Requery
        Else
            Me = 0
        End If
        Do
            mField_88.AddNew
            mField_88!bt = 808
            mField_88!id_no = 840
            mField_88!uid = 872
            mField_88!VchNo = 904
            mField_88!tran_type = 936
            mField_88!vchdate = 968
            mField_88!acc_code = 1032
            mField_88!tran_amt = 1096
            If "-" = Left(ctl_3b4.Value, 1) Then
                mField_88!dbcr = 1160
                mField_88!gross_qty = 1192
                Me = "DISCOUNT FOR "
            Else
                mField_88!dbcr = 1224
                mField_88!gross_qty = 1256
                Me = "EXCESS IN "
            End If
            If ctl_3bc.Value <> "PU" Then
                If "" <> Trim(ctl_3bc.Value) Then
                    mField_88!Naration = 1384
                Else
                    mField_88!Naration = 1448
                End If
            Else
                mField_88!Naration = 1512
            End If
            mField_88!acc_code2 = 1544
            mField_88.Update
            mField_90.Requery
            mField_94.Requery
            mField_94.MoveFirst
            mField_94.Find "acc_code = '" & ctl_3b4.Value & "'"
            mField_fa = mField_94
            Me = ctl_3bc
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_fc & "'"
                mField_94.MoveFirst
                mField_94.Find "acc_code = '" & ctl_3bc & "'"
                If Not mField_94.EOF Then
                    If "C" = ctl_3bc Then
                        mField_94!db_amt = 1780
                    Else
                        mField_94!cr_amt = 1860
                    End If
                    Call Proc_00707580()
                    mField_94!cl_bal = 1948
                    Call Proc_00707660()
                    mField_94!cl_dbcr = 1992
                    If 0 < ctl_3bc Then
                        mField_94!cl_bal = 2056
                    End If
                    mField_94.Update
                End If
                Me = ctl_3bc
            Loop
            ctl_3b4.Value = ""
            mField_88.AddNew
            mField_88!bt = 2264
            mField_88!id_no = 2296
            mField_88!uid = 2328
            mField_88!VchNo = 2360
            mField_88!tran_type = 2392
            mField_88!vchdate = 2424
            mField_88!acc_code = 2456
            mField_88!tran_amt = 2488
            If "-" = Left(ctl_3b4.Value, 1) Then
                mField_88!dbcr = 2552
                mField_88!gross_qty = 2584
            Else
                mField_88!dbcr = 2616
                mField_88!gross_qty = 2648
            End If
            If ctl_3bc.Value <> "PU" Then
                If "" <> Trim(ctl_3bc.Value) Then
                    mField_88!Naration = 2776
                Else
                    mField_88!Naration = 2840
                End If
            Else
                mField_88!Naration = 2904
            End If
            mField_88!acc_code2 = 2968
            mField_88.Update
            mField_94.MoveFirst
            mField_94.Find "acc_code = '" & mField_d8 & "'"
            mField_fa = mField_94
            Me = ctl_3bc
            Do
                mRsAux.MoveFirst
                mRsAux.Find "compon_code = '" & mField_fc & "'"
                mField_94.MoveFirst
                mField_94.Find "acc_code = '" & ctl_3bc & "'"
                If Not mField_94.EOF Then
                    If "D" = ctl_3bc Then
                        mField_94!cr_amt = 3140
                    Else
                        mField_94!db_amt = 3188
                    End If
                    Call Proc_00707580()
                    mField_94!cl_bal = 3276
                    Call Proc_00707660()
                    mField_94!cl_dbcr = 3320
                    If 0 < ctl_3bc Then
                        mField_94!cl_bal = 3384
                    End If
                    mField_94.Update
                End If
                Me = ctl_3bc
            Loop
        Loop
        If mField_80.RecordCount <= 0 Then
            mField_80.AddNew
            mField_80!bt = 3512
            mField_80!id_no = 3544
            mField_80!VchNo = 3576
            mField_80!tran_type = 3608
            mField_80!0x5202f8 = 3672
            mField_80!ID_NO1 = 3704
            mField_80!vchno1 = 3768
            mField_80!tran_type1 = 3832
            mField_80!bt = 3864
            mField_80!ID_NO2 = 3896
            mField_80!VCHNO2 = 3928
            mField_80!tran_type2 = 3976
            mField_80.Update
        End If
        If mField_84.RecordCount <= 0 Then
            mField_84.AddNew
        End If
        mField_84!bt = 4072
        mField_84!id_no = 4104
        mField_84!uid = 4136
        mField_84!VchNo = 4168
        mField_84!vchdate = 4200
        If mField_128 <> "Y" Then
            mField_84!refdate = 4248
            mField_84!refno = 4296
        End If
        mField_84!acc_code = 4328
        mField_84!tran_amt = 4360
        mField_84!Naration = 4392
        mField_84!tran_type = 4424
        mField_84!entry_date = 4452
        mField_84!userid = 4476
        mField_84.Update
        mField_84.Requery
    Loop
    Me = ctl_3c0.Value & "' " & "  and not (our_vchno = '" & cbo_no_1.Text & "' " & "  and bt  = '" & _
        mField_13c & "' " & "  and our_tran_type  = '" & gVar_18935ac & " "
    Me = ctl_3c0.Value & "' " & "  and not (our_vchno = '" & cbo_no_1.Text & "' " & "  and bt  = '" & _
        mField_13c & "' " & "  and our_tran_type  = '" & gVar_18931c8 & " "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open mField_bc, 4720, adOpenDynamic, adLockOptimistic
    ctl_3bc.Value = Format(vVar_50, "####0.00")
    ctl_3c0.Value = CStr(Val(ctl_3c0))
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    ctl_3c0.Value = Format(Val(ctl_3bc.Value), "#######0.00")
    ctl_3c0.Value = Format(Val(ctl_3c0.Value), "#######0.00")
    txt_330.Text = CStr(Val(txt_330.Text))
    txt_32c.Text = CStr(Val(txt_32c.Text))
    ctl_3bc.Value = Format(vVar_44, "####0.00")
    txt_330.Text = CStr(Val(txt_330.Text))
    txt_32c.Text = CStr(Val(txt_32c.Text))
    txt_330.Text = CStr(Val(txt_3f4.Value))
    txt_32c.Text = CStr(0)
    ctl_3b4.WindowTitle = 1
    mField_124 = 65535
    sVar_60 = "Disc_JV"
    sSqlQuery = "select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist "
    sSqlQuery = "where vchno = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub
