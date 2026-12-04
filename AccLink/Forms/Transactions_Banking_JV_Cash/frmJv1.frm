VERSION 5.00
Begin VB.Form frmJv1
   Caption         =   "frmJv1"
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
   Begin VB.ComboBox cbo_320
   End
   Begin VB.CommandButton cmd_328
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.CommandButton cmd_340
   End
   Begin VB.Label lbl_348
   End
   Begin VB.ComboBox cbo_34c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_354
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_368
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.ComboBox cbo_370
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.TextBox txt_38c
   End
   Begin VB.TextBox txt_390
   End
   Begin VB.TextBox txt_398
   End
   Begin VB.TextBox txt_39c
   End
   Begin VB.TextBox txt_acc_code_3a0
   End
   Begin VB.TextBox txt_3a4
   End
   Begin Crystal.CrystalReport CrystalReport_3ac
   End
   Begin Crystal.CrystalReport CrystalReport_3b0
   End
   Begin Crystal.CrystalReport CrystalReport_3c4
   End
   Begin VB.ComboBox cbo_3d4
   End
End
Attribute VB_Name = "frmJv1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJv1 (Forms/Transactions_Banking_JV_Cash/frmJv1.frm)
' SQL/ADO Procs : 37 (Total Procedures in Binary: 70)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_1e8 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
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
Private mField_a2 As Variant
Private mField_a4 As Variant
Private mField_a6 As Variant
Private mField_a8 As Variant
Private mField_aa As Variant
Private mField_ac As Variant
Private mField_b2 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c2 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d2 As Variant
Private mField_d4 As Variant
Private mField_d6 As Variant
Private mField_d8 As Variant
Private mField_da As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e2 As Variant
Private mField_ec As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0170e650()
    On Error GoTo ErrHandler
    mField_54.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "Proc_0170e650", Err.Number, Err.Description)
End Sub

Public Sub cmdBill2Bill_click()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_0 As Variant
    Dim vVar_44 As Variant
    Dim vVar_4c As Variant
    On Error GoTo ErrHandler
    MsgBox "At Present Please Use Sp. Transection Bill2Bill Option", 0
    txt_338.Text = cbo_354.Text
    txt_334.Text = "0.00"
    Me = "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mField_44.Open mField_9c, 0, adOpenUnspecified, cmd_318
    Me = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
        "  and our_tran_type = '" & vVar_44 & "' " & "  and acc_code = '" & vVar_4c & "' " & _
        "order by refno"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_9c, -20, vVar_0, adLockOptimistic
    ctl_3b8.WindowTitle = 1
    ctl_3b8.Value = 0
    ctl_3b8.Value = 800
    ctl_3b8.Value = 1200
    ctl_3b8.Value = 0
    ctl_3b8.Value = 1400
    ctl_3b8.Value = 500
    ctl_3b8.Value = 700
    ctl_3b8.Value = 1400
    ctl_3b8.Value = "Vch.No."
    ctl_3b8.Value = "Vch.Date"
    ctl_3b8.Value = "Ref.No."
    ctl_3b8.Value = "Ref.Date"
    ctl_3b8.Value = "Tran.Amt"
    ctl_3b8.Value = "Adj. Amt"
    ctl_3b8.Value = "bt"
    ctl_3b8.Value = "Tran2"
    ctl_3b8.Value = "Short2"
    ctl_3b8.Value = "Disc."
    txt_334.Text = "0.00"
    Do
        ctl_3b8.WindowTitle = ctl_3b8.WindowTitle
        ctl_3b8.Value = mRsTemp
        ctl_3b8.Value = Format(mRsTemp, "dd/mm/yyyy")
        ctl_3b8.Value = 0
        ctl_3b8.Value = Format(0, "dd/mm/yyyy")
        ctl_3b8.Value = Format(0, "#######0.00")
        ctl_3b8.Value = 0
        ctl_3b8.Value = ""
        ctl_3b8.Value = Format(0, "#####0.00")
        mField_44.MoveFirst
        mField_44.Find "tran_type = '" & "'"
        If Not mField_44.EOF Then
            ctl_3b8.Value = ""
        End If
        If mField_a0 = 1 Then
            txt_334.Text = CStr(Val(txt_334.Text))
        End If
        mField_74.MoveNext
    Loop
    txt_338.Text = Format(Val(cbo_354.Text), "#######0.00")
    Me = "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mField_44.Open mField_9c, 1476, adOpenDynamic, adLockOptimistic
    If "04'" = txt_334 Then
        Me = "select * from billhist " & "where bt <> 'CN' " & "  and acc_code = '" & txt_334 & "' " & _
            "order by vchno"
    Else
        Me = "select * from billhist " & "where bt <> 'DN' " & "  and acc_code = '" & txt_334 & "' " & _
            "order by vchno"
    End If
    Set rs_3c = New ADODB.Recordset
    mField_70.Open mField_9c, 1568, adOpenDynamic, adLockOptimistic
    ctl_3bc.WindowTitle = 1
    ctl_3bc.Value = 0
    ctl_3bc.Value = 800
    ctl_3bc.Value = 1200
    ctl_3bc.Value = 0
    ctl_3bc.Value = 1500
    ctl_3bc.Value = 500
    ctl_3bc.Value = 1500
    ctl_3bc.Value = "Vch.No."
    ctl_3bc.Value = "Vch.Date"
    ctl_3bc.Value = "Ref.No."
    ctl_3bc.Value = "Ref.Date"
    ctl_3bc.Value = "Bill Amt"
    ctl_3bc.Value = "Adj. Amt"
    ctl_3bc.Value = "bt"
    ctl_3bc.Value = "Tran Type"
    ctl_3bc.Value = "Short Name"
    ctl_3bc.Value = "Bal.Amt."
    Do
        ctl_3bc.WindowTitle = ctl_3bc.WindowTitle
        ctl_3bc.Value = txt_334
        ctl_3bc.Value = Format(txt_334, "dd/mm/yyyy")
        ctl_3bc.Value = IIf(8, "", txt_334)
        ctl_3bc.Value = Format(0, "dd/mm/yyyy")
        ctl_3bc.Value = Format(0, "#######0.00")
        ctl_3bc.Value = 0
        ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
        mField_44.MoveFirst
        mField_44.Find "tran_type ='" & "'"
        If Not mField_44.EOF Then
            ctl_3bc.Value = ""
        End If
        mField_70.MoveNext
    Loop
    ctl_3c0.WindowTitle = 1
    ctl_3c0.Value = "Line"
    ctl_3c0.Value = "A/c Name"
    ctl_3c0.Value = "Value"
    ctl_3c0.Value = "A/c Code"
    ctl_3c0.Value = "Vch.No"
    txt_338.Text = Format(Val(cbo_354.Text), "#######0.00")
    sVar_30 = "cmdBill2Bill_click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cboDiscAcc_Validate()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    If "" = Trim(CrystalReport_3c4.Value) Then
    Else
        mField_84.MoveFirst
        mField_84.Find "acc_code = '" & CrystalReport_3c4.Value & "'"
        If mField_84.EOF Then
            MsgBox "Account Name Not Found In Master", 64, "Message"
        Else
            sVar_30 = "cboDiscAcc_Validate"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cmdDisc_Click()
    Dim sSqlQuery As String
    Dim sVar_34 As String
    Dim vVar_54 As Variant
    On Error GoTo ErrHandler
    MsgBox "Whole Bill Adjusted", 64, "Message"
    Me = ctl_3bc.Value & "' " & "  and tran_type = '00' " & "order by vchno"
    Call OpenRecordsetCon(ctl_3bc.Value & "' " & "  and tran_type = '00' " & "order by vchno", ctl_3bc.Value & _
        "' " & "  and tran_type = '00' " & "order by vchno", ctl_3bc.Value & "' " & _
        "  and tran_type = '00' " & "order by vchno")
    If mField_78.RecordCount > 0 Then
        If ctl_3bc.Value <> vVar_54 Then
            MsgBox "JV Already Present You Cannot Create Auto", 0
        End If
    End If
    ctl_3c0.WindowTitle = 1
    Me = ctl_3bc.Value & "' "
    Call OpenRecordsetCon(ctl_3bc.Value & "' ", ctl_3bc.Value & "' ", ctl_3bc.Value & "' ")
    If mField_7c.RecordCount > 0 Then
        mField_7c.Delete
    End If
    Me = ctl_3bc.Value & "' "
    Call OpenRecordsetCon(ctl_3bc.Value & "' ", ctl_3bc.Value & "' ", ctl_3bc.Value & "' ")
    Do
        If ctl_3dc.Value <> ctl_3bc Then
            mField_88.MoveFirst
            mField_88.Find "acc_code = '" & ctl_3bc & "'"
            ctl_3c0.WindowTitle = "acc_code = '" & ctl_3bc
            ctl_3c0.Value = CStr(Me)
            ctl_3c0.Value = ctl_3bc
        End If
        mField_88.Requery
        mField_8c.Requery
        mField_8c.MoveFirst
        mField_8c.Find "acc_code = '" & ctl_3bc & "'"
        mField_da = mField_8c
        Me = ctl_3bc
        Do
            mRsAux.MoveFirst
            mRsAux.Find "compon_code = '" & mField_dc & "'"
            mField_8c.MoveFirst
            mField_8c.Find "acc_code = '" & ctl_3bc & "'"
            If Not mField_8c.EOF Then
                If "C" = ctl_3bc Then
                    mField_8c!db_amt = 724
                Else
                    mField_8c!cr_amt = 788
                End If
                Call Proc_00707580()
                mField_8c!cl_bal = 876
                Call Proc_00707660()
                mField_8c!cl_dbcr = 920
                If 0 < ctl_3bc Then
                    mField_8c!cl_bal = 984
                End If
                mField_8c.Update
            End If
            Me = ctl_3bc
            If "A000000000" = ctl_3bc Then
                mField_d6 = 1
            Else
            End If
            mField_d6 = 1
        Loop
        mField_80.Delete
        mField_80.MoveNext
    Loop
    sVar_34 = "cmdDisc_Click"
    sSqlQuery = "select * from jvxref "
    sSqlQuery = "where bt = 'JV' "
    sSqlQuery = "select * from inf "
    sSqlQuery = "select * from eff "
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub DeleteRecord_171d490()
    On Error GoTo ErrHandler
    If mField_b2 > 0 Then
        MsgBox "Balance : " & Format(Val(ctl_3bc.Value), "#######0.00") & " Remain Canoti Return", 64, "Message"
    End If
    mField_9c = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & ctl_3bc.Value & "' " & _
        "  and tran_type = '00'"
    mField_9c = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & ctl_3bc.Value & "' " & _
        "  and tran_type = '00'"
    Do
        Do
            mField_80.AddNew
            mField_80!bt = "JV"
            mField_80!id_no = cbo_368.Text
            mField_80!uid = mField_c8
            mField_80!VchNo = ctl_3c0.Value
            mField_80!tran_type = "O"
            mField_80!vchdate = txt_acc_code.Text
            mField_80!acc_code = ctl_3c0.Value
            mField_80!tran_amt = Val(ctl_3c0.Value)
            mField_80!dbcr = IIf(0, "C", "D")
            mField_80!Naration = ""
            mField_dc = ctl_3c0.Value
            Do
                Call Proc_00707580()
                Call Proc_00707660()
                mField_dc = ctl_3c0.Value
            Loop
        Loop
        ctl_3c0.Value = ""
    Loop
    mField_dc = ctl_3dc.Value
    Call Proc_00707580()
    Call Proc_00707660()
    mField_dc = "C"
    ctl_3b8.Value = Format(Val(ctl_3c0.Value), "####0.00")
    If Not ("A000000000" = "C") Then
        ctl_3bc.Value = Format(Val(CStr(Val(ctl_3c0.Value))), "#######0.00")
        ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
        ctl_3c0.WindowTitle = 1
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "DeleteRecord_171d490", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1724320()
    mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport_3ac.Value <> "" Then
        mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3ac.Value & "' "
    End If
    If CrystalReport_3b0.Value <> "" Then
        mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' "
    End If
    If cbo_300.Text <> "" Then
        mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' " & _
            "  and trim(vchno) = '" & cbo_300.Text & "' "
    End If
    If cbo_308.Text <> "" Then
        mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' " & _
            "  and trim(vchno) = '" & cbo_300.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' "
    End If
    mField_9c = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
        CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' " & _
        "  and trim(vchno) = '" & cbo_300.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_98, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
        CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' " & _
        "  and trim(vchno) = '" & cbo_300.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub AddRecord_1725670()
    Dim rs_50 As ADODB.Recordset
    Dim vVar_74 As Variant
    On Error GoTo ErrHandler
    MsgBox "Adjusted Amount Is Less Then " & gDefaultTranType & vVar_74 & _
        "Do You Want To Return ?", 20, "Confirmation For Less Adjustment"
    MsgBox "Adjusted Amount Is More Then " & gDefaultTranType & vVar_74 & _
        "Do You Want To Return ?", 20, "Confirmation For Excess Adjustment"
    mField_9c = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & "acc_code = '" & _
        mField_b8 & "'" & "' " & "  and our_tran_type = '" & vVar_74 & "' " & "  and Acc_code = '" & "' " & _
        "order by vchno"
    Set rs_50 = New ADODB.Recordset
    Do
        If -1 <> 0 Then
        Else
            ctl_3b4.WindowTitle = ctl_3b4.WindowTitle
            mField_e0 = ctl_3b4
        End If
        ctl_3b4.Value = mField_54!acc_code
        ctl_3b4.Value = ctl_3b8.Value
        If Not (rs_50.RecordCount) Then
            rs_50.MoveFirst
        End If
        rs_50.Find "vchno = '" & ctl_3b8.Value & "'"
        If rs_50.EOF Then
            rs_50.AddNew
        End If
        rs_50!bt = "JV"
        rs_50!bt = ctl_3b8.Value
        rs_50!id_no = cbo_368.Text
        rs_50!uid = mField_c8
        rs_50!VchNo = ctl_3b8.Value
        rs_50!vchdate = ctl_3b8.Value
        rs_50!refno = ctl_3b8.Value
        If IsNull(ctl_3b8.Value) Then
            rs_50!refdate = ctl_3b8.Value
        End If
        rs_50!our_vchno = cbo_no_1.Text
        rs_50!our_vchdate = txt_acc_code.Text
        rs_50!our_tran_type = mRsTemp!tran_type
        rs_50!tran_type = ctl_3b8.Value
        If Not rs_50.EOF Then
            rs_50!bill_amt = mField_54!tran_amt
        Else
            rs_50!bill_amt = Val(ctl_3b8.Value)
        End If
        rs_50!total_amt = Val(txt_338.Text)
        rs_50!adj_amt = Val(ctl_3b8.Value)
        rs_50!disc_amt = Val(ctl_3b8.Value)
        rs_50.Update
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "AddRecord_1725670", Err.Number, Err.Description)
End Sub

Private Sub Proc_0172a670()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_98.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "Proc_0172a670", Err.Number, Err.Description)
End Sub

Public Sub msgBill_DblClick()
    Dim sVar_44 As String
    Dim vVar_ac As Variant
    On Error GoTo ErrHandler
    mField_b2 = lbl_31c
    cbo_320.Text = Format(Val(ctl_3bc.Value), "#######0.00")
    cbo_320.Text = Format(Val(txt_338.Text), "#######0.00")
    cbo_320.AddItem vVar_ac
    sVar_44 = "msgBill_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_172c720()
    Dim rs_80 As ADODB.Recordset
    On Error GoTo ErrHandler
    mField_b4 = Me
    MsgBox "Delete Current Line   From Selection ? ", 4, "Confirmation For Delete Bill From Selection"
    txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
    txt_338.Text = Format(Val(ctl_3b8.Value), "#######0.00")
    ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
    mField_9c = "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & _
        "' " & "  and vchno = '" & ctl_3b8.Value & "' " & "  and tran_type = '" & ctl_3b8.Value & "' " & _
        "order by vchno"
    Set rs_80 = New ADODB.Recordset
    rs_80.Open "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & _
        "' " & "  and vchno = '" & ctl_3b8.Value & "' " & "  and tran_type = '" & ctl_3b8.Value & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    rs_80.MoveFirst
    rs_80.Find "vchno = '" & ctl_3b8.Value & "'"
    ctl_3bc.WindowTitle = ctl_3bc.WindowTitle
    mField_b2 = ctl_3bc
    ctl_3bc.Value = rs_80!VchNo
    ctl_3bc.Value = Format(rs_80!vchdate, "dd/mm/yyyy")
    ctl_3bc.Value = IIf(8, "", rs_80!refno)
    ctl_3bc.Value = Format(rs_80!refdate, "dd/mm/yyyy")
    ctl_3bc.Value = Format(rs_80!tran_amt, "#######0.00")
    ctl_3bc.Value = Format(((rs_80!adj_amt - Val(ctl_3b8.Value)) - Val(ctl_3b8.Value)), "#######0.00")
    ctl_3bc.Value = rs_80!bt
    ctl_3bc.Value = rs_80!tran_type
    ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
    mField_44.MoveFirst
    If Not (IsNull(rs_80!refno)) Then
        ctl_3bc.Value = rs_80!ShortName
    End If
    txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
    txt_338.Text = Format(Val(ctl_3b8.Value), "#######0.00")
    Do
        Do
            ctl_3b8.Value = ctl_3b8.Value
        Loop
    Loop
    ctl_3b8.WindowTitle = ctl_3b8.WindowTitle
    mField_b4 = ctl_3b8
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "QueryData_172c720", Err.Number, Err.Description)
End Sub

Private Sub Proc_01730bc0()
    Dim vVar_64 As Variant
    On Error GoTo ErrHandler
    If mField_c4 <> "INQ." Then
        If mField_e2 = 1 Then
        Else
            mField_e2 = 1
            mField_d8 = ctl_3c0
            CrystalReport_3c4.Value = vVar_64
            cbo_32c.Text = ctl_3c0.Value
        End If
        mField_84.MoveFirst
        mField_84.Find "name = '" & CrystalReport_3c4.Value & "'"
        If mField_84.EOF Then
            MsgBox "Data Error", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "Proc_01730bc0", Err.Number, Err.Description)
End Sub

Private Sub Proc_017316b0()
    txt_338.Text = Format(Val(txt_338.Text), "#######0.00")
    txt_334.Text = Format(Val(cbo_320.Text), "#######0.00")
    ctl_3b8.WindowTitle = ctl_3b8.WindowTitle
    ctl_3b8.Value = ctl_3bc.Value
    ctl_3b8.Value = cbo_320.Text
    ctl_3b8.Value = ctl_3bc.Value
    ctl_3b8.Value = Format(Val(cbo_320.Text), "#######0.00")
    ctl_3b8.Value = ctl_3bc.Value
    ctl_3bc.Value = Format(Val(cbo_320.Text), "#######0.00")
    ctl_3bc.Value = Format(Val(ctl_3bc.Value), "#######0.00")
    cbo_320.Text = ""
End Sub

Private Sub Proc_01734930()
    Dim vVar_54 As Variant
    If Not ("" = Trim(CrystalReport_3c4)) Then
        If mField_e2 <> 1 Then
            If mField_e2 = 1 Then
                ctl_3c0.Value = CrystalReport_3c4.Value
                ctl_3c0.Value = cbo_32c.Text
                ctl_3c0.Value = CrystalReport_3c4.Value
                ctl_3c0.Value = ctl_3bc.Value
            End If
            Do
                If 39 <= ctl_3c0 Then
                    ctl_3c0.Value = ctl_3c0.Value
                End If
            Loop
        End If
        mField_d8 = 1
        ctl_3c0.WindowTitle = 1
    Else
        mField_d8 = ctl_3c0
        ctl_3c0.WindowTitle = ctl_3c0
        ctl_3c0.Value = Format(ctl_3c0, "JV")
        ctl_3c0.Value = CrystalReport_3c4.Value
        ctl_3c0.Value = cbo_32c.Text
        ctl_3c0.Value = CrystalReport_3c4.Value
        ctl_3c0.Value = ctl_3bc.Value
    End If
    CrystalReport_3c4.Value = vVar_54
    cbo_32c.Text = ""
End Sub

Private Sub Proc_01736540()
    If gVar_1893274 = 0 Then
        If "" <> Trim(ctl_3cc.Value) Then
            cbo_354.Text = txt_39c.Text
            If mField_a0 <> 1 Then
                If txt_398.Text <> "Credit" Then
                Else
                    CrystalReport1.Value = 0
                End If
            End If
            mField_54.MoveFirst
            MsgBox "Account Not Found In Master", 64, "Restriction"
            txt_390.Text = Format(cbo_354, "##,##,##,##0.00") & IIf("C" = "", " Debit", " Credit")
        Else
            If mField_c2 = 0 Then
                Call Proc_0070dd40(lbl_348, 4)
            End If
        End If
    End If
End Sub

Private Sub Proc_01738cc0()
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & ctl_3d0.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        If ctl_3d0.Value <> "AUTO JV" Then
            MsgBox "Auto JV Can Not Add/Edit", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_1739230()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_38 As Variant
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    mField_9c = vVar_38 & ctl_3d8!tran_type & "' " & "order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open vVar_38 & ctl_3d8!tran_type & "' " & _
        "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    sSqlQuery = "Select * from inf "
    sSqlQuery = "where bt = 'JV' "
End Sub

Private Sub Proc_017399b0()
    If "" = Trim(ctl_3c8) Then
    Else
        mField_5c.Find "tran_type = '" & ctl_3c8!tran_type & "'"
        mField_5c.Find "vchno = '" & ctl_3c8.Value & "'"
        If mField_5c.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
        Call Proc_0070dd40(ctl_33c, 0)
    End If
End Sub

Private Sub Proc_0173a330()
    If mField_c4 = "Edit" Then
        If txt_acc_code.Text = 0 Then
            If 0 < mRsTemp!adj_amt Then
                MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub PrintReport_173a8b0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_68 As Variant
    If pArg1 = 13 Then
        If cbo_364 <> 0 Then
            If "MSFBILL" <> UCase(cbo_364) Then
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
                    CrystalReport_3c4.Value = vVar_68
                    CrystalReport_3c4.ReportFileName = "acc_code"
                Else
                    If CrystalReport_3c4 = gVar_1893180 Then
                        If "CBOACC" = UCase(ctl_33c) Then
                            MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                            Call Proc_00708900()
                            mField_58.Requery
                            mField_54.Requery
                            mRsAux.Requery
                        End If
                    End If
                    If ctl_3d8.Value = 0 Then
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
    mRsCheck.Open mField_9c, Left(gDataPath, Len(gDataPath)), Me, vVar_3c
    Me = "select * from addr "
    Call OpenRecordset("select * from addr ", "select * from addr ")
    Me = "Select * from inf " & "where bt = 'JV' " & "order by bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_5c.Open mField_9c, rs_3c, adOpenForwardOnly, 0x428cb6
    Me = "Select * from infrem " & "where bt = 'JV' " & "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_60.Open mField_9c, vVar_80, vVar_78, vVar_0
    Me = "Select * from eff " & "where bt = 'JV' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_9c, 8, adOpenDynamic, adLockOptimistic
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_9c, 40, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_9c, 72, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_58.Open mField_9c, 104, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    mField_8c.Open mField_9c, vVar_80, vVar_78, "Name"
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_88.Open mField_9c, 156, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type > '02' and  acc_type not in ('51','52')) " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_84.Open mField_9c, 188, adOpenDynamic, adLockOptimistic
    CrystalReport_3c4.Value = vVar_78
    CrystalReport_3c4.ReportFileName = "acc_code"
    Me = "Select * from trantype " & "where BT = 'JV' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_9c, vVar_80, vVar_78, ""
    CrystalReport_3ac.Value = vVar_78
    CrystalReport_3ac.ReportFileName = "tran_type"
    CrystalReport_3b0.Value = vVar_78
    CrystalReport_3b0.ReportFileName = "Acc_code"
    If mField_5c.RecordCount > 0 Then
        mField_5c.MoveLast
    End If
    Call Proc_00705630()
    If mField_5c.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_a6 = 65535
    Me = "INQ."
    sVar_24 = "JV"
    Call GetHelpToolTip()
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0173e700()
    ctl_3dc.WindowTitle = 0
    ctl_3dc.Value = ctl_3dc
    ctl_3dc.Value = 0
    mField_a4 = 65535
End Sub

Private Sub Proc_0173eac0()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "Proc_0173eac0", Err.Number, Err.Description)
End Sub

Private Sub Proc_0173efa0()
    If mField_a0 = 1 Then
    Else
        If mField_c4 = 0x4f52a8 Then
            mField_a0 = 1
            mField_a2 = ctl_3dc
            If Not ("" = Trim(ctl_3dc.Value)) Then
                cbo_34c.Text = ctl_3dc.Value
                cbo_354.Text = ctl_3dc.Value
                CrystalReport1.Value = 15
                mField_54.MoveFirst
                mField_54.Find "name = '" & ctl_3cc.Value & "'"
                If mField_54.EOF = -1 Then
                    MsgBox "Please Not Save This Entry " & ctl_3cc.Value & _
                        "Contect System Developer", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_01740bd0()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_368)) Then
        If mField_c4 = "Edit" Then
            mField_5c.Find "id_no = '" & cbo_368.Text & "'"
            If mField_5c.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_c4 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub Proc_01741b20()
    If mField_c4 = "Edit" Then
        If "" = 0 Then
            If 0 < mRsTemp!adj_amt Then
                MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub AddRecord_1741fd0()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_9c = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(txt_acc_code.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_acc_code.Text, "yyyymm") & "'", mRs)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mRsTemp!bt
        mField_48!tran_type = mRsTemp!tran_type
        mField_48!ser_val = Format(txt_acc_code.Text, "yyyymm")
        mField_48!no_1 = 0
        mField_48.Update
    End If
    mField_9c = "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_acc_code.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_48, "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & _
        "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_acc_code.Text, "yymmdd") & "'", mRs)
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!bt = mRsTemp!bt
        mField_48!tran_type = mRsTemp!tran_type
        mField_48!ser_val = Format(txt_acc_code.Text, "yymmdd")
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub Proc_01743d80()
    Dim rs_30 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If mField_c4 = 0x4f52a8 Then
            cbo_no_1.Text = Trim(cbo_no_1)
            If Len(cbo_no_1.Text) <> 9 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
            End If
        End If
        mRsTemp.Find "name = '" & ctl_3d0.Value & "'"
        mField_9c = "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '" & mRsTemp!tran_type & "' "
        Set rs_30 = New ADODB.Recordset
        mField_c0 = 65535
        Call Proc_0070dd40(ctl_33c, 0)
    End If
End Sub

Private Sub Proc_017447b0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    If mField_ac = 0 Then
        mField_ac = 1
    Else
    End If
    mField_c4 = 0x4f52a8
    Call Proc_00705630()
    sVar_14 = "JV"
    cbo_368.Text = GetSeries()
    txt_3a4.Text = "0.00"
    txt_acc_code_3a0.Text = "0.00"
    CrystalReport1.Value = txt_acc_code
    mRs.BeginTrans
End Sub

Private Sub Proc_01744c70()
    Dim sVar_14 As String
    If mField_c4 <> "INQ." Then
        sVar_14 = "11100111111"
        Call Proc_00706fc0()
        mRs.RollbackTrans
        mField_c4 = "INQ."
        Call Proc_00705630()
        mField_a6 = 65535
        txt_39c.Text = ""
        txt_398.Text = ""
        Call Proc_0070dd40(ctl_33c, 0)
    End If
End Sub

Private Sub DeleteRecord_1744f40()
    Dim sVar_14 As String
    Dim vVar_a8 As Variant
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        mField_9c = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
            "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_74, "select * from payhist " & "where bt = 'JV' " & _
            "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & _
            "' ", mRs)
        If Not (mField_74.RecordCount) Then
            MsgBox "Jv Contain Bill2Bill Adj. Data" & mRsTemp!tran_type & _
                "If You Edit Then All Bill2Bill Adj. Will Lost And You Have To Reenter It" & _
                "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
                "  and our_tran_type = '" & mRsTemp!tran_type & "' " & vVar_a8 & _
                "DO YOU WANT TO CONTINUE ? ", 292, "Confirmation"
            If MsgBox "Jv Contain Bill2Bill Adj. Data" & mRsTemp!tran_type & "If You Edit Then All Bill2Bill Adj. Will Lost And You Have To Reenter It" & "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' " & vVar_a8 & "DO YOU WANT TO CONTINUE ? ", 292, "Confirmation" <> 6 Then
                Do
                    If Not mField_74.EOF Then
                        mField_9c = "update billhist set adj_amt = adj_amt - " & mField_74!adj_amt & " " & _
                            "where bt = '" & mField_74!bt & "' " & "  and vchno = '" & mField_74!VchNo & _
                            "' " & "  and tran_type = '" & mField_74!tran_type & "'"
                        mRs.Execute "update billhist set adj_amt = adj_amt - " & mField_74!adj_amt & " " & _
                            "where bt = '" & mField_74!bt & "' " & "  and vchno = '" & mField_74!VchNo & _
                            "' " & "  and tran_type = '" & mField_74!tran_type & "'"
                        mField_74.Delete
                        mField_74.Update
                        mField_74.MoveNext
                    End If
                Loop
            End If
            mField_9c = "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
                "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
            mRs.Execute "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & _
                "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "
            sVar_14 = "00011000001"
            Call Proc_00706fc0()
            mField_c4 = "Edit"
            Call Proc_00705630()
            mRs.BeginTrans
        End If
    End If
End Sub

Private Sub Proc_017461f0()
    Dim vVar_18 As Variant
    CrystalReport_3b0.Value = vVar_18
    CrystalReport_3ac.Value = vVar_18
    mField_c4 = "INQ."
    mField_5c.MoveFirst
End Sub

Private Sub DeleteRecord_1746450()
    Dim sSqlQuery As String
    Dim sVar_2bc As String
    Dim vVar_248 As Variant
    On Error GoTo ErrHandler
    If ctl_3d0.Value <> "AUTO JV" Then
        MsgBox "Auto JV Can Not Delete", 64, "Message"
    End If
    If "Auto JV Can Not Delete" = 0 <> 8 Then
        If 8 < "Auto JV Can Not Delete" <> 8 Then
            MsgBox "Interest JV Can Not Add/Edit", 64, "Message"
        End If
    End If
    MsgBox "Do You Want To Delete Current Record " & "Interest JV Can Not Add/Edit" & _
        "Voucher No. :  ", 36, "Confirmation"
    mField_9c = "delete from billhist " & "where bt = '" & "' " & "  and tran_type = '" & "' " & _
        "  and vchno = '" & "'"
    mField_9c = "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & _
        "  and our_vchno = '" & "'"
    Call OpenRecordsetCon(mField_74, "select * from payhist " & "where bt = '" & "' " & _
        "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "'", mRs)
    Do
        If mField_60 = 0 Then
            mField_9c = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & _
                "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & _
                "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '" & "'"
        End If
    Loop
    mField_9c = "delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'"
    sVar_2bc = gVar_18931dc
    If gVar_18931dc = "Y" Then
        If "" = Val("delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'") Then
            If gVar_18931dc = 0x4f0e7c Then
                mField_9c = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & _
                    "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & _
                    "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '"
                Call OpenRecordsetCon(mField_48, "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & _
                    "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & _
                    "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & _
                    "  and vchno = '", mRs)
                If "delete from inf " & "where bt = '" = Val(Right(cbo_no_1, 4)) Then
                    If gVar_18931dc = "C" Then
                        mField_9c = "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & _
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
                mField_da = mField_54
                mField_dc = 0
                Do
                    If mField_d6 = 0 Then
                        If mField_48 = 0 Then
                            If mField_54 = 0 Then
                                Call Proc_00707580()
                                Call Proc_00707660()
                            End If
                            mField_dc = 0
                        End If
                    End If
                Loop
            End If
            mField_d6 = 1
        Loop
    End If
    Call Proc_00707b50()
    mField_c4 = "INQ."
    mField_5c.MoveLast
    mField_c4 = "INQ."
    sSqlQuery = "select * from trantypeser "
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "DeleteRecord_1746450", Err.Number, Err.Description)
End Sub

Private Sub Proc_0174b370()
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
    If mField_c4 = "Edit" Then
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
                    If "" = Trim(ctl_3d0.Value) Then
                        MsgBox "Transaction Type Required", 64, "Message"
                    End If
                    MsgBox "Zero amount Transaction . . . Can't save", 64, "Restriction"
                Loop
                If mField_c4 = 0x4f52a8 Then
                    mField_9c = "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & "' " & _
                        "  and tran_type = '" & ctl_3dc.Value & "' " & "order by bt,vchno"
                    Set rs_6c = New ADODB.Recordset
                    MsgBox "Voucher No. Already Exist" & ctl_3dc.Value & _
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
    mField_9c = "delete * from infrem " & "where bt = 'JV' " & "  and id_no = '" & cbo_no_1 & "'"
    mField_9c = "delete * from billhist " & "where bt = 'JV' " & "  and id_no = '" & "'"
    sVar_54 = "11100111111"
    Call Proc_00706fc0()
    sVar_34 = mField_c4
    mField_c4 = "INQ."
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_33c, 0)
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "Proc_0174b370", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_48 As Variant
    On Error GoTo ErrHandler
    If mField_5c.EOF Then
        Call Proc_00707b50()
    End If
    If mRsTemp.RecordCount > 0 Then
        mRsTemp.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mRsTemp.Find "tran_type = '" & "'"
    Do
        cbo_3d4.Value = ""
    Loop
    If mField_60.RecordCount > 0 Then
        Do
            mField_60.MoveFirst
            mField_60.Find "id_no = '" & "'"
            mField_60.Find "remcode = '" & cbo_3d4.Value & "'"
            If Not mField_60.EOF Then
                If vVar_48 = 0 Then
                    cbo_3d4.Value = 0
                End If
            End If
        Loop
    End If
    cbo_368.Text = 0
    cbo_no_1.Text = 0
    If IsNull(0) Then
        cbo_370.Text = 0
    Else
        cbo_370.Text = ""
    End If
    cbo_36c.Text = ""
    Me = "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & "' " & "order by line_no"
    Set rs_3c = New ADODB.Recordset
    mField_6c.Open mField_9c, 332, adOpenDynamic, adLockOptimistic
    Do
        If Not mField_6c.EOF Then
            mField_54.MoveFirst
            mField_54.Find "acc_code = '" & "'"
            mField_a4 = Me
            ctl_3dc.WindowTitle = rs_3c
            ctl_3dc.Value = 0
            ctl_3dc.Value = Format(0, "######0.00")
            ctl_3dc.Value = IIf("C" = 0, "Debit", "Credit")
            If "C" = 0 Then
                txt_acc_code_3a0.Text = CStr(Val(txt_acc_code_3a0.Text))
            Else
                txt_3a4.Text = CStr(Val(txt_3a4.Text))
            End If
            mField_6c.MoveNext
        End If
    Loop
    txt_39c.Text = Format(Val(txt_3a4.Text), "######0.00")
    txt_398.Text = "Credit"
    txt_39c.Text = Format(Val(txt_acc_code_3a0.Text), "######0.00")
    txt_398.Text = "Debit"
    txt_39c.Text = "0.00"
    txt_398.Text = ""
    Call Proc_00707b50()
    sVar_30 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub AddRecord_17545e0()
    Dim rs_70 As ADODB.Recordset
    Dim sVar_34 As String
    Dim sVar_38 As String
    Dim sVar_48 As String
    Dim vVar_17c As Variant
    On Error GoTo ErrHandler
    If "" <> Trim(cbo_364) Then
        cbo_3d4.Value = cbo_364.Text
    End If
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & ctl_3d0.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    End If
    Do
        If "" <> Trim(cbo_3d4.Value) Then
            mField_60.AddNew
            mField_60!bt = "JV"
            mField_60!id_no = cbo_368.Text
            mField_60!uid = mField_c8
            mField_60!VchNo = cbo_no_1.Text
            mField_60!tran_type = mRsTemp!tran_type
            mField_60!remcode = cbo_3d4.Value
            mField_60!remark = cbo_3d4.Value
            mField_60.Update
        End If
    Loop
    sVar_48 = "*From JV*"
    sVar_34 = "*From JV*"
    Do
        sVar_48 = "*From JV*"
    Loop
    sVar_38 = "C"
    Do
        mField_68.AddNew
        mField_68!bt = "JV"
        mField_68!id_no = cbo_368.Text
        mField_68!uid = mField_c8
        mField_68!VchNo = cbo_no_1.Text
        mField_68!tran_type = mRsTemp!tran_type
        mField_68!vchdate = txt_acc_code.Text
        mField_68!acc_code = ctl_3dc.Value
        mField_68!tran_amt = Val(ctl_3dc.Value)
        mField_68!dbcr = Left(ctl_3dc.Value, 1)
        If "D" = vVar_17c Then
            mField_9c = "select * from billhist " & "where bt = '" & ctl_3d0.Value & "' " & _
                "  and tran_type = '" & "02" = ctl_3dc.Value & "' " & "  and vchno = '" & "'"
            Call OpenRecordsetCon(mField_70, "select * from billhist " & "where bt = '" & ctl_3d0.Value & _
                "' " & "  and tran_type = '" & "02" = ctl_3dc.Value & "' " & "  and vchno = '" & "'", mRs)
            If Not (mField_70.RecordCount) Then
                mField_70.AddNew
            End If
            mField_70!bt = "JV"
            mField_70!id_no = cbo_368.Text
            mField_70!uid = mField_c8
            mField_70!VchNo = cbo_no_1.Text
            mField_70!vchdate = txt_acc_code.Text
            mField_70!refno = cbo_370.Text
            mField_70!refdate = ctl_35c.Text
            mField_70!acc_code = mField_54!acc_code
            mField_70!tran_amt = Val(ctl_3dc.Value)
            mField_70!tran_type = mRsTemp!tran_type
            mField_70.Update
        End If
        Do
            If Not mRsTemp.EOF Then
                If Not mRsTemp.EOF Then
                    If "C" = Left(ctl_3dc.Value, 1) Then
                    Else
                        mField_54!cr_amt = (mField_54!cr_amt + Val(ctl_3dc.Value))
                    End If
                    Call Proc_00707580()
                    Call Proc_00707660()
                Else
                End If
            End If
        Loop
    Loop
    mField_9c = "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & _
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
    mField_5c!bt = "JV"
    mField_5c!id_no = cbo_368.Text
    mField_5c!uid = mField_c8
    mField_5c!VchNo = cbo_no_1.Text
    mField_5c!vchdate = txt_acc_code.Text
    mField_5c!refdate = ctl_35c.Text
    mField_5c!refno = cbo_370.Text
    mField_5c!acc_code = ctl_3dc.Value
    mField_5c!Naration = cbo_36c.Text
    mField_5c!tran_type = mRsTemp!tran_type
    mField_5c!entry_date = mRsTemp!tran_type
    mField_5c!tran_amt = Val(ctl_3dc.Value)
    mField_5c!dbcr = Left(ctl_3dc.Value, 1)
    mField_5c!userid = 0
    mField_5c!adj_amt = (0 + (rs_70!adj_amt + rs_70!disc_amt))
    mField_5c!uid = mField_c8
    mField_5c.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmJv1", "AddRecord_17545e0", Err.Number, Err.Description)
End Sub

Private Sub Proc_0175b560()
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

Private Sub Proc_0175bd10()
    If mField_a0 = 1 Then
        If ctl_3dc.Value <> "Debit" Then
        Else
            txt_3a4.Text = CStr(Val(txt_3a4.Text))
        End If
        ctl_3dc.Value = ctl_3cc.Value
        ctl_3dc.Value = cbo_34c.Text
        ctl_3dc.Value = cbo_354.Text
        ctl_3dc.Value = CrystalReport1.Value
        ctl_3dc.Value = mField_54!acc_code
        Do
            If 39 <= ctl_3dc.Value Then
                ctl_3dc.Value = ctl_3dc.Value
            End If
        Loop
    End If
    mField_a4 = 1
    ctl_3dc.WindowTitle = 0
    ctl_3dc.Value = ctl_3cc.Value
    ctl_3dc.Value = cbo_34c.Text
    ctl_3dc.Value = Format(Val(cbo_354.Text), "######0.00")
    ctl_3dc.Value = CrystalReport1.Value
    ctl_3dc.Value = mField_54!acc_code
    txt_acc_code_3a0.Text = "N"
    txt_3a4.Text = "N"
    Do
        If ctl_3dc.Value <> "Debit" Then
        Else
            txt_3a4.Text = CStr(Val(txt_3a4.Text))
        End If
    Loop
    txt_39c.Text = Format(Val(txt_3a4.Text), "######0.00")
    txt_39c.Text = Format(Val(txt_acc_code_3a0.Text), "######0.00")
    txt_398.Text = "Debit"
    txt_39c.Text = "0.00"
    txt_398.Text = ""
    cbo_34c.Text = ""
    cbo_354.Text = ""
End Sub
