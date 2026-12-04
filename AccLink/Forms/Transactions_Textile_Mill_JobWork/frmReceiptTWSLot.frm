VERSION 5.00
Begin VB.Form frmReceiptTWSLot
   Caption         =   "frmReceiptTWSLot"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.ComboBox cbo_334
   End
   Begin VB.ComboBox cbo_338
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_340
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.ComboBox cbo_354
   End
   Begin VB.ComboBox cbo_358
   End
   Begin VB.ComboBox cbo_35c
   End
   Begin VB.ComboBox cbo_360
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_368
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.ComboBox cbo_370
   End
   Begin VB.Label lbl_374
   End
   Begin VB.TextBox txt_378
   End
   Begin VB.TextBox txt_380
   End
   Begin VB.TextBox txt_RecPcs
   End
   Begin VB.TextBox txt_388
   End
   Begin VB.TextBox txt_38c
   End
   Begin VB.TextBox txt_390
   End
   Begin VB.TextBox txt_394
   End
   Begin VB.TextBox txt_398
   End
   Begin VB.TextBox txt_39c
   End
   Begin VB.TextBox txt_recmtr
   End
   Begin VB.TextBox txt_3a4
   End
   Begin VB.TextBox txt_3ac
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_3dc
   End
   Begin Crystal.CrystalReport CrystalReport_3e4
   End
   Begin Crystal.CrystalReport CrystalReport_3e8
   End
   Begin Crystal.CrystalReport CrystalReport_3f4
   End
   Begin Crystal.CrystalReport CrystalReport_3f8
   End
   Begin VB.TextBox txt_3fc
   End
End
Attribute VB_Name = "frmReceiptTWSLot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmReceiptTWSLot (Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm)
' SQL/ADO Procs : 29 (Total Procedures in Binary: 58)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_108 As Variant
Private mField_10c As Variant
Private mField_10e As Variant
Private mField_1e4 As Variant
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
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c8 As Variant
Private mField_ca As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_016ac440()
    If mRsCheck.RecordCount > 0 Then
        mRsCheck.MoveFirst
    End If
    cbo_358.Text = cbo_3dc.Value
End Sub

Private Sub Proc_016ac740()
    mRsCheck.MoveFirst
    cbo_358.Text = cbo_3dc.Value
End Sub

Private Sub Proc_016accd0()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_3f4)) Then
        mField_4c.MoveFirst
        MsgBox "Please Select Item From List", 64, "Message"
        CrystalReport_3f4.Value = vVar_40
    End If
End Sub

Private Sub Proc_016ad0f0()
    Dim vVar_f8 As Variant
    If "" = Trim(txt_3fc.Value) Then
        cbo_344.AddItem vVar_f8
    Else
        If mField_c8 = 1 Then
            CrystalReport1.WindowTitle = 1
            Do
                If CrystalReport1 <= CrystalReport1 Then
                    CrystalReport1.WindowTitle = txt_3fc.Value
                    CrystalReport1.Value = ctl_3d8
                    CrystalReport1.Value = txt_3fc.Value
                    CrystalReport1.Value = ctl_3d8
                End If
            Loop
            CrystalReport1.WindowTitle = 1
        End If
    End If
End Sub

Public Sub cboLotNo_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_58 As Variant
    txt_38c.Text = txt_3fc.Value
    If mField_48.RecordCount > 0 Then
        mField_48.MoveFirst
        mField_48.Find "lotno = '" & txt_3fc.Value & "'"
    End If
    If "Y" = txt_38c Then
        If mField_100 = 0x4f52a8 Then
            MsgBox "All Row Material Receipt..No Pending", 64, "Message"
        End If
    End If
    txt_380.Text = txt_38c
    Set rs_3c = New ADODB.Recordset
    mField_5c.Open "Select Name from Item where ItemCode = " & txt_38c, 16, adOpenDynamic, adLockOptimistic
    If mField_5c.RecordCount > 0 Then
        txt_398.Text = txt_38c
        txt_388.Text = txt_38c
        CrystalReport_3f4.Value = vVar_58
    End If
    CrystalReport_3f4.Value = vVar_58
    mField_5c.Close
    txt_38c.Text = txt_38c
    txt_378.Text = txt_38c
    txt_390.Text = Format$(Val(txt_38c), "######0.00")
    txt_394.Text = Format$(Val(txt_38c), "######0.00")
    MsgBox "Invalid Issue No...Select From List", 64, "Message"
    If mField_100 = 0x4f52a8 Then
        MsgBox "All Meters of this Issue are Received", 64, "You cannot receive against this issue document"
    End If
    sVar_30 = "cboLotNo_Validate"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_16b0100()
    Dim sSqlQuery As String
    Dim vVar_34 As Variant
    If Not ("" = Trim(CrystalReport_3f8)) Then
        mSql.MoveFirst
        mSql.Find "name = '" & CrystalReport_3f8.Value & "'"
        If mSql.EOF Then
        Else
            mField_70 = 2 & vVar_34.Value & "' " & "  and ReceiptFin = 'N' " & "  and tran_type = '01' " & _
                "order by IssueDocNo"
            Call OpenRecordsetCon(mField_48, 2 & vVar_34.Value & "' " & "  and ReceiptFin = 'N' " & _
                "  and tran_type = '01' " & "order by IssueDocNo", mRs)
            If Not (mField_48.RecordCount) Then
                MsgBox "No Data Pending For Receipt", 64, "Message"
            Else
            End If
        End If
    End If
    sSqlQuery = "select * from IssueMst "
    sSqlQuery = "where millcode = '"
End Sub

Private Sub Proc_016b07b0()
    Dim vVar_118 As Variant
    Dim vVar_a8 As Variant
    If "" = Trim(cbo_300.Text) Then
        cbo_36c.Text = "N"
        cbo_360.Text = "N"
        cbo_368.Text = "N"
        Do
            If 1 <= cmd_2fc Then
                cbo_36c.Text = CStr(Val(cbo_36c.Text))
                cbo_360.Text = CStr(Val(cbo_360.Text))
                cbo_368.Text = CStr(Val(cbo_368.Text))
            End If
        Loop
        If mField_f4 = -1 Then
            CrystalReport1.Value = CStr(CrystalReport1.Value)
            CrystalReport1.Value = Format$(Val(cbo_300.Text), "######0.00")
            CrystalReport1.Value = Format$(Val(cbo_304.Text), "######0.00")
            CrystalReport1.Value = CStr(0)
            CrystalReport1.Value = vVar_a8
        Else
            CrystalReport1.WindowTitle = CrystalReport1.Value
            CrystalReport1.Value = CStr(CStr(0))
            CrystalReport1.Value = Format$(Val(cbo_300.Text), "######0.00")
            CrystalReport1.Value = Format$(Val(cbo_304.Text), "######0.00")
            CrystalReport1.Value = CStr(0)
            cbo_334.Text = CStr(CrystalReport1)
            cbo_338.Text = ""
            Do
                If 1 <= CrystalReport1 Then
                    cbo_338.Text = Format(Val(CrystalReport1.Value), "####0.000")
                End If
            Loop
        End If
    End If
    cbo_304.Text = ""
    cbo_300.Text = ""
    cbo_300.AddItem vVar_118
End Sub

Private Sub QueryData_16b1f10()
    mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
        "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' "
    If CrystalReport_3e4.Value <> "" Then
        mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
            "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
            "  and a.suppcode = '" & CrystalReport_3e4.Value & "' "
    End If
    If cbo_314.Text <> "" Then
        mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
            "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
            "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & _
            "' "
    End If
    If CrystalReport_3e8.Value <> "" Then
        mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
            "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
            "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & _
            "' " & "  and a.itemcode = " & CrystalReport_3e8.Value & " "
    End If
    If cbo_320.Text <> "" Then
        mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
            "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
            "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
            "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & _
            "' " & "  and a.itemcode = " & CrystalReport_3e8.Value & " " & "  and trim(receiptdocno) = '" & _
            cbo_320.Text & "' "
    End If
    mField_70 = "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
        "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
        "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & "' " & _
        "  and a.itemcode = " & CrystalReport_3e8.Value & " " & "  and trim(receiptdocno) = '" & _
        cbo_320.Text & "' " & "order by format(receiptdocdate,'yyyymmdd'),receiptdocno"
    Call OpenRecordset(mField_68, "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & _
        "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & _
        "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & _
        "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & "' " & _
        "  and a.itemcode = " & CrystalReport_3e8.Value & " " & "  and trim(receiptdocno) = '" & _
        cbo_320.Text & "' " & "order by format(receiptdocdate,'yyyymmdd'),receiptdocno")
End Sub

Private Sub PrintReport_16b3400()
    Dim vVar_2c As Variant
    mField_70 = "select * from Item order by Name"
    Call OpenRecordsetCon(mField_4c, "select * from Item order by Name", mRs)
    CrystalReport_3f4.Value = vVar_2c
    CrystalReport_3f4.ReportFileName = "ItemCode"
End Sub

Public Sub cmdOk_Clock()
    Dim sVar_34 As String
    Dim vVar_8c As Variant
    mField_bc = ctl_3ec
    ctl_3ec.Value = ctl_3f0.Value
    ctl_3ec.Value = txt_38c.Text
    ctl_3ec.Value = CrystalReport_3f4.Value
    ctl_3ec.Value = Format(Val(cbo_360.Text), "#####0.000")
    ctl_3ec.Value = Format(Val(cbo_368.Text), "####0")
    ctl_3ec.Value = Format(Val(cbo_36c.Text), "#####0.000")
    ctl_3ec.Value = Format(Val(cbo_370.Text), "#####0.00")
    ctl_3ec.Value = Format(Val(txt_3a4.Text), "######0.00")
    ctl_3ec.Value = cbo_364.Text
    ctl_3ec.Value = Format(Val(txt_3ac.Text), "#####0.000")
    ctl_3ec.Value = cbo_35c.Text
    Do
        ctl_3ec.Value = ctl_3ec.Value
    Loop
    ctl_3ec.WindowTitle = ctl_3ec.WindowTitle
    mField_bc = ctl_3ec
    ctl_3ec.Value = ctl_3f0.Value
    ctl_3ec.Value = txt_38c.Text
    ctl_3ec.Value = CrystalReport_3f4.Value
    ctl_3ec.Value = Format(Val(cbo_360.Text), "#####0.000")
    ctl_3ec.Value = Format(Val(cbo_368.Text), "####0")
    ctl_3ec.Value = Format(Val(cbo_36c.Text), "#####0.000")
    ctl_3ec.Value = Format(Val(cbo_370.Text), "#####0.00")
    ctl_3ec.Value = Format(Val(txt_3a4.Text), "######0.00")
    ctl_3ec.Value = cbo_364.Text
    ctl_3ec.Value = Format(Val(txt_3ac.Text), "#####0.000")
    ctl_3ec.Value = cbo_35c.Text
    cbo_334.Text = "N"
    cbo_338.Text = "N"
    cbo_330.Text = "N"
    cbo_328.Text = "N"
    Do
        If ctl_3ec <= 0 Then
            cbo_328.Text = CStr(Val(cbo_328.Text))
            cbo_334.Text = CStr(Val(cbo_334.Text))
            cbo_338.Text = CStr(Val(cbo_338.Text))
            cbo_330.Text = CStr(Val(cbo_330.Text))
        End If
    Loop
    cbo_330.Text = "#####0.000"
    Do
        ctl_3d8.Value = ""
    Loop
    Do
        ctl_3d8.WindowTitle = ctl_3d8.WindowTitle
        ctl_3d8.Value = CrystalReport1.Value
    Loop
    CrystalReport_3f4.Value = vVar_8c
    cbo_35c.Text = ""
    cbo_360.Text = ""
    cbo_368.Text = ""
    cbo_36c.Text = ""
    cbo_370.Text = ""
    txt_3a4.Text = ""
    cbo_364.Text = ""
    txt_3ac.Text = ""
    sVar_34 = "cmdOk_Clock"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016b9a50()
    Dim vVar_24 As Variant
    mRsCheck.MoveFirst
    mRsCheck.Find "ReceiptDocNo = '" & vVar_24 & "'"
    If mRsCheck.EOF Then
        mRsCheck.MoveLast
    End If
    cbo_358.Text = cbo_3dc.Value
End Sub

Private Sub PrintReport_16ba070()
    Dim vVar_64 As Variant
    Dim vVar_b4 As Variant
    CrystalReport1.SelectionFormula = 1
    mField_ca = CrystalReport1
    MsgBox "Do You Want To Edit Current Taka", 36, "Confirmation"
    If MsgBox "Do You Want To Edit Current Taka", 36, "Confirmation" <> 6 Then
        If CrystalReport1.Value = 0 Then
            mField_f4 = 65535
            CrystalReport1.Value = vVar_64
            cbo_304.Text = CrystalReport1.Value
            cbo_300.Text = CrystalReport1.Value
            cbo_304.AddItem vVar_b4
            MsgBox "Do You Want To Delete Current Taka", 292, "Confirmation"
            If MsgBox "Do You Want To Delete Current Taka", 292, "Confirmation" <> 6 Then
                If CrystalReport1.Value = 0 Then
                    If CrystalReport1.WindowTitle <> 2 Then
                        CrystalReport1.WindowTitle = 1
                    Else
                    End If
                    Do
                        If CrystalReport1 <= CrystalReport1 Then
                            CrystalReport1.Value = CStr(CrystalReport1)
                        End If
                    Loop
                End If
            End If
        End If
    End If
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_30 As String
    Dim vVar_84 As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If 0x1893170 = 0x18933f4 Then
        mField_48.Requery
        mField_4c.Requery
        CrystalReport_3f4.Value = vVar_84
        CrystalReport_3f4.ReportFileName = "ItemCode"
        CrystalReport_3e8.Value = vVar_84
        CrystalReport_3e8.ReportFileName = "ItemCode"
        mSql.Requery
        CrystalReport_3f8.Value = vVar_84
        CrystalReport_3f8.ReportFileName = "Acc_Code"
        CrystalReport_3e4.Value = vVar_84
        CrystalReport_3e4.ReportFileName = "Acc_Code"
    Else
        If pArg2 = 4 Then
            Call Proc_007074d0()
            If cbo_3dc <> Me Then
            Else
                Call Proc_007074d0()
                If cbo_3dc <> Me Then
                Else
                    Call Proc_007074d0()
                    If cbo_3dc <> Me Then
                    Else
                        Call Proc_007074d0()
                        If cbo_3dc <> Me Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                End If
            End If
        End If
        If "CBOMILL" = UCase(ctl_30c) Then
            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                mSql.Requery
                CrystalReport_3f8.Value = vVar_84
                CrystalReport_3f8.ReportFileName = "Acc_Code"
            Else
                If "CBOITEM" = UCase(Me) Then
                    MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                    If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                        mField_4c.Requery
                        CrystalReport_3f4.Value = vVar_84
                        CrystalReport_3f4.ReportFileName = "ItemCode"
                    Else
                        mRsAux.MoveFirst
                        sVar_30 = "Form_KeyDown"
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
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    Dim vVar_ac As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = gDefaultTranType
    sVar_24 = "Mill Receive"
    Call CheckUserFormRights()
    Me = "select * from control"
    Call OpenRecordsetCon("select * from control", "select * from control", "select * from control")
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'TWSTAKARE'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = -24
        mRsAux!no_1 = 8
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'TWSTAKARE'"
    End If
    If 1 = vVar_40 Then
        mField_10e = 65535
    Else
    End If
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'IT-AC-IN'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = 152
        mRsAux!Series = 184
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = vVar_40 Then
        mField_ec = 65535
    Else
    End If
    Me = ""
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'JOB-CHG'"
    If Not mRsAux.EOF Then
        Me = vVar_40 & Format(vVar_48, "000000000")
        If mField_b8 = "000000000" Then
            MsgBox "Job Charge Code Not Define" & vVar_48 & _
                "Please First Define A/c Other Wise Data Not Save", 64, "Mesage"
        End If
    Else
        MsgBox "Job Charge Code Not Define" & vVar_48 & _
            "Please First Define A/c Other Wise Data Not Save", 64, "Mesage"
    End If
    Me = ""
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'RECTRNTYPE'"
    If Not mRsAux.EOF Then
        Me = Trim(vVar_40)
    End If
    Me = "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & _
        "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & _
        "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'")
    If mField_64.RecordCount > 0 Then
        Me = 0
    End If
    Me = "select * from ReceiptMst " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
        "order by ReceiptDocNo"
    Call OpenRecordsetCon("select * from ReceiptMst " & "where bt = 'PU' " & "  and tran_type = '" & _
        mField_e0 & "' " & "order by ReceiptDocNo", "select * from ReceiptMst " & "where bt = 'PU' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by ReceiptDocNo", "select * from ReceiptMst " & _
        "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "order by ReceiptDocNo")
    Me = "select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"
    Call OpenRecordsetCon("select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo")
    Me = "select * from Item order by Name"
    Call OpenRecordsetCon("select * from Item order by Name", "select * from Item order by Name", "select * from Item order by Name")
    CrystalReport_3f4.Value = vVar_ac
    CrystalReport_3f4.ReportFileName = "ItemCode"
    CrystalReport_3e8.Value = vVar_ac
    CrystalReport_3e8.ReportFileName = "ItemCode"
    Me = "select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"
    Call OpenRecordsetCon("select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where tran_type = '01' " & _
        "order by IssueDocNo")
    Me = "INQ."
    If mRsCheck.RecordCount > 0 Then
        mRsCheck.MoveLast
    End If
    Me = "select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon("select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & _
        "order by name", "select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & _
        "order by name", "select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & _
        "order by name")
    CrystalReport_3f8.Value = vVar_ac
    CrystalReport_3f8.ReportFileName = "Acc_Code"
    CrystalReport_3e4.Value = vVar_ac
    CrystalReport_3e4.ReportFileName = "Acc_Code"
    Me = ""
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'EXCPLA'"
    If Not mRsAux.EOF Then
        Me = Format(0, "000000000")
    Else
        MsgBox "Excise PLA Code Not Define", 64, "Mesage"
    End If
    Me = "Select * from inf " & "where bt = 'PU' " & "  and id_no < '9000000000' " & _
        "order by vchdate,bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_90.Open mField_70, vVar_ac, vVar_ac, vVar_ac
    Me = "Select * from eff " & "where bt = 'PU' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_98.Open mField_70, "ReceiptDocNo", adOpenDynamic, adLockOptimistic
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mField_88.Open mField_70, 388, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_8c.Open mField_70, 420, adOpenDynamic, adLockOptimistic
    Me = "Select * from PTH " & "where bt = 'PU' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_a0.Open mField_70, 452, adOpenDynamic, adLockOptimistic
    Me = "Select * from PTL " & "where bt = 'PU' " & "order by id_no,vchno,line_no"
    Set rs_3c = New ADODB.Recordset
    mField_a4.Open mField_70, 484, adOpenDynamic, adLockOptimistic
    ctl_3ec.WindowTitle = 1
    ctl_3ec.Value = "Iss.Docno"
    ctl_3ec.Value = "Lot No"
    ctl_3ec.Value = "Finish Itemcode"
    ctl_3ec.Value = "Finish Item"
    ctl_3ec.Value = "Grey MTR"
    ctl_3ec.Value = 0x537344
    ctl_3ec.Value = "Meter"
    ctl_3ec.Value = "Proc.Rate"
    ctl_3ec.Value = "Total"
    ctl_3ec.Value = "Naration"
    ctl_3ec.Value = "Shortage"
    ctl_3ec.Value = "FIN ?"
    ctl_3ec.Value = 1000
    ctl_3ec.Value = 800
    ctl_3ec.Value = 200
    ctl_3ec.Value = 1200
    ctl_3ec.Value = 800
    ctl_3ec.Value = 1000
    ctl_3ec.Value = 1500
    ctl_3ec.Value = 1000
    ctl_3ec.Value = 500
    CrystalReport1.WindowTitle = 1
    CrystalReport1.Value = vVar_ac
    CrystalReport1.Value = "SrNo"
    CrystalReport1.Value = "Grey.Mtrs."
    CrystalReport1.Value = "Fin.Mtrs."
    CrystalReport1.Value = "LineNo"
    CrystalReport1.Value = "ItemLineNo"
    CrystalReport1.Value = 500
    CrystalReport1.Value = 1000
    CrystalReport1.Value = 200
    Call Proc_00705630()
    If mRsCheck.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016c2910()
    If mField_100 <> "INQ." Then
        MsgBox "Last Transaction Not Ended", 64, "Exit Message"
    Else
        mRs.Close
    End If
End Sub

Private Sub DeleteRecord_16c2a70()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_30 As String
    Dim sVar_34 As String
    Dim sVar_4c As String
    Dim sVar_50 As String
    If ctl_3ec.WindowTitle <> 1 Then
        MsgBox "No Detail Entered", 64, "Can''t Save Entry"
    End If
    mField_70 = "select * from receiptdet " & "where receiptdocno = '" & CrystalReport_3f8.Value & "' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by line_no"
    Call OpenRecordsetCon(mField_44, "select * from receiptdet " & "where receiptdocno = '" & _
        CrystalReport_3f8.Value & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no", mRs)
    Do
        mField_70 = "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
            "  and doc_no = '" & "' " & "  and ItemCode = " & CrystalReport_3f8.Value
    Loop
    mField_70 = "select * from takadet " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
        "  and vchno = '" & "' "
    Set rs_54 = New ADODB.Recordset
    Do
        mField_70 = "Select * from IssueMst " & "where IssueDocNo = " & ctl_3ec.Value & " " & _
            "  and tran_type = '01'"
        Call OpenRecordsetCon(mField_48, "Select * from IssueMst " & "where IssueDocNo = " & ctl_3ec.Value & _
            " " & "  and tran_type = '01'", mRs)
        mField_48!RecPcs = (Val(ctl_3ec.Value) + "Select * from IssueMst " & "where IssueDocNo = " & ctl_3ec.Value)
        mField_70 = "select * from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
            "  and doc_no = '" & "' " & "  and ItemCode = " & ctl_3ec.Value
        Call OpenRecordsetCon(mField_54, "select * from itemtrn " & "where bt = 'PU' " & _
            "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & "' " & "  and ItemCode = " & _
            ctl_3ec.Value, mRs)
        mField_54!old_bal = (ctl_34c.Text - Date)
        mField_54!tran_qty = (Val(mField_54!tran_qty) + mField_44.Fields(0x4f899c))
        If mField_b8 = "" Then
            sVar_18 = mField_b8
        End If
    Loop
    If mField_b8 = "" Then
        MsgBox "First Define JOB Charge A/c In Company Setu", 64, "Message"
        MsgBox "Data NOT Save..", 64, "Message"
    End If
    sVar_50 = "Job Charge"
    sVar_34 = "PU"
    Call PostLedgerVoucher()
    sVar_4c = "Job Charge"
    sVar_34 = "PU"
    Call PostLedgerVoucher()
    mField_70 = "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
        "  and vchno = '" & mField_dc & "'"
    Call OpenRecordsetCon(mField_a8, "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & _
        mField_e0 & "' " & "  and vchno = '" & mField_dc & "'", mRs)
    mField_70 = "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & _
        "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & _
        mField_e0 & "'"
    Call OpenRecordsetCon(mField_ac, "select * from billhist " & "where bt = 'PU' " & _
        "  and tran_type = '98' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & _
        "  and tran_type = '" & mField_e0 & "'", mRs)
    mField_70 = "Select * from inf " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & _
        "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & _
        "order by bt,vchno"
    Set rs_54 = New ADODB.Recordset
    mField_70 = "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & _
        "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & _
        "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"
    Set rs_54 = New ADODB.Recordset
    sVar_50 = 0x4f8fdc
    sVar_4c = "Exc PLA"
    sVar_30 = "PU"
    Call PostLedgerVoucher()
    sVar_50 = 0x4f8fdc
    sVar_4c = "Exc PLA"
    sVar_30 = "PU"
    Call PostLedgerVoucher()
    mField_70 = "Select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"
End Sub

Public Sub Data_Assign()
    Dim rs_5c As ADODB.Recordset
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_5c As Variant
    Dim vVar_7c As Variant
    Call Proc_00705d30()
    If mRsCheck.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_358.Text = ""
    Me = ""
    cbo_364.Text = ""
    cbo_354.Text = ""
    mSql.MoveFirst
    mSql.Find "acc_code = '" & "'"
    If mSql.EOF Then
        MsgBox "Mill Name Not Found In Master", 64, "Message"
    End If
    CrystalReport_3f8.Value = vVar_7c
    cbo_334.Text = Format$(Val(""), "######0.00")
    cbo_338.Text = Format$(Val(""), "######0.00")
    cbo_328.Text = Format$(Val(""), "######0.00")
    cbo_330.Text = Format$(Val(""), "######0.00")
    cbo_344.Text = Format$(Val(""), "######0.00")
    cbo_340.Text = Format$(Val(""), "######0.00")
    cbo_33c.Text = Format$(Val(""), "######0.00")
    Me = "select * from receiptdet " & "where receiptdocno = '" & "' " & "  and tran_type = '" & mField_e0 & _
        "' " & "order by line_no"
    Call OpenRecordsetCon("select * from receiptdet " & "where receiptdocno = '" & "' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by line_no", "select * from receiptdet " & _
        "where receiptdocno = '" & "' " & "  and tran_type = '" & mField_e0 & "' " & _
        "order by line_no", "select * from receiptdet " & "where receiptdocno = '" & "' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by line_no")
    CrystalReport1.WindowTitle = 1
    ctl_3d8.WindowTitle = 0
    ctl_3ec.WindowTitle = 1
    Do
        mField_4c.MoveFirst
        mField_4c.Find "ItemCode = '" & "'"
        ctl_3ec.WindowTitle = ctl_3ec.WindowTitle
        ctl_3ec.Value = 0
        Me = "select * from takadet " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
            "  and vchno = '" & cbo_358.Text & "' " & "  and line_no = " & CStr(ctl_3ec.WindowTitle) & " " & _
            "order by line"
        Set rs_5c = New ADODB.Recordset
        mField_6c.Open mField_70, 920, adOpenDynamic, adLockOptimistic
        Do
            If Not mField_6c.EOF Then
                ctl_3d8.WindowTitle = ctl_3d8.WindowTitle
                ctl_3d8.Value = ctl_3d8
                ctl_3d8.Value = Format(ctl_3d8, "######0.00")
                ctl_3d8.Value = Format(0, "######0.00")
                ctl_3d8.Value = CStr(vVar_5c)
                mField_6c.MoveNext
            End If
        Loop
        mField_44.MoveNext
    Loop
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
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    Me = 0x4f52a8
    Call Proc_00705630()
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = 'PU'"
    Me = Format((0 + 1), "0000000000")
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "ReceiptNo" & "'"
    sVar_24 = "########0"
    Call Proc_00705fd0()
    cbo_358.Text = (0 + 1)
    ctl_3d8.WindowTitle = 0
    ctl_3ec.WindowTitle = 1
    CrystalReport_3f8.Value = vVar_88
    cbo_358.AddItem -1
    sVar_30 = "Add_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_44 As Variant
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Me = "Edit"
    Call Proc_00705630()
    CrystalReport_3f8.Value = vVar_44
    sVar_30 = "Edit_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Delete_Pro()
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    MsgBox "Do You Want To Delete Current Record", 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record", 36, "Confirmation" <> 7 Then
    Else
        mRs.BeginTrans
        If mRsCheck.RecordCount > 0 Then
            mRsCheck.MoveLast
        End If
        mRsAux.MoveFirst
        mRsAux.Find "Prog_Name = '" & "ReceiptNo" & "'"
        If Val(cbo_358.Text) = vVar_40 Then
            vVar_48 = (vVar_40 - 1)
            mRsAux.Update
        End If
        If Val(cbo_358.Text) = vVar_40 Then
            vVar_48 = (vVar_40 - 1)
            mField_64.Update
        End If
        mField_48.Close
        Me = "Select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"
        mField_48.Open mField_70, 156, adOpenDynamic, adLockOptimistic
        Call Proc_00705d30()
        mRs.CommitTrans
        Me = "INQ."
        If mRsCheck.EOF = -1 Then
            If mRsCheck.RecordCount > 0 Then
                mRsCheck.MoveLast
            End If
        End If
        sVar_30 = "Delete_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Calcel_Pro()
    Dim sVar_30 As String
    Me = "INQ."
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_30c, 0)
    sVar_30 = "Calcel_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_16dbac0()
    Dim vVar_c4 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If ctl_3ec.WindowTitle <> 1 Then
                MsgBox "No Detail Entered", 64, "Can't Save Entry"
            Else
                If "" = Trim(cbo_358) Then
                    MsgBox "Receipt Document No cannot be blank", 64, "Save Message"
                    cbo_358.AddItem vVar_c4
                Else
                    If mField_100 = 0x4f52a8 Then
                        mField_70 = "select * from ReceiptMst " & "where ReceiptDocNo = '" & cbo_358.Text & _
                            "' " & "  and bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"
                        Call OpenRecordsetCon(mRsTemp, "select * from ReceiptMst " & _
                            "where ReceiptDocNo = '" & cbo_358.Text & "' " & "  and bt = 'PU' " & _
                            "  and tran_type = '" & mField_e0 & "'", mRs)
                        If Not mRsTemp.EOF Then
                            mRsAux.MoveFirst
                            mField_100 = "INQ."
                        Else
                            MsgBox "Duplicate Receipt Document No Found In Master", 64, "Save Message"
                            cbo_358.AddItem vVar_c4
                        End If
                        Call Proc_00705630()
                        mField_100 = "INQ."
                        Call Proc_0070dd40(ctl_30c, 0)
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_016dcd10()
    Dim vVar_18 As Variant
    CrystalReport_3e4.Value = vVar_18
    CrystalReport_3e8.Value = vVar_18
    cbo_320.AddItem -1
    mField_100 = "INQ."
    mRsCheck.MoveFirst
    mField_100 = "INQ."
    mRsCheck.MoveLast
End Sub

Public Sub msfLine_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    mField_c8 = 1
    mField_ca = ctl_3ec
    mField_bc = 0x8001000d
    If "" = Trim(ctl_3ec.Value) Then
    Else
        txt_378.Text = ctl_3ec.Value
        txt_38c.Text = ctl_3ec.Value
        CrystalReport_3f4.Value = vVar_68
        cbo_360.Text = ctl_3ec.Value
        cbo_368.Text = ctl_3ec.Value
        cbo_36c.Text = ctl_3ec.Value
        cbo_370.Text = ctl_3ec.Value
        txt_3a4.Text = ctl_3ec.Value
        cbo_364.Text = ctl_3ec.Value
        txt_3ac.Text = ctl_3ec.Value
        cbo_35c.Text = ctl_3ec.Value
        sVar_44 = "msfLine_Click"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016e0570()
    ctl_3ec.WindowTitle = 1
End Sub

Private Sub Proc_016e0990()
    txt_39c.Text = CStr(0)
    txt_RecPcs.Text = Format(mField_48!RecPcs, "#####0.000")
    txt_recmtr.Text = Format(mField_48!recmtr, "#####0.000")
    txt_39c.Text = Format$(Val(CStr(Val(txt_394.Text))), "######0.00")
End Sub

Private Sub Proc_016e1290()
    If Not ("" = Trim(cbo_358)) Then
        If mRsCheck.RecordCount > 0 Then
            mRsCheck.MoveFirst
        End If
        If cbo_358 <> 0 Then
            cbo_358.Text = Trim(cbo_358)
            cbo_358.Text = cbo_358 & Trim(cbo_358)
        End If
        mRsCheck.Find "receiptdocno = '" & cbo_358.Text & "'"
        If Not mRsCheck.EOF Then
            MsgBox "Receipt Doc No. Allready Exist", 64, "Message"
        End If
    End If
End Sub

Public Sub Del_Pro()
    Dim sVar_30 As String
    Dim vVar_4c As Variant
    Me = vVar_4c
    Me = "select * from receiptdet " & "where receiptdocno = '" & vVar_4c & "' " & "  and tran_type = '" & _
        mField_e0 & "' " & "order by line_no"
    Call OpenRecordsetCon("select * from receiptdet " & "where receiptdocno = '" & vVar_4c & "' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by line_no", "select * from receiptdet " & _
        "where receiptdocno = '" & vVar_4c & "' " & "  and tran_type = '" & mField_e0 & "' " & _
        "order by line_no", "select * from receiptdet " & "where receiptdocno = '" & vVar_4c & "' " & _
        "  and tran_type = '" & mField_e0 & "' " & "order by line_no")
    Do
        mField_4c.MoveFirst
        mField_4c.Find "ItemCode = '" & vVar_4c & "'"
        mField_4c!QtyPcsRec = 76
        mField_4c!QtyPcsClStock = 140
        mField_4c!QtyMtrRec = 204
        mField_4c!QtyMtrClStock = 268
        mField_4c!cl_st = 332
        mField_4c!0x4f8ea4 = 396
        mField_4c!TotRecPcs = 460
        mField_4c!TotRecMts = 524
        mField_4c.Update
        Me = "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & _
            "  and doc_no = '" & cbo_358.Text & "' " & "  and ItemCode = " & mField_44
        mRs.Execute mField_70
        mField_48.Close
        Me = "Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & "  and tran_type = '01'"
        Call OpenRecordsetCon("Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & _
            "  and tran_type = '01'", "Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & _
            "  and tran_type = '01'", "Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & _
            "  and tran_type = '01'")
        If mField_48.RecordCount > 0 Then
            mField_48!RecPcs = 652
            mField_48!recmtr = 716
            mField_48!ReceiptFin = 748
            mField_48.Update
        End If
        mField_44.MoveNext
    Loop
    Me = "delete from receiptdet " & "where receiptdocno = '" & mField_44 & "' " & "  and tran_type = '" & _
        mField_e0 & "' "
    mRs.Execute mField_70
    mField_44.Requery
    mRsCheck.Delete
    mRsCheck.Requery
    sVar_30 = "Del_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016e5830()
    Dim rs_3c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_11c As Variant
    Dim vVar_68 As Variant
    mField_70 = "select * from inf " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "
    Set rs_3c = New ADODB.Recordset
    mField_70 = "select * from eff " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        mField_d0 = mField_8c
        mField_d4 = vVar_68
        Do
            If mField_d8 = 0 Then
                Call Proc_00707580()
                Call Proc_00707660()
                mField_d4 = vVar_68
            End If
        Loop
        mField_d8 = 1
    Loop
    mField_70 = mField_e0
    mField_70 = 0
    mField_70 = "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & cbo_358 & "' " & _
        "  and tran_type = '98' " & "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_70 = "select * from eff " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        mField_d0 = mField_8c
        mField_d4 = ""
        Do
            If mField_d8 = 0 Then
                Call Proc_00707580()
                Call Proc_00707660()
                mField_d4 = ""
            End If
        Loop
        mField_d8 = 1
    Loop
    mField_70 = vVar_11c & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_3c = New ADODB.Recordset
    mField_70 = vVar_11c & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    sSqlQuery = "delete * from billhist "
    sSqlQuery = "delete * from takadet "
End Sub
