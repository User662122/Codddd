VERSION 5.00
Begin VB.Form frmOpRecPay
   Caption         =   "frmOpRecPay"
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_total_amt
   End
   Begin VB.ComboBox cbo_VchNo
   End
   Begin VB.ComboBox cbo_refno
   End
   Begin VB.ComboBox cbo_Naration
   End
   Begin VB.ComboBox cbo_id_no
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_op_dbcr
   End
   Begin VB.TextBox txt_op_bal
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_refdate
   End
   Begin VB.TextBox txt_vchdate
   End
   Begin VB.TextBox txt_acc_code
   End
End
Attribute VB_Name = "frmOpRecPay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOpRecPay (Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm)
' SQL/ADO Procs : 21 (Total Procedures in Binary: 37)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_5e As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_e1b2c0(ByRef pArg1 As Variant)
    If pArg1 = 122 Then
        If mField_5e = 0 Then
            mField_58 = "Select * from accmst " & _
                "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & _
                "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"
            mField_5e = 65535
        Else
            If gDefaultTranType = "Receipt" Then
                mField_58 = "Select * from accmst " & "where acc_type in ('01','51') " & _
                    "  and grp_flag <> 'Y' " & "order by name"
            Else
                mField_58 = "Select * from accmst " & "where acc_type in ('02','52') " & _
                    "  and grp_flag <> 'Y' " & "order by name"
                mField_58 = "Payment" & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & _
                    "  and grp_flag <> 'Y' " & _
                    "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"
            End If
        End If
        Call OpenRecordsetCon(mRsCheck, "Payment" & _
            "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & _
            "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name", mRs)
        txt_acc_code.ReportFileName = "acc_code"
    End If
End Sub

Private Sub QueryData_e1b6d0()
    If Not ("" = Trim(txt_acc_code.Value)) Then
        mField_58 = "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & "  and acc_code = '" & _
            txt_acc_code.Value & "' " & "order by vchno"
        Call OpenRecordsetCon(mField_48, "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & _
            "  and acc_code = '" & txt_acc_code.Value & "' " & "order by vchno", mRs)
        If mField_60 = "Edit" Then
            txt_334.Text = Format(Val(txt_334.Text), "#######0.00")
        End If
    End If
End Sub

Private Sub Proc_00e1baf0()
    If Not ("" = Trim(txt_acc_code.Value)) Then
        txt_op_bal.Text = "0.00"
        mRsCheck.MoveFirst
        txt_op_bal.Text = Format(txt_acc_code!op_bal, "######0.00")
        txt_op_dbcr.Text = mRsCheck!op_dbcr
        txt_op_dbcr.Text = ""
        MsgBox "Opening Balance Not entered In Master", 64, "Data Mismatch"
        MsgBox "Op. Bal.  Not Exist ..Still You Want To Continue ?", 36, "Confirmation Of Data Mismatch"
    End If
End Sub

Private Sub Proc_00e1c390()
    If mField_60 = 0x4f52a8 Then
        cbo_id_no.Text = GetSeries()
    End If
End Sub

Private Sub Proc_00e1c490()
    If mField_4c.RecordCount > 0 Then
        mField_4c.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mField_4c.Find "name = '" & ctl_360.Value & "'"
    If mField_4c.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
End Sub

Private Sub Proc_00e1c930()
    mField_44.Find "tran_type = '" & 0!tran_type & "'"
    mField_44.Find "vchno = '" & ctl_364.Value & "'"
    If mField_44.EOF = -1 Then
        MsgBox "Voucher Not Found", 64, "Message"
    Else
    End If
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub QueryData_e1ce90()
    mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
        "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If ctl_348.Value <> "" Then
        mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
            "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' "
    End If
    If ctl_34c.Value <> "" Then
        mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
            "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' "
    End If
    If cbo_310.Text <> "" Then
        mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
            "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
            "  and trim(vchno) = '" & cbo_310.Text & "' "
    End If
    If cbo_308.Text <> "" Then
        mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
            "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
            "  and trim(vchno) = '" & cbo_310.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' "
    End If
    mField_58 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
        "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
        "  and trim(vchno) = '" & cbo_310.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_54, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & _
        "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
        "  and trim(vchno) = '" & cbo_310.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub Proc_00e1e200()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_54.RecordCount > 0 Then
        mField_4c.MoveFirst
        mField_4c.Find "tran_type = '" & vVar_24 & "'"
        If mField_4c.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpRecPay", "Proc_00e1e200", Err.Number, Err.Description)
End Sub

Private Sub Proc_00e1eda0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If pArg2 = 4 Then
        Call Proc_007074d0()
        If gVar_18933f4 <> -188 Then
        Else
            Call Proc_007074d0()
            If gVar_18933f4 <> 0 Then
            Else
                Call Proc_007074d0()
                If gVar_18933f4 <> 0 Then
                Else
                    Call Proc_007074d0()
                    If gVar_18933f4 <> 0 Then
                    Else
                        Call Proc_007074d0()
                        If gVar_18933f4 <> 0 Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                End If
            End If
        End If
    End If
    If pArg2 = 2 Then
        Call Proc_007074d0()
    End If
End Sub

Private Sub PrintReport_e1f440()
    Dim rs_28 As ADODB.Recordset
    Dim sVar_84 As String
    Call Proc_00703b80()
    Call OpenConnection()
    sVar_84 = gDefaultTranType
    If gDefaultTranType = "Receipt" Then
    Else
        If gDefaultTranType = "Payment" Then
        Else
            If gDefaultTranType = "Journal Voucher" Then
            Else
                If gDefaultTranType = "Debit Note" Then
                Else
                    If gDefaultTranType = "Credit Note" Then
                        mField_64 = "DN"
                    End If
                End If
            End If
        End If
    End If
    mField_58 = "select * from control "
    Call OpenRecordsetCon(mSql, "select * from control ", mRs)
    If gVar_18931cc <> 0 Then
        If gDefaultTranType = "Receipt" Then
            mField_58 = "Select * from accmst " & "where acc_type in ('01','51') " & _
                "  and grp_flag <> 'Y' " & "order by name"
        Else
            If gDefaultTranType = "Payment" Then
                mField_58 = "Select * from accmst " & "where acc_type in ('02','52') " & _
                    "  and grp_flag <> 'Y' " & "order by name"
            Else
                mField_58 = "Select * from accmst " & _
                    "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & _
                    "  and grp_flag <> 'Y' " & _
                    "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"
            End If
        End If
    End If
    Call OpenRecordsetCon(mRsCheck, "Select * from accmst " & _
        "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & _
        "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name", mRs)
    txt_acc_code.ReportFileName = "acc_code"
    mField_58 = "select * from OpPayHist order by bt,vchdate,vchno"
    Call OpenRecordsetCon(mField_44, "select * from OpPayHist order by bt,vchdate,vchno", mRs)
    mField_58 = "select * from OpPayHist " & "where bt = '" & "DN" & "' " & "order by vchno"
    Call OpenRecordsetCon(mField_44, "select * from OpPayHist " & "where bt = '" & "DN" & "' " & _
        "order by vchno", mRs)
    mField_58 = "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from trantype " & "where bt = '" & "DN" & "' " & _
        "order by bt,name", mRs, adOpenDynamic, adLockOptimistic
    ctl_360.ReportFileName = 0x4f783c
    ctl_348.ReportFileName = "tran_type"
    ctl_34c.ReportFileName = "Acc_code"
    If Not (mField_44.RecordCount) Then
        mField_44.MoveLast
    End If
    Call Proc_00705630()
    mField_5c = 65535
End Sub

Private Sub Proc_00e20290()
    Dim sVar_14 As String
    If "" = Trim(cbo_VchNo) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_60 = "Edit"
        Call Proc_00705630()
    End If
End Sub

Private Sub Proc_00e205e0()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpRecPay", "Proc_00e205e0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_e20ac0()
    Dim sVar_14 As String
    sVar_14 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    If mField_4c < 0 Then
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mField_58 = "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & "  and acc_code = '" & _
        txt_acc_code.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(mField_48, "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & _
        "  and acc_code = '" & txt_acc_code.Value & "' " & "order by vchno", mRs)
    Call Proc_00707b50()
End Sub

Private Sub Proc_00e22570()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_60 = 0x4f52a8
    Call Proc_00705630()
End Sub

Private Sub Proc_00e22720()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_60 = "INQ."
    Call Proc_00705630()
    mField_5c = ctl_758
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub Proc_00e22970()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_44.RecordCount > 0 Then
        mField_44.MoveFirst
    End If
    mField_44.Find "vchno = '" & vVar_24 & "'"
    If Not mField_44.EOF Then
        mField_5c = 65535
    End If
    If mField_44.RecordCount <> 0x8004d00e Then
    Else
        MsgBox CStr(mField_44.RecordCount) & " :- " & "vchno = '" & vVar_24, 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpRecPay", "Proc_00e22970", Err.Number, Err.Description)
End Sub

Private Sub Proc_00e237a0()
    If Not ("" = Trim(cbo_VchNo)) Then
        cbo_VchNo.Text = UCase(cbo_VchNo)
        If "" <> Left(cbo_VchNo, 2) Then
            cbo_VchNo.Text = Left(cbo_VchNo, 8)
        End If
        If mField_60 = 0x4f52a8 Then
            cbo_VchNo.Text = Trim(cbo_VchNo)
            cbo_VchNo.Text = cbo_VchNo & Trim(cbo_VchNo)
        End If
        If mField_44.RecordCount > 0 Then
            mField_44.MoveFirst
        End If
        mField_44.Find "vchno = '" & cbo_VchNo.Text & "'"
        If Not mField_44.EOF Then
            MsgBox "Voucher No. Already Exist", 64, "message"
        End If
    End If
End Sub

Private Sub AddRecord_e23ea0()
    Dim sVar_18 As String
    Dim sVar_28 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_VchNo) Then
                MsgBox "Voucher No. Required", 64, "Message"
                cbo_VchNo.AddItem 0
                Do
                    Do
                        If "" = Trim(txt_acc_code.Value) Then
                            MsgBox "Party Name Required", 64, "Message"
                        Else
                            MsgBox "Amount Required", 64, "Message"
                        End If
                    Loop
                Loop
                If mField_60 = 0x4f52a8 Then
                    If Not (mField_44.RecordCount) Then
                        mField_44.MoveFirst
                        mField_44.Find "vchno = '" & cbo_VchNo.Text & "'"
                        MsgBox "Voucher No Already Exist" & "Amount Required" & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                    mRs.BeginTrans
                    mSql!no_1 = Val(cbo_id_no.Text)
                    mSql.Update
                    mField_44.AddNew
                End If
                If mField_60 = "Edit" Then
                    If Not (mField_44.RecordCount) Then
                        mField_44.MoveFirst
                        mField_44.Find "vchno = '" & cbo_VchNo.Text & "'"
                        MsgBox "Voucher No Not Exist" & "Amount Required" & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                    mRs.BeginTrans
                End If
                sVar_28 = "11100111111"
                Call Proc_00706fc0()
                sVar_18 = mField_60
                mField_60 = "INQ."
                mRs.CommitTrans
                Call Proc_00705630()
                Call Proc_0070dd40(ctl_2fc, 0)
            End If
        End If
    End If
End Sub

Private Sub SaveRecord_e24d70()
    mField_44!bt = mField_64
    mField_44!id_no = cbo_id_no.Text
    mField_44!VchNo = cbo_VchNo.Text
    mField_44!uid = mField_68
    mField_44!vchdate = txt_vchdate.Text
    mField_44!refno = cbo_refno.Text
    mField_44!refdate = txt_refdate.Text
    mField_44!total_amt = Val(cbo_total_amt.Text)
    mField_44!acc_code = txt_acc_code.Value
    mField_44!Naration = cbo_Naration.Text
    mField_44!tran_type = mField_4c!tran_type
    mField_44.Update
End Sub

Private Sub Proc_00e26ab0()
    mField_60 = "INQ."
    mField_44.MoveFirst
    mField_60 = "INQ."
    mField_44.MoveLast
End Sub
