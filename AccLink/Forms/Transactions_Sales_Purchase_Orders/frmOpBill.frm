VERSION 5.00
Begin VB.Form frmOpBill
   Caption         =   "frmOpBill"
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_uid
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.ComboBox cbo_334
   End
   Begin VB.ComboBox cbo_id_no
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_op_dbcr
   End
   Begin VB.TextBox txt_op_bal
   End
   Begin VB.TextBox txt_34c
   End
   Begin VB.TextBox txt_op_flag
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmOpBill"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOpBill (Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm)
' SQL/ADO Procs : 21 (Total Procedures in Binary: 39)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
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

Private Sub QueryData_16fec60()
    If Not ("" = Trim(txt_op_flag.Value)) Then
        If mField_66 <> 0 Then
            mField_60 = "select * from opbill " & "where bt = 'JV' " & "  and acc_code = '" & _
                txt_op_flag.Value & "' " & "order by vchno"
        Else
            mField_60 = Me & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & _
                txt_op_flag.Value & "' " & "order by vchno"
        End If
        Call OpenRecordsetCon(mField_48, Me & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno", mRs)
        If mField_68 = "Edit" Then
            txt_340.Text = Format(Val(txt_340.Text), "#######0.00")
        End If
    End If
End Sub

Private Sub Proc_016ff300()
    If Not ("" = Trim(txt_op_flag.Value)) Then
        txt_op_bal.Text = "0.00"
        mRsCheck.MoveFirst
        txt_op_bal.Text = Format(txt_op_flag!op_bal, "######0.00")
        txt_op_dbcr.Text = mRsCheck!op_dbcr
        txt_op_dbcr.Text = ""
        MsgBox "Opening Balance Not entered In Master", 64, "Data Mismatch"
    End If
End Sub

Private Sub Proc_016ffb10()
    If mField_68 = 0x4f52a8 Then
        cbo_id_no.Text = GetSeries()
    End If
End Sub

Private Sub Proc_016ffd00()
    mSql.MoveFirst
    mSql.Find "name = '" & ctl_364.Value & "'"
    If mSql.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
End Sub

Private Sub Proc_017000d0()
    mField_44.Find "tran_type = '" & 0!tran_type & "'"
    mField_44.Find "vchno = '" & ctl_36c.Value & "'"
    If mField_44.EOF = -1 Then
        MsgBox "Voucher Not Found", 64, "Message"
    Else
    End If
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub QueryData_1700630()
    If mField_66 <> 0 Then
        mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.amount " & _
            "from opbill a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    Else
        mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    End If
    If ctl_354.Value <> "" Then
        mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            ctl_354.Value & "' "
    End If
    If ctl_358.Value <> "" Then
        mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            ctl_354.Value & "' " & "  and a.acc_code = '" & ctl_358.Value & "' "
    End If
    If cbo_304.Text <> "" Then
        mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            ctl_354.Value & "' " & "  and a.acc_code = '" & ctl_358.Value & "' " & "  and trim(vchno) = '" & _
            cbo_304.Text & "' "
    End If
    If cbo_30c.Text <> "" Then
        mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & _
            ctl_354.Value & "' " & "  and a.acc_code = '" & ctl_358.Value & "' " & "  and trim(vchno) = '" & _
            cbo_304.Text & "' " & "  and trim(refno) = '" & cbo_30c.Text & "' "
    End If
    mField_60 = Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & ctl_354.Value & _
        "' " & "  and a.acc_code = '" & ctl_358.Value & "' " & "  and trim(vchno) = '" & cbo_304.Text & "' " & _
        "  and trim(refno) = '" & cbo_30c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_5c, Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_354.Value & "' " & "  and a.acc_code = '" & ctl_358.Value & "' " & _
        "  and trim(vchno) = '" & cbo_304.Text & "' " & "  and trim(refno) = '" & cbo_30c.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub Proc_01701d80()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_5c.RecordCount > 0 Then
        mSql.MoveFirst
        mSql.Find "tran_type = '" & vVar_24 & "'"
        If mSql.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBill", "Proc_01701d80", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_1702eb0()
    Dim rs_24 As ADODB.Recordset
    Dim vVar_a8 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    MsgBox "Display JV As OP. " & gDefaultTranType & " BILL ?", 36, "OP JV Maintenance"
    If MsgBox "Display JV As OP. " & gDefaultTranType & " BILL ?", 36, "OP JV Maintenance" <> 6 Then
        mField_66 = 65535
    Else
    End If
    mField_60 = "select * from control "
    Call OpenRecordsetCon(mField_54, "select * from control ", mRs)
    mField_60 = "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mRsCheck, "Select * from accmst " & "where acc_type In ('" & _
        IIf(0, "02','52", "01','51") & " " & "  and grp_flag <> 'Y' " & "order by name", mRs)
    txt_op_flag.ReportFileName = "acc_code"
    mField_60 = "Select * from agentmst order by name"
    Call OpenRecordsetCon(mField_58, "Select * from agentmst order by name", mRs)
    CrystalReport1.Value = vVar_a8
    CrystalReport1.ReportFileName = "AgentCode"
    mField_60 = "select * from opbill order by bt,vchdate,tran_type,vchno"
    Call OpenRecordsetCon(mField_44, "select * from opbill order by bt,vchdate,tran_type,vchno", mRs)
    If 65535 <> 0 Then
        mField_60 = "select * from opbill " & "where bt = 'JV' " & "order by acc_code,tran_type,vchno"
    Else
        mField_60 = CrystalReport1 & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "order by acc_code,tran_type,vchno"
    End If
    Call OpenRecordsetCon(mField_44, CrystalReport1 & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by acc_code,tran_type,vchno", mRs)
    If 65535 <> 0 Then
        mField_60 = "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"
    Else
        mField_60 = ctl_36c & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open ctl_36c & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,name", mRs, adOpenDynamic, adLockOptimistic
    ctl_364.ReportFileName = 0x4f783c
    ctl_354.ReportFileName = "tran_type"
    ctl_358.ReportFileName = "Acc_code"
    If Not (mField_44.RecordCount) Then
        mField_44.MoveLast
    End If
    Call Proc_00705630()
    mField_64 = 65535
End Sub

Private Sub Proc_01704220()
    Dim sVar_14 As String
    If "" = Trim(cbo_uid) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_68 = "Edit"
        Call Proc_00705630()
    End If
End Sub

Private Sub Proc_01704570()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBill", "Proc_01704570", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1704a40()
    Dim sVar_14 As String
    Dim vVar_48 As Variant
    Dim vVar_f8 As Variant
    sVar_14 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    If mSql < 0 Then
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    If "N" <> 0 Then
        CrystalReport1.Value = vVar_48
    Else
        CrystalReport1.Value = vVar_f8
    End If
    If mField_66 <> 0 Then
        mField_60 = "select * from opbill " & "where bt = 'JV' " & "  and acc_code = '" & txt_op_flag.Value & _
            "' " & "order by vchno"
    Else
        mField_60 = "select * from opbill " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno"
    End If
    Call OpenRecordsetCon(mField_48, "select * from opbill " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno", mRs)
    Call Proc_00707b50()
End Sub

Private Sub Proc_01706b30()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_68 = 0x4f52a8
    Call Proc_00705630()
End Sub

Private Sub Proc_01706ce0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_68 = "INQ."
    Call Proc_00705630()
    mField_64 = ctl_750
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub Proc_01706f30()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_44.RecordCount > 0 Then
        mField_44.MoveFirst
    End If
    mField_44.Find "tran_type = '" & vVar_24 & "'"
    mField_44.Find "vchno = '" & vVar_24 & "'"
    If Not mField_44.EOF Then
        mField_64 = 65535
    End If
    If mField_44.RecordCount <> 0x8004d00e Then
    Else
        MsgBox CStr(mField_44.RecordCount) & " :- " & "vchno = '" & vVar_24, 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBill", "Proc_01706f30", Err.Number, Err.Description)
End Sub

Private Sub Proc_01707f60()
    If Not ("" = Trim(cbo_uid)) Then
        cbo_uid.Text = UCase(cbo_uid)
        If "" <> Left(cbo_uid, 2) Then
            cbo_uid.Text = Trim(Left(cbo_uid, 7))
            cbo_uid.Text = (cbo_uid + cbo_uid.Text)
        Else
            If Len(cbo_uid.Text) <> 10 Then
                cbo_uid.Text = Trim(Mid(cbo_uid, 3, 7))
                cbo_uid.Text = (cbo_uid + cbo_uid.Text)
                cbo_uid.Text = Left(cbo_uid, 8)
            End If
        End If
        mField_44.Find "tran_type = '" & cbo_uid!tran_type & "'"
        mField_44.Find "vchno = '" & cbo_uid.Text & "'"
        If Not mField_44.EOF Then
            MsgBox "Voucher No. Already Exist", 64, "message"
        End If
    End If
End Sub

Private Sub AddRecord_1708b50()
    Dim sVar_18 As String
    Dim sVar_28 As String
    Dim vVar_34 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_uid) Then
                MsgBox "Voucher No. Required", 64, "Message"
                cbo_uid.AddItem 0
                Do
                    Do
                        If "" = Trim(txt_op_flag.Value) Then
                            MsgBox "Party Name Required", 64, "Message"
                        Else
                            MsgBox "Amount Required", 64, "Message"
                        End If
                    Loop
                Loop
                mSql.MoveFirst
                MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
                If mField_68 = 0x4f52a8 Then
                    mField_44.Find "tran_type = '" & ctl_364!tran_type & "'"
                    mField_44.Find "vchno = '" & vVar_34.Text & "'"
                    If Not mField_44.EOF Then
                        MsgBox "Voucher No Already Exist" & ctl_364!tran_type & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                    mField_54!no_1 = Val(vVar_34.Text)
                    mField_54.Update
                    mField_44.AddNew
                End If
                sVar_28 = "11100111111"
                Call Proc_00706fc0()
                sVar_18 = mField_68
                mField_68 = "INQ."
                mRs.CommitTrans
                Call Proc_00705630()
                Call Proc_0070dd40(ctl_364, 0)
            End If
        End If
    End If
End Sub

Private Sub AddRecord_1709b10()
    Dim vVar_12c As Variant
    Dim vVar_cc As Variant
    If mField_66 <> 0 Then
        mField_44!bt = "JV"
    Else
        mField_44!bt = IIf(0, "PU", "SL")
    End If
    mField_44!id_no = cbo_id_no.Text
    mField_44!uid = mField_6c
    mField_44!VchNo = cbo_uid.Text
    mField_44!vchdate = ctl_324.Text
    mField_44!refno = cbo_330.Text
    mField_44!refdate = ctl_320.Text
    mField_44!amount = Val(cbo_32c.Text)
    mField_44!acc_code = txt_op_flag.Value
    If CrystalReport1.Value <> "" Then
        mField_44!agentcode = CrystalReport1.Value
    End If
    mField_44!Naration = cbo_334.Text
    mField_44!tran_type = mSql!tran_type
    mField_44.Update
    If mField_66 <> 0 Then
        mField_60 = "select * from billhist " & "where bt = 'JV' " & "  and vchno = '" & cbo_uid.Text & "'"
    Else
        mField_60 = vVar_12c & vVar_cc
    End If
    Call OpenRecordsetCon(mField_4c, vVar_12c & vVar_cc, mRs)
    If Not (mField_4c.RecordCount) Then
        mField_4c.AddNew
    End If
    If mField_66 <> 0 Then
        mField_4c!bt = "JV"
    Else
        mField_4c!bt = IIf(0, "PU", "SL")
    End If
    mField_4c!id_no = cbo_id_no.Text
    mField_4c!VchNo = cbo_uid.Text
    mField_4c!uid = mField_6c
    mField_4c!vchdate = ctl_324.Text
    mField_4c!refno = cbo_330.Text
    mField_4c!refdate = ctl_320.Text
    mField_4c!tran_amt = Val(cbo_32c.Text)
    mField_4c!acc_code = txt_op_flag.Value
    mField_4c!tran_type = mSql!tran_type
    mField_4c!op_flag = "Y"
    mField_4c.Update
End Sub

Private Sub Proc_0170b730()
    mField_48.Find "tran_type = '" & ctl_35c.Reset & "'"
    mField_48.Find "vchno = '" & cbo_uid.Text & "'"
End Sub

Private Sub Proc_0170d020()
    mField_68 = "INQ."
    mField_44.MoveFirst
End Sub

Private Sub Proc_0170d630()
    mField_68 = "INQ."
    mField_44.MoveLast
End Sub

Private Sub DeleteRecord_170da30()
    Dim vVar_130 As Variant
    Dim vVar_60 As Variant
    Dim vVar_d0 As Variant
    If Me = 0 Then
        MsgBox "Do You Want To Delete Current Record " & cbo_uid & vVar_60 & "Voucher No. :  " & _
            mField_44!VchNo, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & cbo_uid & vVar_60 & "Voucher No. :  " & mField_44!VchNo, 36, "Confirmation" = 7 Then
            mRs.BeginTrans
            mField_44.Delete
            If mField_66 <> 0 Then
                mField_60 = "select * from billhist " & "where bt = 'JV' " & "  and vchno = '" & cbo_uid.Text & "'"
            Else
                mField_60 = vVar_130 & vVar_d0
            End If
            Call OpenRecordsetCon(mField_4c, vVar_130 & vVar_d0, mRs)
        End If
    End If
End Sub
