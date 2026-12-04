VERSION 5.00
Begin VB.Form frmOpBank
   Caption         =   "frmOpBank"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_bankdate
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_VchNo
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.TextBox txt_op_dbcr
   End
   Begin VB.TextBox txt_op_bal
   End
   Begin VB.TextBox txt_33c
   End
End
Attribute VB_Name = "frmOpBank"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOpBank (Forms/Transactions_Banking_JV_Cash/frmOpBank.frm)
' SQL/ADO Procs : 22 (Total Procedures in Binary: 42)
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
Private mField_60 As Variant
Private mField_62 As Variant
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

Private Sub PrintReport_823000(ByRef pArg1 As Variant)
    If pArg1 = 122 Then
        If mField_62 = 0 Then
            mField_5c = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
            mField_62 = 65535
        Else
            mField_5c = "Select * from accmst " & "where acc_type in ('" & IIf(0, "01','51", "02','52") & _
                " " & "  and grp_flag <> 'Y' " & "order by name"
        End If
        Call OpenRecordsetCon(mRsCheck, "Select * from accmst " & "where acc_type in ('" & _
            IIf(0, "01','51", "02','52") & " " & "  and grp_flag <> 'Y' " & "order by name", mRs)
        ctl_35c.ReportFileName = "acc_code"
    End If
End Sub

Private Sub QueryData_823460()
    If Not ("" = Trim(ctl_35c.Value)) Then
        mField_5c = "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
            "  and acc_code = '" & ctl_364.Value & "' " & "  and acc_code2 = '" & ctl_35c.Value & "' " & _
            "order by vchno"
        Call OpenRecordsetCon(mField_4c, "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & _
            "' " & "  and acc_code = '" & ctl_364.Value & "' " & "  and acc_code2 = '" & ctl_35c.Value & _
            "' " & "order by vchno", mRs)
        If mField_64 = "Edit" Then
            txt_330.Text = Format(Val(txt_330.Text), "#######0.00")
        End If
    End If
End Sub

Private Sub Proc_00823b10()
    If Not ("" = Trim(ctl_35c.Value)) Then
        txt_op_bal.Text = "0.00"
        mRsCheck.MoveFirst
        txt_op_bal.Text = Format(ctl_35c!op_bal, "######0.00")
        If txt_op_bal <> 0 Then
            txt_op_dbcr.Text = mRsCheck!op_dbcr
        Else
            txt_op_dbcr.Text = ""
        End If
    End If
End Sub

Private Sub Proc_008241c0()
    mField_44.MoveFirst
    MsgBox "Bank Name Not Found In Master", 64, "Message"
End Sub

Private Sub Proc_008246a0()
    If mSql.RecordCount > 0 Then
        mSql.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    mSql.Find "name = '" & ctl_360.Value & "'"
    If mSql.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
End Sub

Private Sub Proc_00824b40()
    mField_48.Find "tran_type = '" & 0!tran_type & "'"
    mField_48.Find "vchno = '" & ctl_368.Value & "'"
    If mField_48.EOF = -1 Then
        MsgBox "Voucher Not Found", 64, "Message"
    Else
    End If
    Call Proc_0070dd40(ctl_340, 0)
End Sub

Private Sub QueryData_8250a0()
    mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
        "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If ctl_348.Value <> "" Then
        mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
            "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' "
    End If
    If ctl_34c.Value <> "" Then
        mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
            "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' "
    End If
    If cbo_30c.Text <> "" Then
        mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
            "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
            "  and trim(vchno) = '" & cbo_30c.Text & "' "
    End If
    If cbo_304.Text <> "" Then
        mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
            "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
            "  and trim(vchno) = '" & cbo_30c.Text & "' " & "  and trim(chqno) = '" & cbo_304.Text & "' "
    End If
    mField_5c = "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
        "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
        "  and trim(vchno) = '" & cbo_30c.Text & "' " & "  and trim(chqno) = '" & cbo_304.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,chqno"
    Call OpenRecordset(mField_58, "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & _
        "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & _
        "  and trim(vchno) = '" & cbo_30c.Text & "' " & "  and trim(chqno) = '" & cbo_304.Text & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno,chqno")
End Sub

Private Sub Proc_00826770()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_58.RecordCount > 0 Then
        mSql.MoveFirst
        mSql.Find "tran_type = '" & vVar_24 & "'"
        If mSql.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBank", "Proc_00826770", Err.Number, Err.Description)
End Sub

Private Sub Proc_00827310(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If pArg2 = 4 Then
        Call Proc_007074d0()
        If pArg1 <> -180 Then
        Else
            Call Proc_007074d0()
            If pArg1 <> 0 Then
            Else
                Call Proc_007074d0()
                If pArg1 <> 0 Then
                Else
                    Call Proc_007074d0()
                    If pArg1 <> 0 Then
                    Else
                        Call Proc_007074d0()
                        If pArg1 <> 0 Then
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

Private Sub PrintReport_8279b0()
    Dim rs_24 As ADODB.Recordset
    Call Proc_00703b80()
    Call OpenConnection()
    If gVar_18931cc = 0 Then
        mField_5c = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Else
        mField_5c = "Select * from accmst " & "where acc_type in ('" & IIf(0, "01','51", "02','52") & " " & _
            "  and grp_flag <> 'Y' " & "order by name"
    End If
    Call OpenRecordsetCon(mRsCheck, "Select * from accmst " & "where acc_type in ('" & _
        IIf(0, "01','51", "02','52") & " " & "  and grp_flag <> 'Y' " & "order by name", mRs)
    ctl_35c.ReportFileName = "acc_code"
    mField_5c = "Select * from accmst " & "where acc_type = '03' " & "order by name"
    Call OpenRecordsetCon(mField_44, "Select * from accmst " & "where acc_type = '03' " & "order by name", mRs)
    ctl_364.ReportFileName = "acc_code"
    mField_5c = "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "order by bt,tran_type,vchno"
    Call OpenRecordsetCon(mField_48, "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "order by bt,tran_type,vchno", mRs)
    mField_5c = "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "order by bt,name", mRs, adOpenDynamic, adLockOptimistic
    ctl_360.ReportFileName = 0x4f783c
    If Not (mField_48.RecordCount) Then
        mField_48.MoveLast
    End If
    Call Proc_00705630()
    mField_60 = 65535
End Sub

Private Sub Proc_008289c0()
    Dim sVar_14 As String
    If "" = Trim(cbo_VchNo) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_64 = "Edit"
        Call Proc_00705630()
    End If
End Sub

Private Sub Proc_00828d10()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBank", "Proc_00828d10", Err.Number, Err.Description)
End Sub

Private Sub QueryData_8291e0()
    Dim sVar_14 As String
    sVar_14 = "10000000001"
    Call Proc_00706fc0()
    mField_5c = "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and acc_code = '" & _
        ctl_35c.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(mField_4c, "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "  and acc_code = '" & ctl_35c.Value & "' " & "order by vchno", mRs)
    Call Proc_00707b50()
End Sub

Private Sub Proc_0082ae10()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_64 = 0x4f52a8
    Call Proc_00705630()
End Sub

Private Sub Proc_0082afc0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_64 = "INQ."
    Call Proc_00705630()
    mField_60 = ctl_75c
    Call Proc_0070dd40(ctl_340, 0)
End Sub

Private Sub Proc_0082b210()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_48.RecordCount > 0 Then
        mField_48.MoveFirst
    End If
    mField_48.Find "vchno = '" & vVar_24 & "'"
    If Not mField_48.EOF Then
        mField_60 = 65535
    End If
    If mField_48.RecordCount <> 0x8004d00e Then
    Else
        MsgBox CStr(mField_48.RecordCount) & " :- " & "vchno = '" & vVar_24, 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmOpBank", "Proc_0082b210", Err.Number, Err.Description)
End Sub

Private Sub Proc_0082c1b0()
    If Not ("" = Trim(cbo_VchNo)) Then
        cbo_VchNo.Text = UCase(cbo_VchNo)
        If mField_64 = 0x4f52a8 Then
            cbo_VchNo.Text = Trim(cbo_VchNo)
        End If
        If "" <> Left(cbo_VchNo, 2) Then
            cbo_VchNo.Text = Left(cbo_VchNo, 8)
        End If
        If mField_64 = 0x4f52a8 Then
            cbo_VchNo.Text = Trim(cbo_VchNo)
            cbo_VchNo.Text = cbo_VchNo & Trim(cbo_VchNo)
        End If
        mField_48.Find "vchno = '" & cbo_VchNo.Text & "'"
        If Not mField_48.EOF Then
            MsgBox "Voucher No. Already Exist", 64, "message"
        End If
    End If
End Sub

Private Sub AddRecord_82c960()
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
                        If "" = Trim(ctl_35c.Value) Then
                            MsgBox "Party Name Required", 64, "Message"
                        Else
                            MsgBox "Amount Required", 64, "Message"
                        End If
                    Loop
                Loop
                If mField_64 = 0x4f52a8 Then
                    If Not (mField_48.RecordCount) Then
                        mField_48.MoveFirst
                        mField_48.Find "vchno = '" & cbo_VchNo.Text & "'"
                        MsgBox "Voucher No Already Exist" & "Amount Required" & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                    mRs.BeginTrans
                    mField_48.AddNew
                End If
                If mField_64 = "Edit" Then
                    mRs.BeginTrans
                End If
                sVar_28 = "11100111111"
                Call Proc_00706fc0()
                sVar_18 = mField_64
                mField_64 = "INQ."
                mRs.CommitTrans
                Call Proc_00705630()
                Call Proc_0070dd40(ctl_340, 0)
            End If
        End If
    End If
End Sub

Private Sub SaveRecord_82d430()
    mField_48!bt = IIf(0, "RE", "PA")
    mField_48!uid = mField_68
    mField_48!VchNo = cbo_VchNo.Text
    mField_48!vchdate = ctl_358.Text
    mField_48!ChqNo = cbo_328.Text
    mField_48!ChqDate = ctl_354.Text
    mField_48!tran_amt = Val(cbo_320.Text)
    mField_48!acc_code = ctl_364.Value
    mField_48!acc_code2 = ctl_35c.Value
    mField_48!tran_type = mSql!tran_type
    mField_48!dbcr = IIf(0, "D", "C")
    If "" <> Trim(cbo_bankdate) Then
        Call Proc_00706420()
        mField_48!bankdate = 9
    End If
    mField_48.Update
End Sub

Private Sub Proc_0082f310()
    mField_64 = "INQ."
    mField_48.MoveFirst
    mField_64 = "INQ."
    mField_48.MoveLast
End Sub

Private Sub Proc_0082f720()
    Dim vVar_4c As Variant
    If Not ("" = Trim(cbo_VchNo)) Then
        MsgBox "Do You Want To Delete Current Record " & cbo_VchNo & vVar_4c & "Voucher No. :  " & _
            mField_48!VchNo, 36, "Confirmation"
    End If
End Sub
