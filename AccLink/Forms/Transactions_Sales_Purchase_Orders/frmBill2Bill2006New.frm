VERSION 5.00
Begin VB.Form frmBill2Bill2006New
   Caption         =   "frmBill2Bill2006New"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.CommandButton cmd_32c
   End
   Begin VB.CommandButton cmd_330
   End
   Begin MSComCtl2.DTPicker dtp_334
   End
   Begin VB.ComboBox cbo_338
   End
   Begin VB.ComboBox cbo_348
   End
   Begin VB.Label lbl_34c
   End
   Begin VB.Label lbl_354
   End
   Begin VB.TextBox txt_358
   End
   Begin VB.TextBox txt_35c
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_368
   End
   Begin MSComctlLib.ProgressBar prg_370
   End
   Begin VB.ComboBox cbo_380
   End
End
Attribute VB_Name = "frmBill2Bill2006New"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBill2Bill2006New (Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm)
' SQL/ADO Procs : 17 (Total Procedures in Binary: 36)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_108 As Variant
Private mField_10c As Variant
Private mField_110 As Variant
Private mField_114 As Variant
Private mField_118 As Variant
Private mField_1a4 As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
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
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_ca As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e6 As Variant
Private mField_e8 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f4 As Variant
Private mField_f6 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Public Sub Bill2Bill_Click()
    Dim sVar_30 As String
    gCon.BeginTrans
    txt_358.Text = cbo_368.Text
    txt_358.Text = Format(Val(cbo_368.Text), "#######0.00")
    sVar_30 = "Bill2Bill_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0152b090()
    gCon.RollbackTrans
End Sub

Public Sub cmdDisc_Click()
    Dim sSqlQuery As String
    Dim sVar_38 As String
    MsgBox "Discount Entry Pending", 64, "Message"
    MsgBox "Whole Bill Adjusted", 64, "Message"
    Me = ctl_3a0.Value & "' " & "order by vchno"
    Me = ctl_39c.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(ctl_39c.Value & "' " & "order by vchno", ctl_39c.Value & "' " & "order by vchno", gCon)
    If mField_74.RecordCount > 0 Then
        mField_e6 = 1
        If ctl_39c.Value <> ctl_39c Then
            MsgBox "JV Already Present You Cannot Create Auto", 0
        End If
    End If
    mField_94.Requery
    Me = Trim(Format((ctl_39c + 1), "#########0"))
    Me = Trim(Trim(Format((ctl_39c + 1), "#########0")))
    If Len(mField_bc) <= 9 Then
        Me = Trim(Trim(Format((ctl_39c + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((ctl_39c + 1), "#########0"))))
    End If
    mField_94!no_1 = 528
    mField_94.Update
    mField_94.Requery
    Me = ctl_39c
    ctl_394.WindowTitle = 1
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_bc & "' " & "  and id_no = '" & ctl_39c & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_bc & "' " & "  and id_no = '" & ctl_39c & "' ", "select * from inf " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "' " & _
        "  and id_no = '" & ctl_39c & "' ", gCon)
    If mField_78.RecordCount > 0 Then
        mField_78.Delete
    End If
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_bc & "'  and id_no = '" & ctl_39c & "' "
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_bc & "'  and id_no = '" & ctl_39c & "' ", "select * from eff " & _
        "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "'  and id_no = '" & _
        ctl_39c & "' ", gCon)
    Do
        If ctl_38c.Value <> ctl_39c Then
            mField_84.MoveFirst
            mField_84.Find "acc_code = '" & ctl_39c & "'"
            ctl_394.WindowTitle = "acc_code = '" & ctl_39c
            If 0 = ctl_39c Then
                ctl_394.Value = "- Less"
            Else
                ctl_394.Value = "+ Add"
            End If
            ctl_394.Value = CStr(Me)
            ctl_394.Value = ctl_39c
        End If
        mField_84.Requery
        mField_88.Requery
        mField_88.MoveFirst
        mField_88.Find "acc_code = '" & ctl_39c & "'"
        Me = ctl_39c
        Do
            mField_8c.MoveFirst
            mField_8c.Find "compon_code = '" & mField_d8 & "'"
            mField_88.MoveFirst
            mField_88.Find "acc_code = '" & ctl_39c & "'"
            If "C" = ctl_39c Then
                mField_88!db_amt = 1288
            Else
                mField_88!cr_amt = 1352
            End If
            Call Proc_00707580()
            mField_88!cl_bal = 1440
            Call Proc_00707660()
            mField_88!cl_dbcr = 1484
            If 0 < ctl_39c Then
                mField_88!cl_bal = 1548
            End If
            mField_88.Update
            Me = ctl_39c
            If "A000000000" = ctl_39c Then
                mField_d4 = 1
            Else
            End If
            mField_d4 = 1
        Loop
        mField_7c.Delete
        mField_7c.MoveNext
    Loop
    Me = "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_bc & "' "
    Call OpenRecordsetCon("select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_bc & "' ", "select * from inf " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "' ", gCon)
    Me = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & _
        mField_bc & "'"
    Call OpenRecordsetCon("select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
        "  and vchno = '" & mField_bc & "'", "select * from eff " & "where bt = 'JV' " & _
        "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "'", gCon)
    If mField_80.RecordCount > 0 Then
        mField_80.MoveFirst
    End If
    Do
        ctl_394.WindowTitle = ctl_394.WindowTitle
        ctl_394.Value = "- Less"
        ctl_394.Value = CStr(ctl_394.WindowTitle)
        ctl_394.Value = ctl_394
        ctl_394.Value = CStr(0)
        ctl_394.Value = ctl_394
        ctl_394.Value = "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & _
            "  and vchno = '" & mField_bc & "'"
        ctl_394.Value = ctl_3a0.Value
        mField_80.MoveNext
    Loop
    sVar_38 = "cmdDisc_Click"
    sSqlQuery = "select * from jvxref "
    sSqlQuery = "where bt1 = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_1533ee0()
    Dim rs_40 As ADODB.Recordset
    Dim sSqlQuery As String
    If ctl_388.Value <> "" Then
        MsgBox "Please Select Party", 64, "Message"
    End If
    mField_98 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & _
        "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.bt = d.bt " & "  and a.id_no = d.id_no "
    If ctl_384.Value <> "" Then
        mField_98 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & ctl_384.Value & _
            "' "
    End If
    If ctl_388.Value <> "" Then
        mField_98 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & ctl_384.Value & _
            "' " & "  and d.acc_code = '" & ctl_388.Value & "' "
    End If
    If cbo_304.Text <> "" Then
        mField_98 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & ctl_384.Value & _
            "' " & "  and d.acc_code = '" & ctl_388.Value & "' " & "  and trim(a.vchno) = '" & cbo_304.Text & _
            "' "
    End If
    If cbo_30c.Text <> "" Then
        mField_98 = "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & _
            "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & ctl_384.Value & _
            "' " & "  and d.acc_code = '" & ctl_388.Value & "' " & "  and trim(a.vchno) = '" & cbo_304.Text & _
            "' " & "  and trim(a.refno) = '" & cbo_30c.Text & "' "
    End If
    mField_98 = "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, EFF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT,eff.acc_code " & _
        "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & _
        "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & _
        "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT) " & _
        "             AND (EFF.line_no = EFFLine.line_no)) " & _
        "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & _
        "                        ON (INF.ID_NO = EFF.ID_NO) " & _
        "                       AND (INF.BT = EFF.BT) "
    mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & "  and accmst.acc_type = '02' "
    mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & "  and accmst.acc_type = '02' " & _
        "  and inf.tran_type <> '00' "
    If ctl_384.Value <> "" Then
        mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
            "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
            ctl_384.Value & "' "
    End If
    If ctl_388.Value <> "" Then
        mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
            "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
            ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' "
    End If
    If cbo_304.Text <> "" Then
        mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
            "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
            ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' " & _
            "  and trim(inf.vchno) = '" & cbo_304.Text & "' "
    End If
    If cbo_30c.Text <> "" Then
        mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
            "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
            ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' " & _
            "  and trim(inf.vchno) = '" & cbo_304.Text & "' " & "  and trim(inf.refno) = '" & cbo_30c.Text & _
            "' "
    End If
    If cbo_314.Text <> "" Then
        mField_98 = "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
            "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
            ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' " & _
            "  and trim(inf.vchno) = '" & cbo_304.Text & "' " & "  and trim(inf.refno) = '" & cbo_30c.Text & _
            "' " & "  and trim(effline.chqno) = '" & cbo_314.Text & "' "
    End If
    Call OpenRecordset(mRs, "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & _
        "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & _
        ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' " & "  and trim(inf.vchno) = '" & _
        cbo_304.Text & "' " & "  and trim(inf.refno) = '" & cbo_30c.Text & "' " & _
        "  and trim(effline.chqno) = '" & cbo_314.Text & "' ")
    mField_98 = "select * from oppayhist " & "where  " & "      (bt = '" & IIf(0, "PA", "RE") & _
        "' or bt = 'JV' " & "       or bt = '" & IIf(0, "CN", "DN") & "')" & "  and acc_code = '" & _
        ctl_388.Value & "' " & "order by vchno"
    Call OpenRecordset(mField_60, "select * from oppayhist " & "where  " & "      (bt = '" & _
        IIf(0, "PA", "RE") & "' or bt = 'JV' " & "       or bt = '" & IIf(0, "CN", "DN") & "')" & _
        "  and acc_code = '" & ctl_388.Value & "' " & "order by vchno")
    Call OpenRecordset(mField_64, "select * from oppayhist " & "where  " & "      (bt = '" & _
        IIf(0, "PA", "RE") & "' or bt = 'JV' " & "       or bt = '" & IIf(0, "CN", "DN") & "')" & _
        "  and acc_code = '" & ctl_388.Value & "' " & "order by vchno")
    cbo_380.WindowTitle = 1
    cbo_380.Value = "Tran Type"
    cbo_380.Value = "Book Name"
    cbo_380.Value = "ID_NO"
    cbo_380.Value = "Vch No"
    cbo_380.Value = "Vch Date"
    cbo_380.Value = "Ref No"
    cbo_380.Value = "Ref Date"
    cbo_380.Value = "Party Name"
    cbo_380.Value = "Bill Amt"
    cbo_380.Value = "Receipt Amt."
    cbo_380.Value = "Chq No"
    cbo_380.Value = "Chq Date"
    cbo_380.Value = 0x4f783c
    cbo_380.Value = "Acc Code"
    cbo_380.Value = "Adj.Amt"
    cbo_380.Value = "Op.Flag"
    cbo_380.Value = 0
    cbo_380.Value = 1200
    cbo_380.Value = 0
    cbo_380.Value = 1000
    cbo_380.Value = 2000
    cbo_380.Value = 900
    cbo_380.Value = 1000
    cbo_380.Value = 400
    cbo_380.Value = 0
    cbo_380.Value = 900
    cbo_380.Value = 300
    If Not (mField_64.RecordCount) Then
        mField_64.MoveFirst
        Do
            Do
                mField_98 = "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & _
                    mField_64!bt & "' " & "  and our_vchno = '" & mField_64!VchNo & "' " & _
                    "  and our_tran_type = '" & mField_64!tran_type & "' " & "  and acc_code = '" & _
                    mField_64!acc_code & "' "
                Set rs_40 = New ADODB.Recordset
                rs_40.Open "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & _
                    mField_64!bt & "' " & "  and our_vchno = '" & mField_64!VchNo & "' " & _
                    "  and our_tran_type = '" & mField_64!tran_type & "' " & "  and acc_code = '" & _
                    mField_64!acc_code & "' ", gCon, adOpenDynamic, adLockOptimistic
                cbo_380.WindowTitle = cbo_380.WindowTitle
                cbo_380.Value = mField_64!tran_type
                mField_4c.Filter = ""
                If Not (mField_64.RecordCount) Then
                    cbo_380.Value = mField_64!ShortName
                End If
                cbo_380.Value = mField_64!id_no
                cbo_380.Value = mField_64!VchNo
                cbo_380.Value = mField_64!vchdate
                cbo_380.Value = mField_64!refno
                cbo_380.Value = mField_64!refdate
                mField_44.MoveFirst
                mField_44.Find "acc_code = '" & mField_64!acc_code & "'"
                If Not mField_44.EOF Then
                    cbo_380.Value = mField_44!Name
                Else
                End If
                cbo_380.Value = mField_64!total_amt
                cbo_380.Value = ""
                cbo_380.Value = mField_64!bt
                cbo_380.Value = mField_64!acc_code
                cbo_380.Value = CStr(Val(rs_40!adj_amt))
                cbo_380.Value = "Y"
            Loop
        Loop
        Do
            mField_98 = "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & _
                mRs!bt & "' " & "  and our_vchno = '" & mRs!VchNo & "' " & "  and our_tran_type = '" & _
                mRs!tran_type & "' " & "  and acc_code = '" & mRs!acc_code & "' "
            Set rs_40 = New ADODB.Recordset
            rs_40.Open "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & _
                mRs!bt & "' " & "  and our_vchno = '" & mRs!VchNo & "' " & "  and our_tran_type = '" & _
                mRs!tran_type & "' " & "  and acc_code = '" & mRs!acc_code & _
                "' ", gCon, adOpenDynamic, adLockOptimistic
            cbo_380.WindowTitle = cbo_380.WindowTitle
            cbo_380.Value = mRs!tran_type
            cbo_380.Value = mRs.Fields(1)
            cbo_380.Value = mRs!id_no
            cbo_380.Value = mRs!VchNo
            cbo_380.Value = mRs!vchdate
            cbo_380.Value = mRs!refno
            cbo_380.Value = mRs!refdate
            cbo_380.Value = mRs.Fields(7)
            cbo_380.Value = mRs!tran_amt
            cbo_380.Value = mRs!ChqNo
            cbo_380.Value = mRs!ChqDate
            cbo_380.Value = mRs!bt
            cbo_380.Value = mRs!acc_code
            cbo_380.Value = CStr(Val(rs_40!adj_amt))
            mRs.MoveNext
        Loop
    End If
    sSqlQuery = "WHERE eff.dbcr = 'C' "
End Sub

Private Sub AddRecord_153b300()
    Dim rs_54 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_128 As Variant
    If cmd_330 <> 0 Then
        MsgBox "Discount Entry Pending", 64, "Message"
    End If
    MsgBox "Adjusted Amount Is Less Then " & mField_9c & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Less Adjustment"
    MsgBox "Adjusted Amount Is More Then " & mField_9c & "Discount Entry Pending" & _
        "Do You Want To Return ?", 20, "Confirmation For Excess Adjustment"
    mField_98 = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & _
        "  and acc_code = '" & mField_ec & "' " & "order by vchno"
    mField_98 = "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & _
        "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_54 = New ADODB.Recordset
    mField_98 = "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & _
        "where bt <> 'DN' " & "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & _
        mField_ec & "' " & "order by vchno"
    Set rs_54 = New ADODB.Recordset
    mField_98 = "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_ec & "' " & "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        mField_98 = "vchno = '" & "RE" & "'"
    Loop
    mField_98 = "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & _
        "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & "select * from payhist " & _
        "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & _
        "' " & "  and Acc_code = '" & mField_ec & "' " & "order by vchno"
    Set rs_54 = New ADODB.Recordset
    Do
        mField_98 = "vchno = '" & "RE" & "'"
    Loop
    Do
        If -1 <> 0 Then
        Else
            ctl_3a4.WindowTitle = ctl_3a4.WindowTitle
        End If
        ctl_3a4.Value = mRsTemp!acc_code
        ctl_3a4.Value = ctl_39c.Value
        mField_98 = "update inf " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        gCon.Execute "update inf " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        mField_98 = "update eff " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "' " & "  and acc_code = '" & ctl_39c.Value & "'"
        gCon.Execute "update eff " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "' " & "  and acc_code = '" & ctl_39c.Value & "'"
        mField_98 = "update eff " & "set acc_code2 = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "' " & "  and acc_code2 = '" & ctl_39c.Value & "'"
        gCon.Execute "update eff " & "set acc_code2 = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "' " & "  and acc_code2 = '" & ctl_39c.Value & "'"
        mField_98 = "update pth " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        gCon.Execute "update pth " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        mField_98 = "update billhist " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        gCon.Execute "update billhist " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & _
            ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & _
            ctl_39c.Value & "'"
        If Not (rs_54.RecordCount) Then
            rs_54.MoveFirst
        End If
        rs_54.Find "vchno = '" & ctl_39c.Value & "'"
        If rs_54.EOF Then
            rs_54.AddNew
        End If
        rs_54!bt = mField_fc
        rs_54!bt = ctl_39c.Value
        rs_54!id_no = mField_a8
        rs_54!VchNo = ctl_39c.Value
        rs_54!vchdate = ctl_39c.Value
        rs_54!refno = ctl_39c.Value
        If IsNull(ctl_39c.Value) Then
            rs_54!refdate = ctl_39c.Value
        End If
        rs_54!uid = ctl_39c.Value
        rs_54!our_uid = mField_ac
        rs_54!our_vchno = cbo_364.Text
        rs_54!our_vchdate = ctl_374.Text
        rs_54!our_tran_type = mField_4c!tran_type
        rs_54!tran_type = ctl_39c.Value
        If Not (rs_54.RecordCount) Then
            mField_98 = "bt = '" & ctl_39c.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & _
                rs_54!tran_type & "'"
            mField_58.Filter = "bt = '" & ctl_39c.Value & "' and vchno = '" & rs_54!VchNo & _
                "' and tran_type = '" & rs_54!tran_type & "'"
        Else
        End If
        If Not mField_58.EOF Then
            rs_54!bill_amt = mField_58!tran_amt
        Else
            rs_54!bill_amt = Val(ctl_39c.Value)
        End If
        mField_58.Filter = ""
        rs_54!total_amt = Val(txt_358.Text)
        rs_54!adj_amt = Val(ctl_39c.Value)
        rs_54!disc_amt = Val(ctl_39c.Value)
        rs_54!excess_amt = Val(ctl_39c.Value)
        rs_54.Update
        If "PA" = rs_54!bt Then
            mField_98 = "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
            gCon.Execute "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
        End If
        If "PA" = rs_54!bt Then
            mField_98 = "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
            gCon.Execute "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
        End If
        If "RE" = rs_54!bt Then
            mField_98 = "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
            gCon.Execute "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & _
                " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "
        End If
        rs_54.AddNew
        rs_54!bt = ctl_39c.Value
        rs_54!bt = IIf(0, "RE", "PA")
        rs_54!id_no = mField_a8
        rs_54!VchNo = cbo_364.Text
        rs_54!vchdate = ctl_374.Text
        rs_54!refno = ctl_39c.Value
        If IsNull(ctl_39c.Value) Then
            rs_54!refdate = ctl_39c.Value
        End If
        rs_54!uid = mField_ac
        rs_54!our_uid = ctl_39c.Value
        rs_54!our_vchno = ctl_39c.Value
        rs_54!our_vchdate = ctl_39c.Value
        rs_54!our_tran_type = ctl_39c.Value
        rs_54!tran_type = mField_4c!tran_type
        rs_54!acc_code = mRsTemp!acc_code
        rs_54!bill_amt = Val(ctl_39c.Value)
        rs_54!total_amt = Val(txt_358.Text)
        rs_54!adj_amt = Val(ctl_39c.Value)
        rs_54!disc_amt = Val(ctl_39c.Value)
        rs_54!excess_amt = Val(ctl_39c.Value)
        rs_54.Update
    Loop
    If Not (rs_54.RecordCount) Then
        Do
            Do
                If Not mField_58.EOF Then
                    mField_98 = "vchno = '" & ctl_39c.Value & "'"
                End If
            Loop
        Loop
    End If
    sSqlQuery = "where bt <> 'CN' "
End Sub

Private Sub QueryData_15497c0()
    Dim rs_38 As ADODB.Recordset
    Me = cbo_380.Value
    Me = mField_cc
    cbo_368.Text = cbo_380.Value
    mField_4c.Filter = ""
    mField_4c.Filter = cbo_380.Value & "'"
    If mField_4c.RecordCount <= 0 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        Me = cbo_380
        Me = cbo_380.Value
        Me = "select * from inf " & "where bt = '" & cbo_380 & "' " & "  and tran_type = '" & cbo_380 & "' " & _
            "  and vchno = '" & cbo_380.Value & "'"
        Set rs_38 = New ADODB.Recordset
        mRsAux.Open mField_98, 256, adOpenDynamic, adLockOptimistic
        If mRsAux.EOF = -1 Then
            If mField_64.RecordCount > 0 Then
                Me = " bt = '" & cbo_380 & "' and tran_type = '" & cbo_380 & "' and vchno = '" & _
                    cbo_380.Value & "'"
                mField_64.Filter = ""
                mField_64.Filter = mField_98
                If mField_64.RecordCount <= 0 Then
                    MsgBox "Voucher Not Found", 64, "Message"
                Else
                End If
            Else
                MsgBox "Voucher Not Found", 64, "Message"
            End If
        Else
        End If
    End If
End Sub

Private Sub PrintReport_154bb30()
    Dim rs_24 As ADODB.Recordset
    Call Proc_00703b80()
    mField_9c = "Payment"
    mField_98 = "Select * from trantype " & "order by bt,name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_3ac.ReportFileName = 0x4f783c
    ctl_384.ReportFileName = "tran_type"
    mField_98 = "select * from accmst"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    mField_98 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_38c.ReportFileName = "Acc_code"
    ctl_388.ReportFileName = "Acc_code"
    mField_98 = "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_98 = "Select * from trantype " & "where bt = 'JV' " & "  and tran_type = '00'"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = 'JV' " & _
        "  and tran_type = '00'", gCon, adOpenDynamic, adLockOptimistic
    mField_98 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accbom " & "order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    mField_98 = "Select * from accmst " & _
        "where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))" & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & _
        "where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))" & _
        "  and grp_flag <> 'Y' " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_398.ReportFileName = "acc_code"
    ctl_390.ReportFileName = "acc_code"
    mField_98 = "select * from control where prog_name = 'JV'"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control where prog_name = 'JV'", gCon, adOpenDynamic, adLockOptimistic
End Sub

Public Sub Data_Assign()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_34 As String
    Dim vVar_44 As Variant
    Dim vVar_4c As Variant
    mField_4c.Filter = ""
    Me = "bt = '" & vVar_44 & "' and tran_type = '" & vVar_4c & "'"
    mField_4c.Filter = mField_98
    Me = vVar_44
    cbo_328.Text = ""
    Me = "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' " & _
        "  and acc_code = '" & mField_cc & "' " & "order by line_no"
    Set rs_40 = New ADODB.Recordset
    mRsCheck.Open mField_98, 148, adOpenDynamic, adLockOptimistic
    If mRsCheck.RecordCount > 1 Then
    Else
        cbo_364.Text = ""
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & "'"
        mRsTemp.MoveFirst
        mRsTemp.Find "acc_code = '" & "'"
    End If
    mField_4c.Filter = ""
    Me = "bt = '" & "' and tran_type = '" & vVar_4c & "'"
    mField_4c.Filter = mField_98
    Me = 0
    cbo_328.Text = ""
    cbo_364.Text = ""
    mField_44.MoveFirst
    mField_44.Find "acc_code = '" & "'"
    mRsTemp.MoveFirst
    mRsTemp.Find "acc_code = '" & "'"
    sVar_34 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Crea_BillList()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_40 As String
    Dim vVar_0 As Variant
    Dim vVar_2c As Variant
    Dim vVar_5c As Variant
    Dim vVar_64 As Variant
    Me = "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & cbo_364.Text & _
        "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & "' " & _
        "order by format(vchdate,'yyyymmdd'),refno"
    Set rs_54 = New ADODB.Recordset
    mField_5c.Open mField_98, vVar_0, adOpenDynamic, adLockOptimistic
    ctl_39c.WindowTitle = 1
    ctl_39c.Value = 0
    ctl_39c.Value = 800
    ctl_39c.Value = 1200
    ctl_39c.Value = 1400
    ctl_39c.Value = 1200
    ctl_39c.Value = 600
    ctl_39c.Value = "Vch.No."
    ctl_39c.Value = "Vch.Date"
    ctl_39c.Value = "Bill No"
    ctl_39c.Value = "Bill Date"
    ctl_39c.Value = "Tran.Amt"
    ctl_39c.Value = "Adj. Amt"
    ctl_39c.Value = "bt"
    ctl_39c.Value = "Tran2"
    ctl_39c.Value = "Short2"
    ctl_39c.Value = "Disc."
    ctl_39c.Value = "Ac Name"
    ctl_39c.Value = "Ac Code"
    ctl_39c.Value = "Grp Code"
    ctl_39c.Value = 0x534fe4
    ctl_39c.Value = "Excess"
    txt_35c.Text = "0.00"
    Do
        ctl_39c.WindowTitle = ctl_39c.WindowTitle
        ctl_39c.Value = mField_4c
        ctl_39c.Value = Format(mField_4c, "dd/mm/yyyy")
        ctl_39c.Value = 0
        ctl_39c.Value = Format(0, "dd/mm/yyyy")
        ctl_39c.Value = Format(0, "#######0.00")
        ctl_39c.Value = 0
        ctl_39c.Value = ""
        ctl_39c.Value = Format(0, "#####0.00")
        mSql.MoveFirst
        mSql.Find "tran_type = '" & "'"
        If Not mSql.EOF Then
            ctl_39c.Value = ""
        End If
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & "'"
        If Not mField_48.EOF Then
            ctl_39c.Value = ""
        End If
        txt_35c.Text = CStr(Val(txt_35c.Text))
        ctl_39c.Value = mField_5c
        mField_5c.MoveNext
    Loop
    txt_358.Text = Format(Val(cbo_368.Text), "#######0.00")
    ctl_3a0.WindowTitle = 1
    ctl_3a0.Value = 0
    ctl_3a0.Value = 800
    ctl_3a0.Value = 1200
    ctl_3a0.Value = 1400
    ctl_3a0.Value = 450
    ctl_3a0.Value = "Vch.No."
    ctl_3a0.Value = "Vch.Date"
    ctl_3a0.Value = "Bill No"
    ctl_3a0.Value = "Bill Date"
    ctl_3a0.Value = "Bill Amt"
    ctl_3a0.Value = "Adj. Amt"
    ctl_3a0.Value = "bt"
    ctl_3a0.Value = "Tran Type"
    ctl_3a0.Value = "Short Name"
    ctl_3a0.Value = "Bal.Amt."
    ctl_3a0.Value = "Ac Name"
    ctl_3a0.Value = "Ac Code"
    ctl_3a0.Value = "Grp Code"
    ctl_3a0.Value = 0x534fe4
    If mField_9c = "Receipt" Then
        Me = "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "
        Me = mField_98 & "  and acc_code = '" & txt_35c & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "
        Me = mField_98 & "  and acc_code = '" & txt_35c & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_60.Open mField_98, 3088, adOpenDynamic, adLockOptimistic
    Do
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & txt_35c & "'"
        ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
        ctl_3a0.Value = txt_35c
        ctl_3a0.Value = Format(txt_35c, "dd/mm/yyyy")
        ctl_3a0.Value = IIf(8, "", mField_5c)
        If IsNull(0) Then
            ctl_3a0.Value = Format(0, "dd/mm/yyyy")
        End If
        ctl_3a0.Value = Format(0, "#######0.00")
        ctl_3a0.Value = 0
        ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
        Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
        Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
            "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
        If mField_54.RecordCount > 0 Then
            ctl_3a0.Value = ""
        End If
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & "'"
        If Not mField_48.EOF Then
            ctl_3a0.Value = ""
        End If
        ctl_3a0.Value = 0
        mField_60.MoveNext
    Loop
    Me = "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' "
    If mField_9c = "Receipt" Then
        Me = mField_98 & "  and acc_code = '" & "' "
    End If
    Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    If mField_9c = "Receipt" Then
        Me = "select * from billhist " & "where tran_type <> '00' " & "  and bt <> 'CN' " & "  and bt <> 'PU' "
        Me = mField_98 & "  and acc_code = '" & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from billhist " & "where tran_type <> '00' " & "  and bt <> 'DN' " & "  and bt <> 'SL' "
        Me = mField_98 & "  and acc_code = '" & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Set rs_54 = New ADODB.Recordset
    mField_58.Open mField_98, 4324, adOpenDynamic, adLockOptimistic
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(0, "dd/mm/yyyy")
    ctl_3a0.Value = IIf("", "", 0)
    ctl_3a0.Value = Format(0, "dd/mm/yyyy")
    ctl_3a0.Value = Format(0, "#######0.00")
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3a0.Value = ""
    End If
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    If Not mField_48.EOF Then
        ctl_3a0.Value = ""
    End If
    ctl_3a0.Value = CStr(Val(""))
    mField_58.MoveNext
    Me = "select * from eff " & "where bt = '" & IIf(0, "PA", "RE") & "' "
    If mField_9c = "Receipt" Then
        Me = mField_98 & "  and acc_code = '" & "' "
    End If
    Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    Call OpenRecordset(mField_98 & "order by format(vchdate,'yyyymmdd'),vchno", mField_98 & _
        "order by format(vchdate,'yyyymmdd'),vchno")
    Me = "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & _
        "' " & "  and our_tran_type = '" & txt_35c & "' "
    Me = mField_98 & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_6c.Open mField_98, 5576, adOpenDynamic, adLockOptimistic
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(0, "dd/mm/yyyy")
    ctl_3a0.Value = Format(0, "#######0.00")
    ctl_3a0.Value = Format(vVar_2c, "#######0.00")
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3a0.Value = ""
    End If
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    If Not mField_48.EOF Then
        ctl_3a0.Value = ""
    End If
    ctl_3a0.Value = 0
    mField_68.MoveNext
    If mField_9c = "Receipt" Then
        Me = "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "
        Me = mField_98 & "  and acc_code = '" & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    Else
        Me = "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "
        Me = mField_98 & "  and acc_code = '" & "' "
        Me = mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"
    End If
    Call OpenRecordset(mField_98 & "order by format(vchdate,'yyyymmdd'),vchno", mField_98 & _
        "order by format(vchdate,'yyyymmdd'),vchno")
    Me = "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & _
        "  and tran_type = '" & txt_35c & "' "
    Me = mField_98 & "  and acc_code = '" & "' "
    Set rs_54 = New ADODB.Recordset
    mField_6c.Open mField_98, 6700, adOpenDynamic, adLockOptimistic
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(0, "dd/mm/yyyy")
    ctl_3a0.Value = Format(0, "#######0.00")
    ctl_3a0.Value = Format(vVar_2c, "#######0.00")
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3a0.Value = ""
    End If
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    If Not mField_48.EOF Then
        ctl_3a0.Value = ""
    End If
    ctl_3a0.Value = 0
    mField_68.MoveNext
    mField_f6 = 1
    mField_f8 = 1
    mField_c8 = Me
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    ctl_3a0.Value = ctl_39c.Value
    ctl_3a0.Value = CStr(Val(0))
    ctl_3a0.Value = ctl_39c.Value
    ctl_3a0.Value = CStr(Val(ctl_3a0.Value))
    ctl_3a0.Value = ctl_39c.Value
    ctl_394.WindowTitle = 1
    ctl_394.Value = "Type"
    ctl_394.Value = "Line"
    ctl_394.Value = "A/c Name"
    ctl_394.Value = "Value"
    ctl_394.Value = "A/c Code"
    ctl_394.Value = "Vch.No"
    ctl_394.Value = "BillVch.No"
    ctl_394.Value = 800
    ctl_394.Value = 0
    ctl_394.Value = 1500
    ctl_394.Value = 1200
    ctl_394.Value = 0
    sVar_40 = "Crea_BillList"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfBill_DblClick()
    Dim sVar_44 As String
    Dim vVar_24c As Variant
    MsgBox "Discount Entry Pending", 64, "Message"
    If lbl_34c <> ctl_3a0.Value Then
        MsgBox "Party Change In BILL....Continue ?", 36, "Confirmation For Party Change"
        If MsgBox "Party Change In BILL....Continue ?", 36, "Confirmation For Party Change" <> 6 Then
            If lbl_34c <> ctl_3a0.Value Then
                MsgBox "Party Group Not Match ....  Still Continue ?", 36, "Confirmation For Party Group Change"
            End If
        Else
        End If
    End If
    cbo_348.Text = Format(Val(ctl_3a0.Value), "#######0.00")
    cbo_348.Text = Format(Val(txt_358.Text), "#######0.00")
    cbo_348.AddItem vVar_24c
    sVar_44 = "msfBill_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_156eac0(ByRef pArg1 As Variant)
    Dim rs_18 As ADODB.Recordset
    If pArg1 = 2 Then
        MsgBox "Do You Want To Edit Bill : " & ctl_3a0.Value & "   ?", 36, "Confermation"
        If MsgBox "Do You Want To Edit Bill : " & ctl_3a0.Value & "   ?", 36, "Confermation" <> 6 Then
            If ctl_3a0.Value <> "PU" Then
                Me = "select id_no from inf " & "where bt = '" & ctl_3a0.Value & "' " & "  and vchno = '" & _
                    ctl_3a0.Value & "' " & "  and tran_type = '" & ctl_3a0.Value & "'"
                Call OpenRecordset(rs_18, "select id_no from inf " & "where bt = '" & ctl_3a0.Value & "' " & _
                    "  and vchno = '" & ctl_3a0.Value & "' " & "  and tran_type = '" & ctl_3a0.Value & "'")
                rs_18.Close
                Me = "select name from trantype " & "where bt = '" & ctl_3a0.Value & "' " & _
                    "  and tran_type = '" & ctl_3a0.Value & "'"
                Call OpenRecordset(rs_18, "select name from trantype " & "where bt = '" & ctl_3a0.Value & _
                    "' " & "  and tran_type = '" & ctl_3a0.Value & "'")
            End If
        End If
    End If
End Sub

Public Sub msfBillSele_DblClick()
    Dim rs_90 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_68 As String
    Dim vVar_558 As Variant
    MsgBox "Discount Entry Pending", 64, "Message"
    MsgBox "Delete Current Line   From Selection ? ", 4, "Confirmation For Delete Bill From Selection"
    Me = 39 & ctl_39c.Value & "' " & "order by vchno"
    Call OpenRecordsetCon(39 & ctl_39c.Value & "' " & "order by vchno", 39 & ctl_39c.Value & "' " & _
        "order by vchno", gCon)
    Do
        ctl_394.WindowTitle = 1
        Me = "select * from inf " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & mField_74 & _
            "' " & "  and vchno = '" & ctl_39c & "' "
        Call OpenRecordsetCon("select * from inf " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & _
            mField_74 & "' " & "  and vchno = '" & ctl_39c & "' ", "select * from inf " & "where bt = '" & _
            ctl_39c & "' " & "  and tran_type = '" & mField_74 & "' " & "  and vchno = '" & ctl_39c & _
            "' ", gCon)
        If mField_78.RecordCount > 0 Then
            mField_78.Delete
        End If
        Me = "select * from eff " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & mField_74 & _
            "' " & "  and vchno = '" & ctl_39c & "' "
        Call OpenRecordsetCon("select * from eff " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & _
            mField_74 & "' " & "  and vchno = '" & ctl_39c & "' ", "select * from eff " & "where bt = '" & _
            ctl_39c & "' " & "  and tran_type = '" & mField_74 & "' " & "  and vchno = '" & ctl_39c & _
            "' ", gCon)
        Do
            If mField_e8 <> ctl_39c Then
                mField_84.MoveFirst
                mField_84.Find "acc_code = '" & ctl_39c & "'"
                ctl_394.WindowTitle = "acc_code = '" & ctl_39c
                ctl_394.Value = CStr(Me)
                ctl_394.Value = ctl_39c
            End If
            mField_84.Requery
            mField_88.Requery
            mField_88.MoveFirst
            mField_88.Find "acc_code = '" & ctl_39c & "'"
            Me = ctl_39c
            Do
                mField_8c.MoveFirst
                mField_8c.Find "compon_code = '" & mField_d8 & "'"
                mField_88.MoveFirst
                mField_88.Find "acc_code = '" & ctl_39c & "'"
                If "C" = ctl_39c Then
                    mField_88!db_amt = 616
                Else
                    mField_88!cr_amt = 680
                End If
                Call Proc_00707580()
                mField_88!cl_bal = 768
                Call Proc_00707660()
                mField_88!cl_dbcr = 812
                If 0 < ctl_39c Then
                    mField_88!cl_bal = 876
                End If
                mField_88.Update
                Me = ctl_39c
                If "A000000000" = ctl_39c Then
                    mField_d4 = 1
                Else
                End If
                mField_d4 = 1
            Loop
            mField_7c.Delete
            mField_7c.MoveNext
        Loop
        Do
            If 0 <> ctl_394.Value Then
                ctl_394.Value = ""
            End If
        Loop
        Do
            Do
                If ctl_394.Value <> "" Then
                    Do
                        Do
                            ctl_394.Value = ctl_394.Value
                        Loop
                    Loop
                    ctl_394.WindowTitle = vVar_558
                Else
                End If
            Loop
        Loop
        mField_74.Delete
        mField_74.MoveNext
    Loop
    Do
        If 0 <> ctl_39c.Value Then
            txt_35c.Text = Format(Val(txt_35c.Text), "#######0.00")
            txt_358.Text = Format(Val(txt_358.Text), "#######0.00")
            ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
        Else
        End If
    Loop
    Me = ctl_39c.Value & "' " & "  and acc_code = '" & ctl_3a0 & "' " & "  and vchno = '" & ctl_39c.Value & _
        "' " & "  and tran_type = '" & ctl_39c.Value & "' " & "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_90 = New ADODB.Recordset
    mField_90.Open mField_98, 1872, adOpenDynamic, adLockOptimistic
    mField_90.MoveFirst
    mField_90.Find "vchno = '" & ctl_39c.Value & "'"
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    mField_c8 = ctl_3a0
    ctl_3a0.Value = ctl_3a0
    ctl_3a0.Value = Format(ctl_3a0, "dd/mm/yyyy")
    ctl_3a0.Value = IIf("", "", ctl_3a0)
    ctl_3a0.Value = Format(0, "dd/mm/yyyy")
    ctl_3a0.Value = Format(0, "#######0.00")
    ctl_3a0.Value = Format(((0 - Val(ctl_39c.Value)) - Val(ctl_39c.Value)), "#######0.00")
    ctl_3a0.Value = 0
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    Me = "select * from trantype " & "where bt = '" & ctl_3a0 & "' " & "  and tran_type ='" & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = '" & ctl_3a0 & "' " & "  and tran_type ='" & _
        "'", "select * from trantype " & "where bt = '" & ctl_3a0 & "' " & "  and tran_type ='" & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3a0.Value = ctl_3a0
    End If
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & ctl_3a0 & "'"
    If Not mField_48.EOF Then
        ctl_3a0.Value = ctl_3a0
    End If
    ctl_3a0.Value = ctl_3a0
    txt_35c.Text = Format(Val(txt_35c.Text), "#######0.00")
    txt_358.Text = Format(Val(txt_358.Text), "#######0.00")
    ctl_3a0.WindowTitle = ctl_3a0.WindowTitle
    mField_c8 = ctl_3a0
    ctl_3a0.Value = ctl_39c.Value
    ctl_3a0.Value = CStr(mField_c0)
    ctl_3a0.Value = ctl_39c.Value
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    ctl_3a0.Value = ctl_39c.Value
    Me = ctl_39c.Value & "'"
    Call OpenRecordsetCon(ctl_39c.Value & "'", ctl_39c.Value & "'", gCon)
    If mField_54.RecordCount > 0 Then
        ctl_3a0.Value = ctl_3a0
    End If
    txt_35c.Text = Format(Val(txt_35c.Text), "#######0.00")
    txt_358.Text = Format(Val(txt_358.Text), "#######0.00")
    ctl_39c.Value = ctl_39c.Value
    ctl_39c.WindowTitle = ctl_39c.WindowTitle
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
    If mField_f4 = 1 Then
    Else
        mField_f4 = 1
        mField_d0 = ctl_394
        dtp_334.Value = ctl_394.Value
        cbo_338.Text = ctl_394.Value
        mField_80.MoveFirst
        mField_80.Find "name = '" & ctl_398.Value & "'"
        If mField_80.EOF Then
            MsgBox "Data Error", 64, "Message"
        Else
            sVar_44 = "msfDisc_DblClick"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01582130()
    mField_98 = "bt = '" & cbo_380.Value & "' " & " and  tran_type = '" & cbo_380.Value & "' " & _
        " and  vchno  = '" & cbo_380.Value & "' "
    mRs.Filter = ""
    If Not (mRs.RecordCount) Then
        mRs.MoveFirst
    End If
End Sub

Public Sub txtBillTrn_LostFocus()
    Dim sVar_44 As String
    MsgBox "Do You Want To Zero As Adjust Amt.? ", 36, "Zero Adjustment"
    txt_358.Text = Format(Val(txt_358.Text), "#######0.00")
    txt_35c.Text = Format(Val(txt_35c.Text), "#######0.00")
    ctl_39c.WindowTitle = ctl_39c.WindowTitle
    ctl_39c.Value = ctl_3a0.Value
    ctl_39c.Value = cbo_348.Text
    ctl_39c.Value = ctl_3a0.Value
    ctl_39c.Value = Format(Val(ctl_39c.Value), "#######0.00")
    ctl_39c.Value = ctl_3a0.Value
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    cbo_348.Text = ""
    sVar_44 = "txtBillTrn_LostFocus"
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
    If ctl_394.WindowTitle <> 1 Then
        If mField_7c.RecordCount > 0 Then
            Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_98
            Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & _
                "  and tran_type = '00'"
            gCon.Execute mField_98
        End If
        ctl_394.WindowTitle = 1
    End If
    If mField_c8 > 0 Then
        MsgBox "Please Check Discount / Excess Amt.. Not Match With Bill Amt", 64, "Message"
        MsgBox "Adjust More then Receipt...Not Allowed", 64, "Message"
    End If
    If mField_7c.RecordCount > 0 Then
        Me = "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_98
        Me = "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & _
            "  and tran_type = '00'"
        gCon.Execute mField_98
    End If
    mField_7c.Requery
    mField_78.Requery
    Do
        If mField_74.RecordCount <= 0 Then
            mField_70.Requery
            Me = Trim(cbo_368) & Format(Val(vVar_b8), "0000000000")
            mField_70!no_1 = 380
            mField_70.Update
            mField_70.Requery
        Else
            Me = 0
        End If
        Do
            mField_7c.AddNew
            mField_7c!bt = 780
            mField_7c!id_no = 812
            mField_7c!uid = 844
            mField_7c!VchNo = 876
            mField_7c!tran_type = 908
            mField_7c!vchdate = 940
            mField_7c!acc_code = 1004
            mField_7c!tran_amt = 1068
            If "-" = Left(ctl_394.Value, 1) Then
                mField_7c!dbcr = 1132
                mField_7c!gross_qty = 1164
                Me = "DISCOUNT FOR "
            Else
                mField_7c!dbcr = 1196
                mField_7c!gross_qty = 1228
                Me = "EXCESS IN "
            End If
            If ctl_39c.Value <> "PU" Then
                If "" <> Trim(ctl_39c.Value) Then
                    mField_7c!Naration = 1356
                Else
                    mField_7c!Naration = 1420
                End If
            Else
                mField_7c!Naration = 1484
            End If
            mField_7c!acc_code2 = 1516
            mField_7c.Update
            mField_84.Requery
            mField_88.Requery
            mField_88.MoveFirst
            mField_88.Find "acc_code = '" & ctl_394.Value & "'"
            Me = ctl_39c
            Do
                mField_8c.MoveFirst
                mField_8c.Find "compon_code = '" & mField_d8 & "'"
                mField_88.MoveFirst
                mField_88.Find "acc_code = '" & ctl_39c & "'"
                If Not mField_88.EOF Then
                    If "C" = ctl_39c Then
                        mField_88!db_amt = 1748
                    Else
                        mField_88!cr_amt = 1828
                    End If
                    Call Proc_00707580()
                    mField_88!cl_bal = 1916
                    Call Proc_00707660()
                    mField_88!cl_dbcr = 1960
                    If 0 < ctl_39c Then
                        mField_88!cl_bal = 2024
                    End If
                    mField_88.Update
                End If
                Me = ctl_39c
            Loop
            ctl_394.Value = ""
            mField_7c.AddNew
            mField_7c!bt = 2232
            mField_7c!id_no = 2264
            mField_7c!uid = 2296
            mField_7c!VchNo = 2328
            mField_7c!tran_type = 2360
            mField_7c!vchdate = 2392
            mField_7c!acc_code = 2424
            mField_7c!tran_amt = 2456
            If "-" = Left(ctl_394.Value, 1) Then
                mField_7c!dbcr = 2520
                mField_7c!gross_qty = 2552
            Else
                mField_7c!dbcr = 2584
                mField_7c!gross_qty = 2616
            End If
            If ctl_39c.Value <> "PU" Then
                If "" <> Trim(ctl_39c.Value) Then
                    mField_7c!Naration = 2744
                Else
                    mField_7c!Naration = 2808
                End If
            Else
                mField_7c!Naration = 2872
            End If
            mField_7c!acc_code2 = 2936
            mField_7c.Update
            mField_88.MoveFirst
            mField_88.Find "acc_code = '" & mField_e8 & "'"
            Me = ctl_39c
            Do
                mField_8c.MoveFirst
                mField_8c.Find "compon_code = '" & mField_d8 & "'"
                mField_88.MoveFirst
                mField_88.Find "acc_code = '" & ctl_39c & "'"
                If Not mField_88.EOF Then
                    If "D" = ctl_39c Then
                        mField_88!cr_amt = 3104
                    Else
                        mField_88!db_amt = 3152
                    End If
                    Call Proc_00707580()
                    mField_88!cl_bal = 3240
                    Call Proc_00707660()
                    mField_88!cl_dbcr = 3284
                    If 0 < ctl_39c Then
                        mField_88!cl_bal = 3348
                    End If
                    mField_88.Update
                End If
                Me = ctl_39c
            Loop
        Loop
        If mField_74.RecordCount <= 0 Then
            mField_74.AddNew
            mField_74!bt = 3476
            mField_74!id_no = 3508
            mField_74!VchNo = 3540
            mField_74!tran_type = 3572
            mField_74!0x5202f8 = 3636
            mField_74!ID_NO1 = 3668
            mField_74!vchno1 = 3732
            mField_74!tran_type1 = 3796
            mField_74!bt = 3828
            mField_74!ID_NO2 = 3860
            mField_74!VCHNO2 = 3892
            mField_74!tran_type2 = 3940
            mField_74.Update
        End If
        If mField_78.RecordCount <= 0 Then
            mField_78.AddNew
        End If
        mField_78!bt = 4036
        mField_78!id_no = 4068
        mField_78!uid = 4100
        mField_78!VchNo = 4132
        mField_78!vchdate = 4164
        If mField_104 <> "Y" Then
            mField_78!refdate = 4212
            mField_78!refno = 4260
        Else
            mField_78!refdate = 4308
            mField_78!refno = 4356
        End If
        mField_78!acc_code = 4388
        mField_78!tran_amt = 4420
        mField_78!Naration = 4452
        mField_78!tran_type = 4484
        mField_78!entry_date = 4512
        mField_78!userid = 4536
        mField_78.Update
        mField_78.Requery
    Loop
    Me = ctl_3a0.Value & "' " & "  and not (our_vchno = '" & cbo_364.Text & "' " & "  and bt  = '" & _
        mField_fc & "' " & "  and our_tran_type  = '" & mField_108 & " "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open mField_98, 4684, adOpenDynamic, adLockOptimistic
    ctl_39c.Value = Format(vVar_50, "####0.00")
    ctl_3a0.Value = CStr(Val(ctl_3a0))
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    ctl_3a0.Value = Format(Val(ctl_39c.Value), "#######0.00")
    ctl_3a0.Value = Format(Val(ctl_3a0.Value), "#######0.00")
    txt_35c.Text = CStr(Val(txt_35c.Text))
    txt_358.Text = CStr(Val(txt_358.Text))
    ctl_39c.Value = Format(vVar_44, "####0.00")
    txt_35c.Text = CStr(Val(txt_35c.Text))
    txt_358.Text = CStr(Val(txt_358.Text))
    txt_35c.Text = CStr(Val(cbo_380.Value))
    txt_358.Text = CStr(0)
    ctl_394.WindowTitle = 1
    mField_10c = 65535
    sVar_60 = "Disc_JV"
    sSqlQuery = "select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist "
    sSqlQuery = "where vchno = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtDiscAcc_LostFocus()
    Dim sVar_34 As String
    If mField_f4 = 1 Then
        ctl_394.Value = dtp_334.Value
        ctl_394.Value = ctl_398.Value
        ctl_394.Value = cbo_338.Text
        ctl_394.Value = ctl_398.Value
        ctl_394.Value = ctl_3a0.Value
    End If
    Do
        Do
            ctl_394.Value = ctl_394.Value
        Loop
    Loop
    ctl_394.WindowTitle = 8
    ctl_394.WindowTitle = cbo_338
    ctl_394.Value = dtp_334.Value
    ctl_394.Value = Format(0, "JV")
    ctl_394.Value = ctl_398.Value
    ctl_394.Value = cbo_338.Text
    ctl_394.Value = ctl_398.Value
    ctl_394.Value = ctl_3a0.Value
    cbo_338.Text = ""
    sVar_34 = "txtDiscAcc_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub
