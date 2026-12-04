VERSION 5.00
Begin VB.Form frmPurchaseExtra
   Caption         =   "frmPurchaseExtra"
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.CommandButton cmd_330
   End
   Begin VB.ComboBox cbo_338
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_340
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.TextBox txt_354
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_360
   End
   Begin Crystal.CrystalReport CrystalReport_364
   End
   Begin Crystal.CrystalReport CrystalReport_368
   End
   Begin Crystal.CrystalReport CrystalReport_36c
   End
   Begin Crystal.CrystalReport CrystalReport_370
   End
End
Attribute VB_Name = "frmPurchaseExtra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseExtra (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm)
' SQL/ADO Procs : 23 (Total Procedures in Binary: 40)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_10a As Variant
Private mField_10c As Variant
Private mField_110 As Variant
Private mField_144 As Variant
Private mField_164 As Variant
Private mField_198 As Variant
Private mField_19c As Variant
Private mField_1a0 As Variant
Private mField_1a2 As Variant
Private mField_1a4 As Variant
Private mField_1a6 As Variant
Private mField_1a8 As Variant
Private mField_1aa As Variant
Private mField_1ac As Variant
Private mField_1ae As Variant
Private mField_1b0 As Variant
Private mField_1b2 As Variant
Private mField_1b4 As Variant
Private mField_1b6 As Variant
Private mField_1b8 As Variant
Private mField_1bc As Variant
Private mField_1c0 As Variant
Private mField_1cc As Variant
Private mField_1ce As Variant
Private mField_1d0 As Variant
Private mField_1d4 As Variant
Private mField_1d8 As Variant
Private mField_1e0 As Variant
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
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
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
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_c As Variant
Private mField_c8 As Variant
Private mField_f8 As Variant
Private mField_fa As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0120e510()
    On Error GoTo ErrHandler
    mField_4c.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseExtra", "Proc_0120e510", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_120ee40()
    Dim vVar_1c As Variant
    Dim vVar_3c As Variant
    CrystalReport_36c.Value = vVar_3c
    CrystalReport_36c.ReportFileName = "acc_code"
    If mField_1e4 = 0x4f52a8 Then
        CrystalReport_36c.Value = vVar_1c
    End If
    mField_b4 = "select * from addr "
    Call OpenRecordset(mField_ac, "select * from addr ")
End Sub

Private Sub QueryData_120f120()
    If cbo_344 <> 0 Then
        cbo_344.Text = ""
    End If
    If Not mField_4c.EOF Then
        mField_b4 = "select * from addr " & "where acc_code = '" & mField_4c!acc_code & "'"
        Call OpenRecordset(mField_ac, "select * from addr " & "where acc_code = '" & mField_4c!acc_code & "'")
    End If
End Sub

Private Sub Proc_0120f450()
    Dim vVar_58 As Variant
    If "" = Trim(CrystalReport_36c.Value) Then
    Else
        If mField_1e0 = "Cash" Then
            mField_54.MoveFirst
            mField_54.Find "name = '" & CrystalReport_36c.Value & "'"
            Do
                Do
                    If mField_54.EOF Then
                        Do
                            MsgBox "Please Select Account Name From List", 64, "Message"
                            mSql.MoveFirst
                            mSql.Find 15 & CrystalReport_36c.Value & "'"
                        Loop
                    End If
                Loop
                mField_4c.MoveFirst
            Loop
        End If
        CrystalReport_36c.Value = vVar_58
    End If
End Sub

Private Sub Proc_01210370()
    Dim vVar_40 As Variant
    mField_58.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    CrystalReport_364.Value = vVar_40
    mField_1d0 = CrystalReport_364!acc_code
End Sub

Private Sub Proc_012109d0()
    Dim vVar_3c As Variant
    If mField_1e4 = 0x4f52a8 Then
        cbo_32c.Text = GetSeries()
        mField_1d8 = Trim(mRsCheck!Series)
    Else
    End If
    If mField_1ce = -1 Then
        mField_58.MoveFirst
        CrystalReport_364.Value = vVar_3c
    End If
End Sub

Public Sub cboTranType_Validate()
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    On Error GoTo ErrHandler
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & CrystalReport_368.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        If mField_1ce = -1 Then
            If "" = vVar_40 Then
                MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
            Else
                Me = vVar_40
                sVar_30 = "cboTranType_Validate"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_1211f30()
    mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport1.Value <> "" Then
        mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' "
    End If
    If CrystalReport_360.Value <> "" Then
        mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_360.Value & "' "
    End If
    If cbo_314.Text <> "" Then
        mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_360.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' "
    End If
    If cbo_31c.Text <> "" Then
        mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_360.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
            "  and trim(refno) = '" & cbo_31c.Text & "' "
    End If
    mField_b4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_360.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
        "  and trim(refno) = '" & cbo_31c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_b0, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_360.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
        "  and trim(refno) = '" & cbo_31c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub QueryData_1213620()
    Dim vVar_24 As Variant
    Dim vVar_3c As Variant
    Dim vVar_58 As Variant
    On Error GoTo ErrHandler
    If mField_b0.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
            Me = "select * from INF " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & _
                "' " & "  and vchno = '" & vVar_24 & "'"
            Call OpenRecordsetCon("select * from INF " & "where bt = '" & vVar_58 & "' " & _
                "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & vVar_24 & _
                "'", "select * from INF " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & _
                vVar_3c & "' " & "  and vchno = '" & vVar_24 & "'", "select * from INF " & "where bt = '" & _
                vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & vVar_24 & "'")
            Me = "select * from PTH " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & _
                "' " & "  and vchno = '" & "'"
            Call OpenRecordsetCon("select * from PTH " & "where bt = '" & vVar_58 & "' " & _
                "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & "'", "select * from PTH " & _
                "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & _
                "'", "select * from PTH " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & _
                vVar_3c & "' " & "  and vchno = '" & "'")
            Me = "select * from PTL " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & _
                "' " & "  and vchno = '" & "'"
            Call OpenRecordsetCon("select * from PTL " & "where bt = '" & vVar_58 & "' " & _
                "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & "'", "select * from PTL " & _
                "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & _
                "'", "select * from PTL " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & _
                vVar_3c & "' " & "  and vchno = '" & "'")
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseExtra", "QueryData_1213620", Err.Number, Err.Description)
End Sub

Private Sub Proc_012150e0()
    If "Y" <> mRsTemp!type_flag Then
        MsgBox "Outside Entry Not Allowed In A/c", 64, "Message"
    End If
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant)
    Dim sVar_38 As String
    Dim vVar_48 As Variant
    Dim vVar_bc As Variant
    If 0x1893184 = pArg1 Then
        Me = 0
    End If
    If 0x1893170 = 8 Then
        mField_4c.Requery
        mSql.Requery
        mField_54.Requery
        mField_48.Requery
        mRsAux.Requery
        CrystalReport_36c.Value = vVar_bc
        CrystalReport_36c.ReportFileName = "acc_code"
        mField_88.Requery
        CrystalReport_370.Value = vVar_bc
        CrystalReport_370.ReportFileName = "TaxCode"
    Else
        If Me = gVar_1893180 Then
            If "CBOBOOKAC" = UCase(vVar_48) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    Call Proc_00708900()
                Else
                    If "CBOTAXCODE" = UCase(CrystalReport_36c.Value) Then
                        MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection" <> 6 Then
                            mField_88.Requery
                            CrystalReport_370.Value = vVar_bc
                            CrystalReport_370.ReportFileName = "TaxCode"
                        Else
                            Call Proc_007074d0()
                            mField_1a0 = 65535
                            Call Proc_007074d0()
                            sVar_38 = "Form_KeyDown"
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
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    Dim vVar_5c As Variant
    Dim vVar_cc As Variant
    Dim vVar_d4 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = "CREDIT"
    mField_f8 = 65535
    Me = gDefaultTranType
    If mField_19c = "Sales" Then
        sVar_24 = "Sales"
        Call CheckUserFormRights()
    Else
        sVar_24 = "Purchase"
        Call CheckUserFormRights()
    End If
    mField_1a4 = 65535
    mField_1a8 = 65535
    mField_1a6 = 65535
    mField_1ac = 65535
    mField_1aa = 65535
    mField_1ae = 65535
    mField_1b0 = 65535
    mField_1b2 = 65535
    mField_1b4 = 65535
    mField_104 = 65535
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_b4, mField_19c & "  Maintanence                   For [WEAVERS]", mField_19c & _
        "  Maintanence", Me
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'PUITVAL'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = -28
        mRsCheck!Series = 4
        mRsCheck!no_1 = 36
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'PUITVAL'"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'AD-AC-IN'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 180
        mRsCheck!Series = 212
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'AD-AC-IN'"
    End If
    If 0x4f783c = vVar_40 Then
        mField_1d4 = 65535
    Else
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'IT-AC-IN'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 356
        mRsCheck!Series = 388
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = vVar_40 Then
        mField_1ce = 65535
    Else
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'CALC-RATE'"
    If Not mRsCheck.EOF Then
        If "Y" = vVar_40 Then
            mField_1cc = 65535
        Else
        End If
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'LINE-ADDON'"
    If Not mRsCheck.EOF Then
        Me = Left(vVar_40, 1)
    Else
        mRsCheck.AddNew
        mRsCheck!prog_name = 580
        mRsCheck!Series = 612
        mRsCheck.Update
        mRsCheck.Requery
        Me = Left(0, 1)
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'EXCPLA'"
    If Not mRsCheck.EOF Then
        Me = Format(vVar_48, "000000000")
    End If
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_b4, 728, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_48.Open mField_b4, 760, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & _
        "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_b4, 792, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where acc_type <= '04' " & "  and grp_flag <> 'Y' " & _
        "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"
    Me = "Select * from accmst " & "where acc_type = '" & IIf(0, "01", "02") & "' " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mSql.Open mField_b4, 824, adOpenDynamic, adLockOptimistic
    CrystalReport_36c.Value = vVar_cc
    CrystalReport_36c.ReportFileName = "acc_code"
    CrystalReport_36c.Value = vVar_cc
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_4c.Open mField_b4, vVar_d4, vVar_cc, "acc_code"
    If mField_1ce = -1 Then
        Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
        Set rs_3c = New ADODB.Recordset
        mField_58.Open mField_b4, vVar_cc, adOpenDynamic, adLockOptimistic
        CrystalReport_364.Value = vVar_cc
        CrystalReport_364.ReportFileName = "Acc_code"
    End If
    Me = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_b4, vVar_d4, vVar_cc, "Name"
    CrystalReport_368.Value = vVar_cc
    CrystalReport_368.ReportFileName = 0x4f783c
    If mRsTemp.RecordCount = 1 Then
        CrystalReport_368.Value = vVar_5c
    End If
    CrystalReport1.Value = vVar_cc
    CrystalReport1.ReportFileName = "tran_type"
    CrystalReport_360.Value = vVar_cc
    CrystalReport_360.ReportFileName = "Acc_code"
    Me = "select * from item where itemCode = 0"
    Call OpenRecordsetCon("select * from item where itemCode = 0", "select * from item where itemCode = 0", gCon)
    If mField_7c.RecordCount <= 0 Then
        mField_7c.AddNew
        mField_7c!itemcode = "Name"
        mField_7c!Name = 960
        mField_7c!unit_code = 992
        mField_7c!item_type = 1024
        mField_7c.Update
        mField_7c.Requery
    End If
    Me = "select * from item "
    Call OpenRecordsetCon("select * from item ", "select * from item ", gCon)
    Me = "select * from unitmst order by Unit"
    Call OpenRecordsetCon("select * from unitmst order by Unit", "select * from unitmst order by Unit", gCon)
    Me = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon("select * from taxcode order by taxcode", "select * from taxcode order by taxcode", gCon)
    CrystalReport_370.Value = vVar_cc
    CrystalReport_370.ReportFileName = "Taxcode"
    CrystalReport_370.Value = vVar_cc
    Me = "INQ."
    Call Proc_00705630()
    sVar_24 = "10000100001"
    Call Proc_00706fc0()
    Me = 0
    mField_f8 = 65535
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_50 As Variant
    Dim vVar_a4 As Variant
    mField_1a2 = 65535
    If mSql.RecordCount <= 0 Then
        MsgBox "No Party / Bank / Cash Data Define" & vVar_50 & "First Define Party Data", 64, "Message"
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_4c.Requery
            mSql.Requery
            mField_54.Requery
            mField_48.Requery
            mRsAux.Requery
            CrystalReport_36c.Value = vVar_a4
            CrystalReport_36c.ReportFileName = "acc_code"
            CrystalReport_36c.Value = vVar_a4
        Else
            If mField_88.RecordCount <= 0 Then
                MsgBox "No Tax Code Data Define" & CrystalReport_36c & "First Define Tax Code", 64, "Message"
            Else
                sVar_24 = "00011000001"
                Call Proc_00706fc0()
                Me = CrystalReport_36c.Value
                CrystalReport_36c.Value = vVar_a4
                mField_110 = 1
                Me = 0x4f52a8
                Call Proc_00705630()
                Me = ""
                sVar_30 = "Add_Pro"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_54 As Variant
    Dim vVar_68 As Variant
    Dim vVar_b8 As Variant
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    End If
    Me = "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "
    Call OpenRecordsetCon("select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ")
    If mField_98.RecordCount > 0 Then
        Me = "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"
        Call OpenRecordsetCon("select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & _
            "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & _
            "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate")
        Me = ""
        Do
            If Not mField_a4.EOF Then
                Me = cbo_no_1 & "'"
                mField_a4.MoveNext
            End If
        Loop
    End If
    mField_1b6 = 65535
    Me = CrystalReport_36c.Value
    MsgBox "Bill - Bill Adj. Data Found", 64, "Message"
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Me = "Edit"
    Call Proc_00705630()
    CrystalReport_368.Value = vVar_b8
    If mField_1ce = -1 Then
        mField_58.MoveFirst
        mField_58.Find "acc_code = '" & mField_1d0 & "'"
        If Not mField_58.EOF Then
            CrystalReport_364.Value = vVar_68
        End If
    Else
    End If
    sVar_30 = "Edit_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub SaveRecord_121fef0()
    Dim sSqlQuery As String
    Dim sVar_1f0 As String
    Dim vVar_dc As Variant
    mField_b4 = "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 "
    Call OpenRecordsetCon(mField_98, "select * from billhist " & "where bt = '" & CrystalReport_368.Value & _
        "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 ", mRs)
    If Not (mField_98.RecordCount) Then
        mField_b4 = "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_a4, "select * from payhist " & "where bt2 = '" & _
            CrystalReport_368.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
            "  and tran_type = '" & mRsTemp!tran_type & "' ", mRs)
        mField_b4 = ""
        Do
            If Not mField_a4.EOF Then
                mField_b4 = mField_a4!our_vchno & "'"
                mField_a4.MoveNext
            End If
        Loop
    End If
    MsgBox "Please First Delete Data " & mField_a4!our_vchno & "From Bill To Bill Adjustment" & _
        "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "For Vch No  :  " & cbo_no_1.Text & _
        vVar_dc & "Receipt No : " & mField_a4!our_vchno & "'", 64, "Bill 2 Bill Entry Found"
    MsgBox "Do You Want To Delete Current Record " & mField_a4!our_vchno & "Please First Delete Data " & _
        mField_a4!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & _
        mField_6c!VchNo, 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & mField_a4!our_vchno & "Please First Delete Data " & mField_a4!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & mField_6c!VchNo, 36, "Confirmation" = 7 Then
        mRs.BeginTrans
        sVar_1f0 = gVar_18931dc
        If gVar_18931dc = "Y" Then
            If mRsTemp!no_1 = Val(cbo_no_1.Text) Then
                If gVar_18931dc = 0x4f0e7c Then
                    Call OpenRecordsetCon(mField_44, "", mRs)
                    If Not (mField_44.RecordCount) Then
                        mField_44!no_1 = (mField_44!no_1 - 1)
                        Call OpenRecordsetCon(mField_44, "", mRs)
                        mField_44!no_1 = (mField_44!no_1 - 1)
                        mField_44.Update
                    End If
                End If
            End If
        End If
        mRs.CommitTrans
    End If
    sSqlQuery = "select * from trantypeser "
End Sub

Private Sub SaveRecord_1221ee0()
    Dim rs_4c As ADODB.Recordset
    Dim sVar_20 As String
    Dim sVar_34 As String
    Dim vVar_68 As Variant
    Dim vVar_a4 As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_a4, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 10 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_no_1) <> 10 Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem 0x1224874
        Do
            Do
                If mField_1b6 <> 10 Then
                    If mField_1b8 <> CrystalReport_36c.Value Then
                        MsgBox "Party Can Not Change If Bill Adjusted", 64, mField_1b8
                    End If
                    MsgBox "Bill already Adjusted For Rs. " & Format(mField_1bc, "######0.00") & _
                        "Bill Value Less Then Adjusted Value Not Allowe", 80, "Bill Less Then Adjusted Value"
                End If
                If Len(cbo_no_1.Text) <> 8 Then
                    If Len(cbo_no_1.Text) <> 8 Then
                        MsgBox "Voucher No. Not Valid", 64, "Message"
                        cbo_no_1.AddItem -1
                    End If
                End If
                If "" = Trim(CrystalReport_368.Value) <> 10 Then
                    MsgBox CrystalReport_368.Value, 64, CrystalReport_368.Value
                    Do
                        Do
                            If "" = Trim(CrystalReport_370.Value) Then
                                MsgBox CrystalReport_370.Value, 64, CrystalReport_370.Value
                            End If
                        Loop
                        If "" = Trim(CrystalReport_36c.Value) <> 10 Then
                            MsgBox CrystalReport_36c.Value, 64, CrystalReport_36c.Value
                        End If
                    Loop
                End If
                If mField_1e0 = "Cash" Then
                    mField_54.MoveFirst
                    mField_54.Find "name = '" & CrystalReport_36c.Value & "'"
                    If mField_54!Name < 10 Then
                        mSql.MoveFirst
                        mSql.Find "name = '" & CrystalReport_36c.Value & "'"
                    End If
                End If
                CrystalReport_36c.Value = vVar_68
                mField_b4 = "Select * from EFF " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno"
                Set rs_4c = New ADODB.Recordset
                rs_4c.Open "Select * from EFF " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                If mField_1e4 = 0x4f52a8 Then
                    mField_b4 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                        "' " & "order by bt,tran_type,vchno"
                    Set rs_4c = New ADODB.Recordset
                    rs_4c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                        "' " & "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                    If rs_4c.RecordCount > 10 Then
                        MsgBox "Voucher No Already Exist" & "PU" & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                End If
            Loop
        Loop
    End If
    mRs.BeginTrans
    mRsCheck!no_1 = Val(cbo_32c.Text)
    mRsCheck.Update
    If gVar_18931dc = "Y" Then
        If mRsTemp!no_1 > Val(cbo_no_1.Text) <> 10 Then
            mRsTemp!no_1 = Val(cbo_no_1.Text)
        End If
        If mRsTemp < 10 Then
            If mField_44!no_1 > Val(Mid(cbo_no_1, 7, 4)) <> 10 Then
                mField_44!no_1 = Val(Mid(cbo_no_1, 7, 4))
            End If
            mField_44.Update
        End If
    End If
    If mField_1e4 = "Edit" Then
        mRs.BeginTrans
    End If
    sVar_20 = mField_1e4
    sVar_34 = "11100111111"
    Call Proc_00706fc0()
    mField_1e4 = "INQ."
    mRs.CommitTrans
End Sub

Private Sub QueryData_1224890()
    Dim vVar_60 As Variant
    Dim vVar_64 As Variant
    Dim vVar_74 As Variant
    Dim vVar_b0 As Variant
    Dim vVar_f4 As Variant
    mField_1e4 = "INQ."
    CrystalReport_36c.Value = vVar_64
    If 0x4f9dc0 = vVar_60 Then
        mField_fa = 65535
    End If
    CrystalReport_368.Value = vVar_64
    If mField_1ce = -1 Then
        mField_1d0 = vVar_60
        If vVar_60 = "" Then
            MsgBox "Pl. First Connect BOOK With A/c Code  Using Transaction Setup", 64, "Code Not Define"
        End If
    End If
    mField_164 = "Pl. First Connect BOOK With A/c Code  Using Transaction Setup"
    CrystalReport_370.Value = vVar_f4
    If Not (IsNull(ctl_2fc)) Then
        CrystalReport_370.Value = vVar_74
    End If
    mField_b4 = "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & "  and a.id_no = '" & _
        vVar_b0 & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"
    Call OpenRecordsetCon(mField_94, "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & _
        "  and a.id_no = '" & vVar_b0 & "' " & "  and a.itemcode = b.itemcode " & "order by line_no", mRs)
    If mField_1ce <> 0 Then
        If Not (IsNull(ctl_2fc)) Then
            CrystalReport_364.Value = vVar_64
        Else
            CrystalReport_364.Value = vVar_f4
        End If
    End If
    Call Proc_00707b50()
End Sub

Private Sub AddRecord_1227740()
    Dim sVar_50 As String
    Dim vVar_490 As Variant
    Dim vVar_f0 As Variant
    CrystalReport_36c.Value = vVar_490
    CrystalReport_36c.ReportFileName = "acc_code"
    mField_4c.MoveFirst
    MsgBox "Account Name Not Found In Master", 64, "Message"
    CrystalReport_36c.Value = vVar_f0
    MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    mField_164 = CrystalReport_368!addon_flag
    If ctl_374.Value <> 0 Then
        If Not (mField_64.RecordCount) Then
            mField_64.MoveFirst
            mField_64.Find "Name = '" & ctl_374.Value & "'"
        End If
    End If
    mField_b4 = "Insert into PTH " & "      (BT,ID_NO," & "       VChNO,VCHDATE," & "       REFNO,REFDATE," & _
        "       acc_code," & "       goodAmt," & "       NetAmt," & "       taxcode," & "       TRAN_TYPE," & _
        "       agentcode ," & "       PayMode ," & "       tran_qty ," & "       tran_nos, " & _
        "       cr_day ) "
    mField_b4 = "Insert into PTH " & "      (BT,ID_NO," & "       VChNO,VCHDATE," & "       REFNO,REFDATE," & _
        "       acc_code," & "       goodAmt," & "       NetAmt," & "       taxcode," & "       TRAN_TYPE," & _
        "       agentcode ," & "       PayMode ," & "       tran_qty ," & "       tran_nos, " & _
        "       cr_day ) " & "VALUES('" & CrystalReport_368.Value & "'," & "'" & cbo_32c.Text & "'," & "'" & _
        cbo_no_1.Text & "'," & "'" & Format(ctl_300.Text, "dd-mmm-yyyy") & "'," & "'" & IIf("", cbo_308, "") & _
        "'," & IIf(8, "'" & Format(ctl_2fc.Text, "dd-mmm-yyyy") & "'", "'" & _
        Format(ctl_300.Text, "dd-mmm-yyyy") & "'") & "'" & "'" & CrystalReport_36c.Value & "'," & _
        Val(cbo_338.Text) & "'" & Val(cbo_338.Text) & "'" & "'" & "'," & "'" & mRsTemp!tran_type & "'," & _
        mRsTemp!tran_type & "'" & "'" & IIf(0, "+", "-") & "'," & Val(cbo_33c.Text) & "'" & _
        Val(cbo_340.Text) & "'" & "      )"
    mRs.Execute "Insert into PTH " & "      (BT,ID_NO," & "       VChNO,VCHDATE," & "       REFNO,REFDATE," & _
        "       acc_code," & "       goodAmt," & "       NetAmt," & "       taxcode," & "       TRAN_TYPE," & _
        "       agentcode ," & "       PayMode ," & "       tran_qty ," & "       tran_nos, " & _
        "       cr_day ) " & "VALUES('" & CrystalReport_368.Value & "'," & "'" & cbo_32c.Text & "'," & "'" & _
        cbo_no_1.Text & "'," & "'" & Format(ctl_300.Text, "dd-mmm-yyyy") & "'," & "'" & IIf("", cbo_308, "") & _
        "'," & IIf(8, "'" & Format(ctl_2fc.Text, "dd-mmm-yyyy") & "'", "'" & _
        Format(ctl_300.Text, "dd-mmm-yyyy") & "'") & "'" & "'" & CrystalReport_36c.Value & "'," & _
        Val(cbo_338.Text) & "'" & Val(cbo_338.Text) & "'" & "'" & "'," & "'" & mRsTemp!tran_type & "'," & _
        mRsTemp!tran_type & "'" & "'" & IIf(0, "+", "-") & "'," & Val(cbo_33c.Text) & "'" & _
        Val(cbo_340.Text) & "'" & "      )"
    mField_6c.AddNew
    mField_6c!bt = CrystalReport_368.Value
    mField_6c!id_no = cbo_32c.Text
    mField_6c!VchNo = cbo_no_1.Text
    mField_6c!vchdate = ctl_300.Text
    mField_6c!refdate = ctl_2fc.Text
    mField_6c!refno = cbo_308.Text
    mField_6c!acc_code = CrystalReport_36c.Value
    mField_6c!Naration = cbo_344.Text
    mField_6c!tran_type = mRsTemp!tran_type
    mField_6c!entry_date = mRsTemp!tran_type
    mField_6c!taxcode = mField_88!taxcode
    mField_6c!userid = 8
    mField_6c!tran_amt = Val(cbo_338.Text)
    If ctl_374.Value <> 0 Then
        If Not mField_64.EOF Then
            mField_6c!agentcode = mField_88!taxcode
        End If
    End If
    mField_6c.Update
    sVar_50 = mField_1d0
    Call PostLedgerVoucher()
    mField_b4 = "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & "'"
    Call OpenRecordsetCon(mField_98, "select * from billhist " & "where bt = '" & CrystalReport_368.Value & _
        "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & _
        "'", mRs)
    If Not (mField_98.RecordCount) Then
        mField_98.AddNew
    End If
    mField_98!bt = CrystalReport_368.Value
    mField_98!id_no = cbo_32c.Text
    mField_98!VchNo = cbo_no_1.Text
    mField_98!vchdate = ctl_300.Text
    mField_98!refno = cbo_308.Text
    mField_98!refdate = ctl_2fc.Text
    mField_98!acc_code = CrystalReport_36c.Value
    mField_98!tran_amt = Val(cbo_338.Text)
    mField_98!tran_type = mRsTemp!tran_type
    If mField_1b6 <> 0 Then
        mField_98!adj_amt = mField_1bc
    End If
    mField_98.Update
    mField_7c.MoveFirst
    mField_7c.Find "itemcode = 0"
    mField_b4 = "select * from PTL " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & "'"
    Call OpenRecordsetCon(mField_90, "select * from PTL " & "where bt = '" & CrystalReport_368.Value & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & "'", mRs)
    mField_90.AddNew
    mField_90!Line_No = 1
    mField_90!bt = CrystalReport_368.Value
    mField_90!id_no = cbo_32c.Text
    mField_90!VchNo = cbo_no_1.Text
    mField_90!itemcode = Val(mField_7c!itemcode)
    mField_90!UNIT = mField_7c!unit_code
    mField_90!tran_qty = Val(cbo_33c.Text)
    mField_90!tran_nos = Val(cbo_340.Text)
    mField_90!pcs = 0
    mField_90!rate_per = 0x4f8dd4
    mField_90!unit_rate = 0
    mField_90!Value = Val(cbo_338.Text)
    mField_90!net_value = Val(cbo_338.Text)
    mField_90!acc_code = mField_58!acc_code
    mField_90!tran_type = mRsTemp!tran_type
    mField_90!OTHER_AMT = 0
    mField_90!other_rate = 0
    mField_90!gross_qty = Val(cbo_33c.Text)
    mField_90!Naration = ""
    mField_90!pur_rate = 0
    mField_90.Update
    mField_b4 = "select * from ITEMTRN " & "where itemcode = " & mField_7c!itemcode
    Call OpenRecordsetCon(mField_80, "select * from ITEMTRN " & "where itemcode = " & mField_7c!itemcode, mRs)
    mField_80.AddNew
    mField_80!id_no = cbo_32c.Text
    mField_80!itemcode = mField_7c!itemcode
    mField_80!bt = CrystalReport_368.Value
    mField_80!tran_type = mRsTemp!tran_type
    mField_80!tran_date = Date
    mField_80!doc_no = cbo_no_1.Text
    mField_80!doc_date = ctl_300.Text
    Call PostLedgerVoucher()
End Sub

Private Sub QueryData_1231040()
    Dim rs_20 As ADODB.Recordset
    cbo_308.Text = UCase(cbo_308)
    If mField_19c = "Purchase" Then
        mField_b4 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and refno = '" & _
            cbo_308.Text & "' " & "  and acc_code = '" & mField_4c!acc_code & "' " & _
            "order by bt,tran_type,vchno"
        Set rs_20 = New ADODB.Recordset
        rs_20.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and refno = '" & _
            cbo_308.Text & "' " & "  and acc_code = '" & mField_4c!acc_code & "' " & _
            "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
        If Not (rs_20.RecordCount) Then
            MsgBox "BILL No Already Exist" & "PU" & "Please Submit Another Voucher No ", 64, "Message"
        End If
    End If
End Sub

Private Sub AddRecord_1231b00()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1) & mField_1d8
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_b4 = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_300.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_300.Text, "yyyymm") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_300.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_b4 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_300.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_300.Text, "yymmdd") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_300.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_1233960()
    Dim rs_20 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If cbo_no_1 <> 0 Then
            MsgBox "First Two Charecter [O-] Reserved For Op. Bills", 64, "Message"
        Else
            mField_b4 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                "order by bt,tran_type,vchno"
            Set rs_20 = New ADODB.Recordset
            rs_20.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
                cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
            If mField_1e4 = 0x4f52a8 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                If Len(cbo_no_1.Text) <> 9 Then
                    cbo_no_1.Text = Trim(cbo_no_1)
                    cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
                End If
                If rs_20.RecordCount > 0 Then
                    MsgBox "Voucher No Already Exist" & cbo_no_1 & _
                        "Please Submit Another Voucher No ", 64, "Message"
                Else
                    If mField_19c = "Sales" Then
                        If 0x529424 = UCase(mField_1e4) Then
                            cbo_308.Text = cbo_no_1.Text
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub DeleteRecord_12346d0()
    Dim rs_38 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_114 As Variant
    Dim vVar_64 As Variant
    Dim vVar_b4 As Variant
    Dim vVar_f4 As Variant
    On Error GoTo ErrHandler
    mField_b4 = "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '" & vVar_b4 & "' "
    Set rs_38 = New ADODB.Recordset
    Do
        mField_144 = vVar_64
        Do
            If mField_10a = 0 Then
                Call Proc_00707580()
                Call Proc_00707660()
                mField_144 = vVar_64
            End If
        Loop
        mField_10a = 1
    Loop
    mField_b4 = vVar_114
    mField_b4 = "'"
    mField_b4 = vVar_114
    mField_b4 = "'"
    mField_b4 = vVar_114
    mField_b4 = "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & _
        "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'"
    mField_b4 = "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & _
        "' " & "  and vchno = '" & vVar_f4 & "'"
    mField_b4 = "delete from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & _
        "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & _
        "' "
    mField_b4 = "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & _
        "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & _
        "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon(mField_a0, "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and doc_no = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & _
        "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & _
        "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & _
        "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & _
        "' " & "order by doc_no,tran_type", mRs)
    mField_b4 = "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & _
        "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & _
        "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & _
        "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & _
        "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & _
        "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & _
        "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & _
        "' " & "order by bt,vchno"
    Set rs_38 = New ADODB.Recordset
    mField_b4 = "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_38 = New ADODB.Recordset
    Do
        mField_144 = "PU"
        Do
            If mField_10a = 0 Then
                Call Proc_00707580()
                Call Proc_00707660()
                mField_144 = "PU"
            End If
        Loop
        mField_10a = 1
    Loop
    mField_b4 = "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9)
    Set rs_38 = New ADODB.Recordset
    sSqlQuery = "delete * from billhist "
    sSqlQuery = "delete * from INFREM "
    sSqlQuery = "delete * from PTH "
    sSqlQuery = "delete * from PTHL "
    sSqlQuery = "delete * from PTHL1 "
    sSqlQuery = "select * from inf "
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurchaseExtra", "DeleteRecord_12346d0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_123cc10()
    Dim vVar_9c As Variant
    Dim vVar_d0 As Variant
    mField_b4 = "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & vVar_9c & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_60, "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & vVar_9c & "' " & "order by remcode", mRs)
    Do
        If 0x511ca0 = "PU" Then
            If 1 = "PU" Then
                CrystalReport_370.Value = vVar_d0
            Else
                CrystalReport_370.Value = vVar_d0
            End If
        End If
    Loop
    mField_1a4 = 65535
    mField_1a8 = 65535
    mField_1aa = 65535
    mField_1ac = 65535
    mField_1ae = 65535
    mField_1b0 = 65535
    mField_1b4 = 65535
    mField_1a6 = 65535
End Sub
