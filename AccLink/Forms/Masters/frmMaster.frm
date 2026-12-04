VERSION 5.00
Begin VB.Form frmMaster
   Caption         =   "frmMaster"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin MSComCtl2.DTPicker dtp_318
   End
   Begin MSComCtl2.DTPicker dtp_31c
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_324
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
   Begin VB.ComboBox cbo_348
   End
   Begin VB.ComboBox cbo_34c
   End
   Begin VB.ComboBox cbo_350
   End
   Begin VB.ComboBox cbo_354
   End
   Begin VB.ComboBox cbo_358
   End
   Begin VB.ComboBox cbo_35c
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_368
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.ComboBox cbo_370
   End
   Begin VB.ComboBox cbo_374
   End
   Begin VB.ComboBox cbo_378
   End
   Begin VB.ComboBox cbo_37c
   End
   Begin VB.ComboBox cbo_380
   End
   Begin VB.ComboBox cbo_384
   End
   Begin VB.ComboBox cbo_388
   End
   Begin VB.ComboBox cbo_38c
   End
   Begin VB.ComboBox cbo_390
   End
   Begin VB.ComboBox cbo_394
   End
   Begin VB.ComboBox cbo_398
   End
   Begin VB.ComboBox cbo_39c
   End
   Begin VB.ComboBox cbo_3a0
   End
   Begin VB.ComboBox cbo_3a4
   End
   Begin VB.ComboBox cbo_3a8
   End
   Begin VB.ComboBox cbo_3ac
   End
   Begin VB.ComboBox cbo_3b0
   End
   Begin VB.ComboBox cbo_3b4
   End
   Begin VB.TextBox txt_3bc
   End
   Begin MSComctlLib.ProgressBar prg_3c0
   End
   Begin VB.TextBox txt_3c4
   End
   Begin VB.TextBox txt_3c8
   End
   Begin VB.TextBox txt_3cc
   End
   Begin VB.TextBox txt_3d0
   End
   Begin VB.TextBox txt_3d8
   End
   Begin VB.TextBox txt_3dc
   End
   Begin VB.TextBox txt_3e0
   End
   Begin VB.CheckBox chk_3e8
   End
   Begin VB.ComboBox cbo_3f0
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_3f8
   End
   Begin VB.CheckBox chk_400
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_404
   End
End
Attribute VB_Name = "frmMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMaster (Forms/Masters/frmMaster.frm)
' SQL/ADO Procs : 19 (Total Procedures in Binary: 90)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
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
Private mField_64 As Variant
Private mField_68 As Variant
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
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_a3ead0()
    Dim vVar_110 As Variant
    On Error GoTo ErrHandler
    mField_4c.MoveFirst
    mField_4c.Find "name = '" & dtp_31c.Value & "'"
    If mField_4c.EOF Then
        MsgBox "Invalid Type", 64, "Message"
    Else
        If "03'" = mField_4c!acc_type Then
            mField_90 = "select * from accgrp " & "where acc_type = '" & mField_4c!acc_type & "' " & _
                "order by name"
            Call OpenRecordset(mField_60, "select * from accgrp " & "where acc_type = '" & _
                mField_4c!acc_type & "' " & "order by name")
            CrystalReport1.Value = vVar_110
            mField_90 = "select * from AgentMst " & "order by name"
            Call OpenRecordset(mField_64, "select * from AgentMst " & "order by name")
            CrystalReport_3f8.Value = vVar_110
            Do
                Do
                    CrystalReport1.Value = vVar_110
                    CrystalReport_3f8.Value = vVar_110
                Loop
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "QueryData_a3ead0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a3faa0()
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport_3f8)) Then
        If mField_64.RecordCount > 0 Then
            mField_64.MoveFirst
        End If
        mField_64.Find "name = '" & CrystalReport_3f8.Value & "' "
        If mField_64.EOF Then
            MsgBox "Please Select Agent From List", 64, "Message"
            CrystalReport_3f8.Value = vVar_80
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a3faa0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a40060()
    Dim vVar_54 As Variant
    Dim vVar_84 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport1)) Then
        If mField_60.RecordCount > 0 Then
            mField_60.MoveFirst
        End If
        MsgBox "Please Select Group From List", 64, "Message"
        If Not (mField_60.RecordCount) Then
            CrystalReport_3f8.Value = vVar_54
            CrystalReport1.Value = vVar_84
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a40060", Err.Number, Err.Description)
End Sub

Private Sub QueryData_a40b30()
    Dim rs_30 As ADODB.Recordset
    mField_90 = "update comploc set mst_flag = '0'"
    Do
        mField_90 = "select * from comploc " & "where companyno = " & chk_3e8.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_90 = "select * from control"
                Call OpenRecordsetCon(0, "select * from control", gConTarget)
                mField_90 = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
                Call OpenRecordsetCon(mField_70, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                Call OpenRecordsetCon(0, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gCon)
                Call OpenRecordsetCon(mField_7c, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                mField_90 = "select * from accbom order by compon_code"
                Call OpenRecordsetCon(mField_80, "select * from accbom order by compon_code", gCon)
                Call OpenRecordsetCon(0, "select * from accbom order by compon_code", gConTarget)
                MsgBox "Please Assign Parent MANUALY To ", 0
                mField_90 = "select * from addr order by Acc_Code"
                Call OpenRecordsetCon(mField_70, "select * from addr order by Acc_Code", gConTarget)
                If 0 = "" Then
                    mField_90 = "select * from addr_ship order by Acc_Code"
                    Call OpenRecordsetCon(mField_70, "select * from addr_ship order by Acc_Code", gConTarget)
                End If
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_3e4, 0)
End Sub

Private Sub PrintReport_a49620(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_88 As Variant
    On Error GoTo ErrHandler
    If 0x1893170 = pArg1 Then
        If CrystalReport_3f8.Value <> 0 Then
            mField_90 = CrystalReport_3f8.Value
            mField_64.Requery
            CrystalReport_3f8.Value = vVar_88
            CrystalReport_3f8.ReportFileName = "AgentCode"
            CrystalReport_3f8.Value = vVar_88
        End If
        If CrystalReport1.Value <> 65535 Then
            mField_90 = CrystalReport1.Value
            mField_60.Requery
            CrystalReport1.Value = vVar_88
            CrystalReport1.ReportFileName = "grp_code"
            CrystalReport1.Value = vVar_88
        End If
    Else
        If "CBOAGENT" = UCase(0) Then
            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                mField_64.Requery
                CrystalReport_3f8.Value = vVar_88
            End If
            If "CBOGRPNAME" = UCase(mField_64) Then
                MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection" <> 6 Then
                    mField_60.Requery
                    CrystalReport1.Value = vVar_88
                    CrystalReport1.ReportFileName = "acc_type"
                Else
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                        If New Object <> 0 Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "PrintReport_a49620", Err.Number, Err.Description)
End Sub

Private Sub QueryData_a4b0c0()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_24 As String
    Dim vVar_70 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_90 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_3c.EOF Then
            If 0x4f2078 = rs_3c!mst_flag Then
            Else
                vVar_70.Value = 0
            End If
            rs_3c.MoveNext
        End If
    Loop
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from AccMst order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    mField_90 = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from AccBom " & "order by Parent_code,compon_code", gCon, adOpenDynamic, adLockOptimistic
    mField_90 = "select * from Acc_type Order By Acc_type"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from Acc_type Order By Acc_type", gCon, adOpenDynamic, adLockOptimistic
    mField_90 = "select * from item "
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from item ", gCon, adOpenDynamic, adLockOptimistic
    mField_90 = "select * from addons"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from addons", gCon, adOpenDynamic, adLockOptimistic
    rs_3c.MoveFirst
    dtp_318.Value = rs_3c
    mField_90 = "select * from AccGrp Order By Name"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select * from AccGrp Order By Name", gCon, adOpenDynamic, adLockOptimistic
    mField_90 = "select acc_code from eff"
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "select acc_code from eff", gCon, adOpenDynamic, adLockOptimistic
    Call Proc_00705d30()
    If gDbType = 0 Then
        mField_90 = "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) " & _
            "from accmst " & "where  grp_flag <> 'Y'"
    Else
        mField_90 = "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
            "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
            "from accmst " & "where grp_flag <> 'Y' "
    End If
    Call OpenRecordsetCon(mField_5c, "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
        "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
        "from accmst " & "where grp_flag <> 'Y' ", gCon)
    txt_3e0.Text = Format(mField_5c.Fields(0), "######0.00")
    If mField_5c.Fields(1) >= "######0.00" Then
    Else
        txt_3d8.Text = Format(("######0.00" - mField_5c.Fields(1)), "##,##,##0.00  Cr")
    End If
    If mField_5c.Fields(1) = mField_5c.Fields(0) Then
        txt_3d8.Text = ""
    End If
    sVar_24 = "11100000001"
    Call Proc_00706fc0()
    mField_d0 = "INQ."
    ctl_3ec.Value = 0
    Call Proc_00705630()
    mField_9c = "11100000001"
    mField_a0 = "11100000001"
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "QueryData_a4b0c0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a4da40()
    On Error GoTo ErrHandler
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & Trim(0) & "'"
    mField_9c = 0
    mField_a0 = 0
    txt_3d0.Text = mField_a0
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a4da40", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a4f4f0()
    On Error GoTo ErrHandler
    mField_9c = 0
    If 0 <> "COMPANY NAME" Then
        mField_a0 = 0
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "acc_code = '" & Trim(0) & "'"
    If Not mRsCheck.EOF Then
    Else
        Call Proc_00705d30()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a4f4f0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_a50410()
    Dim rs_1c As ADODB.Recordset
    mField_90 = "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_314) & "%'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_314) & _
        "%'", gCon, adOpenKeyset, adLockOptimistic
End Sub

Private Sub Proc_00a50a80()
    Dim rs_1c As ADODB.Recordset
    Dim vVar_34 As Variant
    Dim vVar_94 As Variant
    If Not ("" = Trim(cbo_314)) Then
        If mField_d0 = 0x4f52a8 Then
            If gDbType = 0 Then
                mField_90 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_314) & "'"
            Else
                mField_90 = vVar_34 & "where upper(name) = '" & UCase(cbo_314) & "'"
            End If
            Set rs_1c = New ADODB.Recordset
            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        Else
        End If
        If mField_d0 = "Edit" Then
            If gDbType = 0 Then
                mField_90 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_314) & "' " & _
                    "  and acc_code <> '" & vVar_94 & "'"
            Else
                mField_90 = vVar_34 & "where upper(name) = '" & UCase(cbo_314) & "' " & _
                    "  and acc_code <> '" & vVar_94 & "'"
            End If
            Set rs_1c = New ADODB.Recordset
            MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
        End If
    End If
End Sub

Public Sub Create_View_List()
    Dim sVar_24 As String
    Dim sVar_28 As String
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    sVar_28 = 0
    sVar_24 = 0
    Call RebuildAccountHierarchy()
    sVar_30 = "Create View List"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00a527d0()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a527d0", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_a52e30()
    Dim rs_48 As ADODB.Recordset
    On Error GoTo ErrHandler
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    mField_90 = "select * from addr " & "where acc_code = '" & "'"
    Set rs_48 = New ADODB.Recordset
    mField_90 = "select * from addr_ship " & "where acc_code = '" & "'"
    Set rs_48 = New ADODB.Recordset
    rs_48.AddNew
    rs_48!acc_code = mRsCheck!acc_code
    rs_48!address_1 = cbo_32c.Text
    rs_48!address_2 = cbo_3b4.Text
    rs_48!address_3 = cbo_3b0.Text
    rs_48!City = cbo_3ac.Text
    rs_48!Pin = cbo_3a4.Text
    rs_48!State = cbo_3a8.Text
    rs_48!phone_1 = cbo_3a0.Text
    rs_48!phone_2 = cbo_39c.Text
    rs_48!mobile_no = cbo_394.Text
    rs_48!0x4fecf4 = cbo_398.Text
    rs_48!Email = cbo_390.Text
    rs_48!cst_no = cbo_350.Text
    rs_48!tin_no = cbo_30c.Text
    rs_48!sst_no = cbo_354.Text
    rs_48!pan_no = cbo_35c.Text
    rs_48!ecc_no = cbo_358.Text
    rs_48!exc_range = cbo_334.Text
    rs_48!exc_division = cbo_330.Text
    rs_48!exc_coll = cbo_320.Text
    rs_48!cont_pers = cbo_338.Text
    rs_48!cont_phone1 = cbo_33c.Text
    rs_48!cont_phone2 = cbo_340.Text
    rs_48!CONT_FAX = cbo_344.Text
    rs_48!cont_mobile = cbo_348.Text
    rs_48!cont_email = cbo_34c.Text
    rs_48!cr_day = CStr(Val(cbo_328.Text))
    rs_48!cr_amt = CStr(Val(cbo_324.Text))
    rs_48.Update
    If "" <> Trim(cbo_364) Then
        rs_48.AddNew
        rs_48!acc_code = mRsCheck!acc_code
        rs_48!address_1 = cbo_38c.Text
        rs_48!address_2 = cbo_388.Text
        rs_48!address_3 = cbo_384.Text
        rs_48!City = cbo_380.Text
        rs_48!Pin = cbo_378.Text
        rs_48!State = cbo_37c.Text
        rs_48!phone_1 = cbo_374.Text
        rs_48!phone_2 = cbo_370.Text
        rs_48!mobile_no = cbo_368.Text
        rs_48!0x4fecf4 = cbo_36c.Text
        rs_48!Email = cbo_364.Text
        rs_48.Update
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "AddRecord_a52e30", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_10c As Variant
    Dim vVar_40 As Variant
    Dim vVar_7c As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    txt_3d0.Text = mField_a0
    Me = vVar_40
    Me = "select * from addr " & "where acc_code = '" & vVar_40 & "'"
    Set rs_3c = New ADODB.Recordset
    mField_44.Open mField_90, 12, adOpenDynamic, adLockOptimistic
    Me = "select * from addr_ship " & "where acc_code = '" & vVar_40 & "'"
    Set rs_3c = New ADODB.Recordset
    mField_48.Open mField_90, 60, adOpenDynamic, adLockOptimistic
    cbo_310.Text = Format(Val(vVar_40), "########0.00")
    dtp_318.Value = IIf("C" = vVar_40, "Debit", "Credit")
    dtp_318.Text = cbo_314.Text
    prg_3c0.Text = cbo_314.Text
    mField_4c.MoveFirst
    mField_4c.Find "acc_type = '" & prg_3c0 & "'"
    If Not mField_4c.EOF Then
        dtp_31c.Value = prg_3c0
    End If
    Me = "select * from accgrp " & "where acc_type = '" & prg_3c0 & "' " & "order by name"
    Call OpenRecordset("select * from accgrp " & "where acc_type = '" & prg_3c0 & "' " & _
        "order by name", "select * from accgrp " & "where acc_type = '" & prg_3c0 & "' " & "order by name")
    CrystalReport1.Value = vVar_10c
    CrystalReport1.ReportFileName = "grp_code"
    If mField_60.RecordCount > 0 Then
        mField_60.MoveFirst
    End If
    mField_60.Find "grp_code = '" & prg_3c0 & "' "
    If Not mField_60.EOF Then
        CrystalReport1.Value = vVar_7c
    Else
        CrystalReport1.Value = vVar_10c
    End If
    CrystalReport1.Value = vVar_10c
    Me = "select * from AgentMst " & "order by name"
    Call OpenRecordset("select * from AgentMst " & "order by name", "select * from AgentMst " & "order by name")
    CrystalReport_3f8.Value = vVar_10c
    CrystalReport_3f8.ReportFileName = "AgentCode"
    If mField_64.RecordCount > 0 Then
        mField_64.MoveFirst
    End If
    mField_64.Find "AgentCode = " & CStr(Val(prg_3c0))
    If Not mField_64.EOF Then
        CrystalReport_3f8.Value = vVar_7c
    Else
        CrystalReport_3f8.Value = vVar_10c
    End If
    CrystalReport_3f8.Value = vVar_10c
    CrystalReport1.Value = vVar_10c
    CrystalReport_3f8.Value = vVar_10c
    cbo_32c.Text = prg_3c0
    cbo_3b4.Text = prg_3c0
    cbo_3b0.Text = prg_3c0
    cbo_3ac.Text = prg_3c0
    cbo_3a4.Text = prg_3c0
    cbo_3a8.Text = prg_3c0
    cbo_3a0.Text = prg_3c0
    cbo_39c.Text = prg_3c0
    cbo_394.Text = prg_3c0
    cbo_398.Text = prg_3c0
    cbo_390.Text = prg_3c0
    cbo_350.Text = prg_3c0
    cbo_30c.Text = prg_3c0
    cbo_354.Text = prg_3c0
    cbo_35c.Text = prg_3c0
    cbo_358.Text = prg_3c0
    cbo_334.Text = prg_3c0
    cbo_330.Text = prg_3c0
    cbo_320.Text = prg_3c0
    cbo_338.Text = prg_3c0
    cbo_33c.Text = prg_3c0
    cbo_340.Text = prg_3c0
    cbo_344.Text = prg_3c0
    cbo_348.Text = prg_3c0
    cbo_34c.Text = prg_3c0
    cbo_328.Text = CStr(Val(prg_3c0))
    cbo_324.Text = CStr(Val(prg_3c0))
    cbo_38c.Text = prg_3c0
    cbo_388.Text = prg_3c0
    cbo_384.Text = prg_3c0
    cbo_380.Text = prg_3c0
    cbo_378.Text = prg_3c0
    cbo_37c.Text = prg_3c0
    cbo_374.Text = prg_3c0
    cbo_370.Text = prg_3c0
    cbo_368.Text = prg_3c0
    cbo_36c.Text = prg_3c0
    cbo_364.Text = prg_3c0
    If "Customer" = Trim(dtp_31c.Value) Then
        ctl_3ec.Value = -1
    Else
        ctl_3ec.Value = 0
    End If
    If mField_64.RecordCount <> 94 Then
    Else
        sVar_30 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00a649a0()
    Dim sVar_2c As String
    Dim vVar_44 As Variant
    On Error GoTo ErrHandler
    If "" = Trim(mField_9c) Then
        MsgBox "Please First Select Group", 64, "Message"
    End If
    ctl_3ec.Value = "Message"
    ctl_3ec.Value = -1
    ctl_3ec.WindowTitle = 0
    mField_9c = 0
    mField_a0 = 0
    mField_9c = 0
    mField_a0 = 0
    MsgBox "Account link with addons (PURCHASE). . . Can't be a Group", 64, "Restriction"
    mField_54.Find "acc_code_sl = '" & mRsCheck!acc_code & "'"
    If Not mField_54.EOF Then
        MsgBox "Account link with addons (SALES). . . Can't be a Group", 64, "Restriction"
    Else
        sVar_2c = "00011000001"
        Call Proc_00706fc0()
        Call Proc_00705d30()
        mField_d0 = 0x4f52a8
        sVar_2c = "ACCMST"
        mField_a8 = cbo_314.Text
        If cbo_314.Text = "A000000001" Then
            dtp_318.Value = dtp_318
        Else
            If cbo_314.Text = "A000000002" Then
                dtp_318.Value = dtp_318
            Else
                If cbo_314.Text = "A000000003" Then
                    ctl_3ec.Value = 11
                Else
                    If cbo_314.Text = "A000000004" Then
                        ctl_3ec.Value = 11
                    End If
                End If
            End If
        End If
        mField_4c.MoveFirst
    End If
    dtp_31c.Value = dtp_31c
    Call Proc_00705630()
    cbo_314.Text = "New Account"
    vVar_44.AddItem vVar_44
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a649a0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a67740()
    Dim sVar_28 As String
    Dim vVar_40 As Variant
    On Error GoTo ErrHandler
    ctl_3ec.Value = 0
    ctl_3ec.Value = -1
    ctl_3ec.WindowTitle = 0
    If Not ("" = Trim(cbo_314)) Then
        If "Y" = mRsCheck!sys_flag Then
            MsgBox "You Can't Edit System Group", 64, "Group Not Deleted"
        Else
            sVar_28 = "00011000001"
            Call Proc_00706fc0()
            mField_d0 = "Edit"
            Call Proc_00705630()
            If 0 = "A000000001" Then
            Else
                If 0 = "A000000002" Then
                Else
                    If 0 = "A000000003" Then
                        ctl_3ec.Value = 11
                    Else
                        If 0 = "A000000004" Then
                            ctl_3ec.Value = 11
                        End If
                    End If
                End If
            End If
            mField_4c.MoveFirst
        End If
        dtp_31c.Value = dtp_31c
        ctl_3ec.Value = 11
        cbo_314.AddItem vVar_40
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a67740", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a68c80()
    Dim rs_24 As ADODB.Recordset
    Dim vVar_b0 As Variant
    On Error GoTo ErrHandler
    Do
        Do
            MsgBox "Account link with item . . . can't delete", 64, "Restriction"
        Loop
    Loop
    Do
        MsgBox "Account has transaction . . . can't delete", 64, "Restriction"
    Loop
    mField_90 = "select * from eff " & "where acc_code = '" & mField_a8 & "'"
    Set rs_24 = New ADODB.Recordset
    MsgBox "Can't Delete . . . Account has Transaction", 0
    If "Y" = "Can't Delete . . . Account has Transaction" Then
    Else
        If 0 <> "Can't Delete . . . Account has Transaction" Then
            MsgBox "Please First Delete Opening Balance", 64, "Message"
        Else
            MsgBox "Do You Want To Delete Current Record " & "Please First Delete Opening Balance" & _
                "Account Name :  " & vVar_b0, 36, "Confirmation"
            If MsgBox "Do You Want To Delete Current Record " & "Please First Delete Opening Balance" & "Account Name :  " & vVar_b0, 36, "Confirmation" = 7 Then
                mField_9c = mField_a8
                If "Y" = 0 Then
                    MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                Else
                    mField_9c = "You Can't Delete System Group"
                    Call Proc_00705d30()
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a68c80", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_a6b1b0()
    Dim rs_48 As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_7c As Variant
    On Error GoTo ErrHandler
    If "" = Trim(cbo_314) Then
        MsgBox "Invalid A/c Name", 64, "Message"
    End If
    ctl_3ec.Value = "Invalid A/c Name"
    ctl_3ec.Value = -1
    If mField_d0 = 0x4f52a8 Then
        If gDbType = 0 Then
            mField_90 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_314) & "'"
        Else
            mField_90 = vVar_7c & "where upper(name) = '" & UCase(cbo_314) & "'"
        End If
        Set rs_48 = New ADODB.Recordset
        rs_48.Open vVar_7c & "where upper(name) = '" & UCase(cbo_314) & "'", gCon, adOpenDynamic, adLockOptimistic
        mRsCheck.AddNew
        mRsCheck!acc_code = mField_a8
        mRsCheck!0x4f321c = 0
        mRsAux.AddNew
        mRsAux!parent_code = mField_9c
        mRsAux!compon_code = mField_a8
        mRsAux.Find "parent_code = '" & mField_9c & "'"
        mRsAux.Find "compon_code = '" & mField_a8 & "'"
        mRs!no_1 = Val(Right(mField_a8, 9))
        mRsCheck.Find "acc_code = '" & rs_48!compon_code & "'"
        mField_cc = mField_d0
        mField_d0 = "INQ."
    End If
    If "INQ." = "Edit" Then
        If "" = Trim(cbo_314) Then
            MsgBox "Blank Account Name Not Perimited", 64, "Message"
            cbo_314.AddItem mshf_404
            MsgBox "Duplicate Name Found In Master....", 64, "Duplicate Entry"
            ctl_3ec.WindowTitle = 0
        Else
            mField_90 = mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_314) & "' " & _
                "  and acc_code <> '" & mRsCheck!acc_code & "'"
            Set rs_48 = New ADODB.Recordset
            rs_48.Open mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_314) & "' " & _
                "  and acc_code <> '" & mRsCheck!acc_code & "'", gCon, adOpenDynamic, adLockOptimistic
            If rs_48.EOF = mRsTemp Then
                gCon.BeginTrans
            End If
        End If
        mField_cc = mField_d0
        Call Proc_00705630()
        sVar_30 = "11100000001"
        Call Proc_00706fc0()
        mField_d0 = "INQ."
        gCon.CommitTrans
        MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
        ctl_3ec.WindowTitle = 0
        cbo_314.AddItem ctl_3ec
    Else
        If gDbType = 0 Then
            mField_90 = "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & _
                "where grp_flag <> 'Y' "
        Else
            mField_90 = "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
                "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
                "from accmst " & "where grp_flag <> 'Y' "
        End If
        Call OpenRecordsetCon(mField_5c, "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
            "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
            "from accmst " & "where grp_flag <> 'Y' ", gCon)
        txt_3e0.Text = Format(mField_5c.Fields(0), "######0.00")
        If mField_5c.Fields(1) >= "######0.00" Then
        Else
            txt_3d8.Text = Format(("######0.00" - mField_5c.Fields(1)), "##,##,##0.00  Cr")
        End If
        If mField_5c.Fields(1) = mField_5c.Fields(0) Then
            txt_3d8.Text = ""
        End If
        If rs_48 <> 0 Then
            Call Proc_00717960()
        Else
            Call Proc_0070dd40(ctl_3e4, 0)
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "AddRecord_a6b1b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a6ecf0()
    On Error GoTo ErrHandler
    txt_3dc.Text = Format(((mField_c0 + 0) + 0), "##,##,##,##0.00")
    txt_3e0.Text = Format(((mField_b8 + 0) + 0), "##,##,##,##0.00")
    txt_3d8.Text = ((Format(((mField_b8 + 0) + 0), "##,##,##,##0.00") + " ") + IIf(0, 0x51f3f4, 0x51f400))
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster", "Proc_00a6ecf0", Err.Number, Err.Description)
End Sub
