VERSION 5.00
Begin VB.Form frmMasterCom
   Caption         =   "frmMasterCom"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.ComboBox cbo_31c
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
   Begin VB.ComboBox cbo_360
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_368
   End
   Begin VB.ComboBox cbo_acc_code
   End
   Begin VB.ComboBox cbo_370
   End
   Begin MSComCtl2.DTPicker dtp_acc_code
   End
   Begin MSComCtl2.DTPicker dtp_Name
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
   Begin VB.ComboBox cbo_3b8
   End
   Begin VB.ComboBox cbo_3bc
   End
   Begin VB.ComboBox cbo_3c4
   End
   Begin VB.ComboBox cbo_3c8
   End
   Begin VB.ComboBox cbo_3cc
   End
   Begin VB.TextBox txt_3d4
   End
   Begin VB.TextBox txt_3d8
   End
   Begin VB.TextBox txt_3dc
   End
   Begin VB.TextBox txt_3e0
   End
   Begin MSComctlLib.ProgressBar prg_3e4
   End
   Begin VB.TextBox txt_3e8
   End
   Begin VB.TextBox txt_3f0
   End
   Begin VB.TextBox txt_3f4
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.CheckBox chk_3fc
   End
   Begin VB.ComboBox cbo_404
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_40c
   End
   Begin Crystal.CrystalReport CrystalReport_410
   End
   Begin VB.CheckBox chk_418
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_41c
   End
End
Attribute VB_Name = "frmMasterCom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMasterCom (Forms/Masters/frmMasterCom.frm)
' SQL/ADO Procs : 20 (Total Procedures in Binary: 97)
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
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_f0 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_10e9920()
    Dim vVar_108 As Variant
    mField_64.MoveFirst
    mField_64.Find "name = '" & dtp_Name.Value & "'"
    If mField_64.EOF Then
        MsgBox "Invalid Type", 64, "Message"
    Else
        If "03'" = mField_64!acc_type Then
            mField_b0 = "select * from accgrp " & "where acc_type = '" & mField_64!acc_type & "' " & _
                "order by name"
            Call OpenRecordset(mField_78, "select * from accgrp " & "where acc_type = '" & _
                mField_64!acc_type & "' " & "order by name")
            CrystalReport1.Value = vVar_108
            mField_b0 = "select * from AgentMst " & "order by name"
            Call OpenRecordset(mField_7c, "select * from AgentMst " & "order by name")
            CrystalReport_40c.Value = vVar_108
        Else
            CrystalReport1.Value = vVar_108
            CrystalReport_40c.Value = vVar_108
        End If
    End If
End Sub

Private Sub Proc_010ea7c0()
    Dim vVar_78 As Variant
    If Not ("" = Trim(CrystalReport_40c)) Then
        If mField_7c.RecordCount > 0 Then
            mField_7c.MoveFirst
        End If
        mField_7c.Find "name = '" & CrystalReport_40c.Value & "' "
        If mField_7c.EOF Then
            MsgBox "Please Select Agent From List", 64, "Message"
            CrystalReport_40c.Value = vVar_78
        End If
    End If
End Sub

Private Sub Proc_010edd70()
    Dim vVar_4c As Variant
    Dim vVar_84 As Variant
    If Not ("" = Trim(CrystalReport1)) Then
        If Not (mField_78.RecordCount) Then
            mField_78.MoveFirst
        End If
        MsgBox "Please Select Group From List", 64, "Message"
        If Not (mField_78.RecordCount) Then
            CrystalReport_40c.Value = vVar_4c
            CrystalReport1.Value = vVar_84
        End If
    End If
End Sub

Private Sub QueryData_10ee700()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_114 As Variant
    mField_b0 = "update comploc set mst_flag = '0'"
    Do
        mField_b0 = "select * from comploc " & "where companyno = " & chk_3fc.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_b0 = "select * from control"
                Call OpenRecordsetCon(mField_94, "select * from control", gConTarget)
                mField_b0 = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                Call OpenRecordsetCon(mField_98, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gCon)
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                mField_b0 = "select * from accbom order by compon_code"
                Call OpenRecordsetCon(mField_a0, "select * from accbom order by compon_code", gCon)
                Call OpenRecordsetCon(mField_a4, "select * from accbom order by compon_code", gConTarget)
                mField_b0 = "select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode", gConTarget)
                mField_b0 = "select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code"
                Call OpenRecordsetCon(mField_84, "select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code", gConTarget)
                If "" <> Trim(CrystalReport1.Value) Then
                    MsgBox "No Group Found . . . " & vbCrLf & vVar_114 & "\dbf\" & chk_3fc.Value & "'" & _
                        chk_3fc.Value, 0
                Else
                End If
                If "" <> Trim(CrystalReport_40c.Value) Then
                    Do
                        Do
                            MsgBox "", 0
                        Loop
                    Loop
                End If
            Loop
        Loop
        MsgBox "Please Assign Parent MANUALY To ", 0
        mField_b0 = "select * from addr order by Acc_Code"
        Call OpenRecordsetCon(mField_90, "select * from addr order by Acc_Code", gConTarget)
        mField_b0 = "select * from addr_ship order by Acc_Code"
        Call OpenRecordsetCon(mField_90, "select * from addr_ship order by Acc_Code", gConTarget)
    Loop
    Call Proc_0070dd40(ctl_310, 0)
End Sub

Private Sub QueryData_10f7fb0()
    Dim rs_30 As ADODB.Recordset
    Do
        mField_b0 = "select * from comploc " & "where companyno = " & chk_3fc.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_b0 = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                Call OpenRecordsetCon(mField_98, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gCon)
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                mField_b0 = "select * from addr order by Acc_Code"
                Call OpenRecordsetCon(rs_30, "select * from addr order by Acc_Code", gConTarget)
                mField_b0 = "select * from addr_ship order by Acc_Code"
                Call OpenRecordsetCon(rs_30, "select * from addr_ship order by Acc_Code", gConTarget)
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_310, 0)
End Sub

Private Sub PrintReport_10feed0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_40 As Variant
    Dim vVar_80 As Variant
    If 0x1893170 = pArg1 Then
        If CrystalReport_40c.Value <> 0 Then
            mField_b0 = CrystalReport_40c.Value
            mField_7c.Requery
            CrystalReport_40c.Value = vVar_80
            CrystalReport_40c.ReportFileName = "AgentCode"
            CrystalReport_40c.Value = vVar_80
        End If
        If CrystalReport1.Value <> 65535 Then
            mField_b0 = CrystalReport1.Value
            mField_78.Requery
            CrystalReport1.Value = vVar_80
            CrystalReport1.ReportFileName = "grp_code"
            CrystalReport1.Value = vVar_80
        End If
    Else
        If "CBOAGENT" = UCase(0) Then
            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                mField_7c.Requery
                CrystalReport_40c.Value = vVar_80
            End If
            If "CBOGRPNAME" = UCase(mField_7c) Then
                MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection" <> 6 Then
                    mField_78.Requery
                    CrystalReport1.Value = vVar_80
                    CrystalReport1.ReportFileName = "acc_type"
                Else
                    If pArg2 = 4 Then
                        If pArg1 <> 0 Then
                            CrystalReport_410.Value = vVar_40
                            cbo_acc_code.Text = ""
                            CrystalReport_410.Value = vVar_80
                        End If
                        Call Proc_007074d0()
                        If CrystalReport_410 <> 0 Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Public Sub Form_Load()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_48 As Variant
    Dim vVar_64 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_b4 As Variant
    Dim vVar_c8 As Variant
    Dim vVar_d0 As Variant
    Dim vVar_d8 As Variant
    Call Proc_00703b80()
    Me = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_40 = New ADODB.Recordset
    mField_88.Open mField_b0, rs_40, Me, 0
    Do
        If Not mField_88.EOF Then
            If 0x4f2078 = 0 Then
                mField_ac.Value = -1
            Else
                mField_ac.Value = 0
            End If
            mField_88.MoveNext
        End If
    Loop
    Set rs_40 = New ADODB.Recordset
    mRs.Open "select * from control order by prog_name", 10, vVar_a4, vVar_b4
    Me = "select * from AccMst order by acc_code"
    Set rs_40 = New ADODB.Recordset
    mRsTemp.Open mField_b0, 10, vVar_48, vVar_64
    CrystalReport_410.Value = vVar_c8
    CrystalReport_410.ReportFileName = "Acc_Code"
    Me = "select * from addr order by acc_code"
    Set rs_40 = New ADODB.Recordset
    mField_58.Open mField_b0, vVar_d0, vVar_c8, "name"
    Me = "select * from Addr_ship order by acc_code"
    Set rs_40 = New ADODB.Recordset
    mField_60.Open mField_b0, 13, vVar_64, vVar_64
    Set rs_40 = New ADODB.Recordset
    mRsCheck.Open "select * from AccMst order by Acc_code", -28, adOpenDynamic, adLockOptimistic
    Set rs_40 = New ADODB.Recordset
    Me = "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  order by Acc_code "
    mField_48.Open mField_b0, 4, adOpenDynamic, adLockOptimistic
    Set rs_40 = New ADODB.Recordset
    Me = "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  " & _
        "  and a.grp_flag = 'Y' " & "order by Acc_code "
    mField_4c.Open mField_b0, 36, adOpenDynamic, adLockOptimistic
    Set rs_40 = New ADODB.Recordset
    Me = "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  " & _
        "  and a.grp_flag <> 'Y' " & "order by Acc_code "
    mSql.Open mField_b0, 68, adOpenDynamic, adLockOptimistic
    Me = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_40 = New ADODB.Recordset
    mRsAux.Open mField_b0, 100, adOpenDynamic, adLockOptimistic
    Me = "select * from Acc_type Order By Acc_type"
    Set rs_40 = New ADODB.Recordset
    mField_64.Open mField_b0, 132, adOpenDynamic, adLockOptimistic
    Me = "select * from AccGrp Order By Name"
    Set rs_40 = New ADODB.Recordset
    mField_78.Open mField_b0, 164, adOpenDynamic, adLockOptimistic
    Me = "select * from item "
    Set rs_40 = New ADODB.Recordset
    mField_68.Open mField_b0, 196, adOpenDynamic, adLockOptimistic
    Me = "select * from addons"
    Set rs_40 = New ADODB.Recordset
    mField_6c.Open mField_b0, 228, adOpenDynamic, adLockOptimistic
    mField_64.MoveFirst
    Do
        If Not mField_64.EOF Then
            mField_64.MoveNext
        End If
    Loop
    dtp_acc_code.Value = 10
    Me = "select acc_code from eff"
    Set rs_40 = New ADODB.Recordset
    mField_70.Open mField_b0, vVar_d8, adOpenDynamic, adLockOptimistic
    Call Proc_00705d30()
    Me = "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & _
        "where grp_flag <> 'Y' "
    Me = "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
        "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
        "from accmst " & "where grp_flag <> 'Y' "
    Call OpenRecordsetCon("select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
        "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
        "from accmst " & _
        "where grp_flag <> 'Y' ", "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
        "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
        "from accmst " & "where grp_flag <> 'Y' ", gCon)
    txt_Name.Text = Format(0, "######0.00")
    txt_3f4.Text = Format(0, "######0.00")
    If vVar_64 >= 0 Then
        txt_3f0.Text = Format((0 - vVar_64), "##,##,##0.00  Db")
    Else
        txt_3f0.Text = Format((0 - vVar_64), "##,##,##0.00  Cr")
    End If
    If vVar_64 = 0 Then
        txt_3f0.Text = ""
    End If
    sVar_28 = "11100000001"
    Call Proc_00706fc0()
    Me = "INQ."
    ctl_400.Value = 0
    Call Proc_00705630()
    Do
        If "11100000001" <> cbo_acc_code.Text Then
            Me = "11100000001"
        Else
        End If
    Loop
    sVar_34 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01105530()
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & Trim(0) & "'"
    mField_bc = 0
    mField_c0 = 0
    txt_3e8.Text = mField_c0
End Sub

Private Sub Proc_01106c40()
    mField_bc = 0
    If 0 <> "COMPANY NAME" Then
        mField_c0 = 0
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "acc_code = '" & Trim(0) & "'"
    If Not mRsCheck.EOF Then
    Else
        Call Proc_00705d30()
    End If
End Sub

Private Sub QueryData_11075c0()
    Dim rs_1c As ADODB.Recordset
    mField_b0 = "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_acc_code) & "%'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_acc_code) & _
        "%'", gCon, adOpenKeyset, adLockOptimistic
End Sub

Private Sub Proc_01107c30()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_48 As Variant
    Dim vVar_a8 As Variant
    If Not ("" = Trim(cbo_acc_code)) Then
        If mField_fc = 0x4f52a8 Then
            If gDbType = 0 Then
                mField_b0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_acc_code) & "'"
            Else
                mField_b0 = vVar_48 & "where upper(name) = '" & UCase(cbo_acc_code) & "'"
            End If
            Set rs_30 = New ADODB.Recordset
            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        Else
        End If
        If mField_fc = "Edit" Then
            If gDbType = 0 Then
                mField_b0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_acc_code) & "' " & _
                    "  and acc_code <> '" & vVar_a8 & "'"
            Else
                mField_b0 = vVar_48 & "where upper(name) = '" & UCase(cbo_acc_code) & "' " & _
                    "  and acc_code <> '" & vVar_a8 & "'"
            End If
            Set rs_30 = New ADODB.Recordset
            MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
        End If
    End If
End Sub

Public Sub Create_View_List()
    Dim sVar_24 As String
    Dim sVar_28 As String
    Dim sVar_30 As String
    sVar_28 = 0
    sVar_24 = 0
    Call RebuildAccountHierarchy()
    sVar_30 = "Create View List"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01109860()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
End Sub

Private Sub AddRecord_1109d50()
    Dim rs_3c As ADODB.Recordset
    Dim vVar_78 As Variant
    mField_d8 = vVar_78
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    mField_b0 = "select * from addr " & "where acc_code = '" & (-1 * 0) & "'"
    Set rs_3c = New ADODB.Recordset
    mField_b0 = "select * from addr_ship " & "where acc_code = '" & (-1 * 0) & "'"
    Set rs_3c = New ADODB.Recordset
    rs_3c.AddNew
    rs_3c!acc_code = mRsCheck!acc_code
    rs_3c!address_1 = cbo_38c.Text
    rs_3c!address_2 = cbo_3cc.Text
    rs_3c!address_3 = cbo_324.Text
    rs_3c!City = cbo_328.Text
    rs_3c!Pin = cbo_330.Text
    rs_3c!State = cbo_32c.Text
    rs_3c!phone_1 = cbo_334.Text
    rs_3c!phone_2 = cbo_3c8.Text
    rs_3c!mobile_no = cbo_33c.Text
    rs_3c!0x4fecf4 = cbo_338.Text
    rs_3c!Email = cbo_340.Text
    rs_3c!cst_no = cbo_3b0.Text
    rs_3c!tin_no = cbo_320.Text
    rs_3c!sst_no = cbo_3b4.Text
    rs_3c!pan_no = cbo_3bc.Text
    rs_3c!ecc_no = cbo_3b8.Text
    rs_3c!exc_range = cbo_394.Text
    rs_3c!exc_division = cbo_390.Text
    rs_3c!exc_coll = cbo_380.Text
    rs_3c!tds_rate = Val(cbo_37c.Text)
    rs_3c!cont_pers = cbo_398.Text
    rs_3c!cont_phone1 = cbo_39c.Text
    rs_3c!cont_phone2 = cbo_3a0.Text
    rs_3c!CONT_FAX = cbo_3a4.Text
    rs_3c!cont_mobile = cbo_3a8.Text
    rs_3c!cont_email = cbo_3ac.Text
    rs_3c!cr_day = CStr(Val(cbo_388.Text))
    rs_3c!cr_amt = CStr(Val(cbo_384.Text))
    rs_3c.Update
    If Not (mField_58.RecordCount) Then
        mField_58.MoveFirst
        mField_58.Find "Acc_code = '" & mField_f0 & "'"
        If mField_58.EOF Then
            mField_58.AddNew
        End If
    End If
    mField_58!acc_code = mField_f0
    mField_58!address_1 = cbo_38c.Text
    mField_58!address_2 = cbo_3cc.Text
    mField_58!address_3 = cbo_324.Text
    mField_58!City = cbo_328.Text
    mField_58!Pin = cbo_330.Text
    mField_58!State = cbo_32c.Text
    mField_58!phone_1 = cbo_334.Text
    mField_58!phone_2 = cbo_3c8.Text
    mField_58!mobile_no = cbo_33c.Text
    mField_58!0x4fecf4 = cbo_338.Text
    mField_58!Email = cbo_340.Text
    mField_58!cst_no = cbo_3b0.Text
    mField_58!sst_no = cbo_3b4.Text
    mField_58!pan_no = cbo_3bc.Text
    mField_58!ecc_no = cbo_3b8.Text
    mField_58!exc_range = cbo_394.Text
    mField_58!exc_division = cbo_390.Text
    mField_58!exc_coll = cbo_380.Text
    mField_58!tds_rate = Val(cbo_37c.Text)
    mField_58!cont_pers = cbo_398.Text
    mField_58!cont_phone1 = cbo_39c.Text
    mField_58!cont_phone2 = cbo_3a0.Text
    mField_58!CONT_FAX = cbo_3a4.Text
    mField_58!cont_mobile = cbo_3a8.Text
    mField_58!cont_email = cbo_3ac.Text
    mField_58!cr_day = CStr(Val(cbo_388.Text))
    mField_58!cr_amt = CStr(Val(cbo_384.Text))
    mField_58.Update
    rs_3c.AddNew
    rs_3c!address_1 = cbo_384.Text
    rs_3c!address_2 = cbo_348.Text
    rs_3c!address_3 = cbo_34c.Text
    rs_3c!City = cbo_350.Text
    rs_3c!Pin = cbo_358.Text
    rs_3c!State = cbo_354.Text
    rs_3c!phone_1 = cbo_35c.Text
    rs_3c!phone_2 = cbo_3c4.Text
    rs_3c!mobile_no = cbo_364.Text
    rs_3c!0x4fecf4 = cbo_360.Text
    rs_3c!Email = cbo_368.Text
    If Not (mField_58.RecordCount) Then
        mField_60.Find "Acc_code = '" & mField_f0 & "'"
        If mField_60.EOF Then
            mField_60.AddNew
        End If
    End If
    mField_60!acc_code = mField_f0
    mField_60!address_1 = cbo_344.Text
    mField_60!address_2 = cbo_348.Text
    mField_60!address_3 = cbo_34c.Text
    mField_60!City = cbo_350.Text
    mField_60!Pin = cbo_358.Text
    mField_60!State = cbo_354.Text
    mField_60!phone_1 = cbo_35c.Text
    mField_60!phone_2 = cbo_3c4.Text
    mField_60!mobile_no = cbo_364.Text
    mField_60!0x4fecf4 = cbo_360.Text
    mField_60!Email = cbo_368.Text
    mField_60.Update
End Sub

Public Sub Data_Assign()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_10c As Variant
    Dim vVar_198 As Variant
    Dim vVar_40 As Variant
    Dim vVar_58 As Variant
    Call Proc_00705d30()
    txt_3e8.Text = mField_c0
    Me = vVar_40
    Me = "select * from addr " & "where acc_code = '" & vVar_40 & "'"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_b0, 28, adOpenDynamic, adLockOptimistic
    Me = "select * from addr_ship " & "where acc_code = '" & vVar_40 & "'"
    Set rs_3c = New ADODB.Recordset
    mField_5c.Open mField_b0, 76, adOpenDynamic, adLockOptimistic
    cbo_370.Text = Format(Val(vVar_40), "########0.00")
    dtp_acc_code.Value = IIf("C" = vVar_40, "Debit", "Credit")
    dtp_acc_code.Text = cbo_acc_code.Text
    prg_3e4.Text = cbo_acc_code.Text
    mField_64.MoveFirst
    mField_64.Find "acc_type = '" & prg_3e4 & "'"
    If Not mField_64.EOF Then
        dtp_Name.Value = prg_3e4
    End If
    If "03'" = vVar_58 Then
        Me = "select * from accgrp " & "where acc_type = '" & prg_3e4 & "' " & "order by name"
        Call OpenRecordset("select * from accgrp " & "where acc_type = '" & prg_3e4 & "' " & _
            "order by name", "select * from accgrp " & "where acc_type = '" & prg_3e4 & "' " & _
            "order by name")
        CrystalReport1.Value = vVar_10c
        CrystalReport1.ReportFileName = "grp_code"
        If mField_78.RecordCount > 0 Then
            mField_78.MoveFirst
        End If
        mField_78.Find "grp_code = '" & prg_3e4 & "' "
        If Not mField_78.EOF Then
            CrystalReport1.Value = vVar_198
        Else
            CrystalReport1.Value = vVar_10c
        End If
        CrystalReport1.Value = vVar_10c
        Me = "select * from AgentMst " & "order by name"
        Call OpenRecordset("select * from AgentMst " & "order by name", "select * from AgentMst " & _
            "order by name")
        CrystalReport_40c.Value = vVar_10c
        CrystalReport_40c.ReportFileName = "AgentCode"
        If mField_7c.RecordCount > 0 Then
            mField_7c.MoveFirst
        End If
        mField_7c.Find "AgentCode = " & CStr(Val(prg_3e4))
        If Not mField_7c.EOF Then
            CrystalReport_40c.Value = vVar_198
        Else
            CrystalReport_40c.Value = vVar_10c
        End If
        CrystalReport_40c.Value = vVar_10c
    Else
        CrystalReport1.Value = vVar_10c
        CrystalReport_40c.Value = vVar_10c
    End If
    cbo_38c.Text = prg_3e4
    cbo_3cc.Text = prg_3e4
    cbo_324.Text = prg_3e4
    cbo_328.Text = prg_3e4
    cbo_330.Text = prg_3e4
    cbo_32c.Text = prg_3e4
    cbo_334.Text = prg_3e4
    cbo_3c8.Text = prg_3e4
    cbo_33c.Text = prg_3e4
    cbo_338.Text = prg_3e4
    cbo_340.Text = prg_3e4
    cbo_3b0.Text = prg_3e4
    cbo_320.Text = prg_3e4
    cbo_3b4.Text = prg_3e4
    cbo_3bc.Text = prg_3e4
    cbo_3b8.Text = prg_3e4
    cbo_394.Text = prg_3e4
    cbo_390.Text = prg_3e4
    cbo_380.Text = prg_3e4
    cbo_37c.Text = prg_3e4
    cbo_398.Text = prg_3e4
    cbo_39c.Text = prg_3e4
    cbo_3a0.Text = prg_3e4
    cbo_3a4.Text = prg_3e4
    cbo_3a8.Text = prg_3e4
    cbo_3ac.Text = prg_3e4
    cbo_388.Text = prg_3e4
    cbo_384.Text = prg_3e4
    If mField_5c.EOF Then
        cbo_344.Text = prg_3e4
        cbo_348.Text = prg_3e4
        cbo_34c.Text = prg_3e4
        cbo_350.Text = prg_3e4
        cbo_358.Text = prg_3e4
        cbo_354.Text = prg_3e4
        cbo_35c.Text = prg_3e4
        cbo_3c4.Text = prg_3e4
        cbo_364.Text = prg_3e4
        cbo_360.Text = prg_3e4
        cbo_368.Text = prg_3e4
    End If
    If "Customer" = Trim(dtp_Name.Value) Then
        ctl_400.Value = -1
    Else
        ctl_400.Value = 0
    End If
    If mField_7c.RecordCount <> 94 Then
    Else
        sVar_30 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0111e630()
    Dim sSqlQuery As String
    Dim sVar_20 As String
    Dim vVar_20 As Variant
    Dim vVar_38 As Variant
    If "0" <> Trim(vVar_20) Then
        If 0x4f2078 = Trim(0x18930ec) Then
            MsgBox "Do Yo Want To Add Anyway ?", 36, "Confirmation"
            If MsgBox "Do Yo Want To Add Anyway ?", 36, "Confirmation" <> 7 Then
                MsgBox "Please Go to Main Company", 64, "Message"
            End If
        End If
    End If
    ctl_400.Value = 2
    ctl_400.Value = -1
    ctl_400.WindowTitle = 0
    mField_bc = 0
    mField_c0 = 0
    mField_bc = 0
    mField_c0 = 0
    MsgBox "Account link with addons (PURCHASE). . . Can't be a Group", 64, "Restriction"
    mField_6c.Find "acc_code_sl = '" & mRsCheck!acc_code & "'"
    If Not mField_6c.EOF Then
        MsgBox "Account link with addons (SALES). . . Can't be a Group", 64, "Restriction"
    Else
        sVar_20 = "00011000001"
        Call Proc_00706fc0()
        Call Proc_00705d30()
        mField_fc = 0x4f52a8
        sVar_20 = "ACCMST"
        mField_c8 = cbo_acc_code.Text
        If cbo_acc_code.Text = "A000000001" Then
            dtp_acc_code.Value = dtp_acc_code
        Else
            If cbo_acc_code.Text = "A000000002" Then
                dtp_acc_code.Value = dtp_acc_code
            Else
                If cbo_acc_code.Text = "A000000003" Then
                    ctl_400.Value = 11
                Else
                    If cbo_acc_code.Text = "A000000004" Then
                        ctl_400.Value = 11
                    End If
                End If
            End If
        End If
        mField_64.MoveFirst
    End If
    dtp_Name.Value = dtp_Name
    Call Proc_00705630()
    cbo_acc_code.Text = "New Account"
    vVar_38.AddItem vVar_38
    sSqlQuery = "Please First Select Group"
End Sub

Private Sub Proc_01121500()
    Dim sVar_1c As String
    Dim vVar_34 As Variant
    ctl_400.Value = 0
    ctl_400.Value = -1
    ctl_400.WindowTitle = 0
    If Not ("" = Trim(cbo_acc_code)) Then
        If "Y" = mRsCheck!sys_flag Then
            MsgBox "You Can't Edit System Group", 64, "Group Not Deleted"
        Else
            sVar_1c = "00011000001"
            Call Proc_00706fc0()
            mField_fc = "Edit"
            Call Proc_00705630()
            If 0 = "A000000001" Then
            Else
                If 0 = "A000000002" Then
                Else
                    If 0 = "A000000003" Then
                        ctl_400.Value = 11
                    Else
                        If 0 = "A000000004" Then
                            ctl_400.Value = 11
                        End If
                    End If
                End If
            End If
            mField_64.MoveFirst
        End If
        dtp_Name.Value = dtp_Name
        ctl_400.Value = 11
        cbo_acc_code.AddItem vVar_34
    End If
End Sub

Private Sub Proc_011228f0()
    Dim rs_18 As ADODB.Recordset
    Dim vVar_a4 As Variant
    Do
        Do
            MsgBox "Account link with item . . . can't delete", 64, "Restriction"
        Loop
    Loop
    Do
        MsgBox "Account has transaction . . . can't delete", 64, "Restriction"
    Loop
    mField_b0 = "select * from eff " & "where acc_code = '" & mField_c8 & "'"
    Set rs_18 = New ADODB.Recordset
    MsgBox "Can't Delete . . . Account has Transaction", 0
    If "Y" = "Can't Delete . . . Account has Transaction" Then
    Else
        If 0 <> "Can't Delete . . . Account has Transaction" Then
            MsgBox "Please First Delete Opening Balance", 64, "Message"
        Else
            MsgBox "Do You Want To Delete Current Record " & "Please First Delete Opening Balance" & _
                "Account Name :  " & vVar_a4, 36, "Confirmation"
            If MsgBox "Do You Want To Delete Current Record " & "Please First Delete Opening Balance" & "Account Name :  " & vVar_a4, 36, "Confirmation" = 7 Then
                mField_bc = mField_c8
                If "Y" = 0 Then
                    MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                Else
                    mField_bc = "You Can't Delete System Group"
                    Call Proc_00705d30()
                End If
            End If
        End If
    End If
End Sub

Private Sub AddRecord_1124b70()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_28 As String
    Dim vVar_74 As Variant
    If "" = Trim(cbo_acc_code) Then
        MsgBox "Invalid A/c Name", 64, "Message"
    End If
    ctl_400.Value = "Invalid A/c Name"
    ctl_400.Value = -1
    If gDbType = 0 Then
        mField_b0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_acc_code) & "'"
    Else
        mField_b0 = vVar_74 & "where upper(name) = '" & UCase(cbo_acc_code) & "'"
    End If
    Set rs_40 = New ADODB.Recordset
    rs_40.Open vVar_74 & "where upper(name) = '" & UCase(cbo_acc_code) & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_f0 = Left(0, 1) & Format(Val(Right(0, 9)), "000000000")
    mRsTemp.AddNew
    mRsTemp!Name = cbo_acc_code.Text
    mRsTemp!acc_code = Left(0, 1) & Format(Val(Right(0, 9)), "000000000")
    mRsTemp.Update
    mField_f0 = cbo_acc_code.Text
    mRsTemp.AddNew
    mRsTemp!Name = cbo_acc_code
    mRsTemp!acc_code = "A000000001"
    mRsTemp.Update
    mField_f0 = "A000000001"
    mRsCheck.AddNew
    mRsCheck!acc_code = mField_c8
    mRsCheck!0x4f321c = 0
    mRsAux.AddNew
    mRsAux!parent_code = mField_bc
    mRsAux!compon_code = mField_c8
    mRsAux.Find "parent_code = '" & mField_bc & "'"
    mRs!no_1 = Val(Right(mField_c8, 9))
    mField_f8 = mField_fc
    mField_fc = "INQ."
    If "" = Trim(cbo_acc_code) Then
        MsgBox "Blank Account Name Not Perimited", 64, "Message"
        cbo_acc_code.AddItem mshf_41c
        MsgBox "Duplicate Name Found In Master....", 64, "Duplicate Entry"
        ctl_400.WindowTitle = 0
    End If
    mField_f0 = Left(cbo_acc_code!acc_code, 1) & Format(Val(Right(mRsTemp!acc_code, 9)), "000000000")
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & cbo_acc_code.Text & "'"
    If mRsTemp.EOF Then
        mRsTemp.AddNew
        mRsTemp!Name = cbo_acc_code.Text
        mRsTemp!acc_code = Left(cbo_acc_code!acc_code, 1) & Format(Val(Right(mRsTemp!acc_code, 9)), "000000000")
        mRsTemp.Update
    Else
        mField_f0 = mRsTemp!acc_code
        mRsTemp.AddNew
        mRsTemp!Name = cbo_acc_code
        mRsTemp!acc_code = "A000000001"
        mRsTemp.Update
        mField_f0 = "A000000001"
    End If
    mField_b0 = mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_acc_code) & "' " & _
        "  and acc_code <> '" & mRsCheck!acc_code & "'"
    Set rs_40 = New ADODB.Recordset
    rs_40.Open mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_acc_code) & "' " & _
        "  and acc_code <> '" & mRsCheck!acc_code & "'", gCon, adOpenDynamic, adLockOptimistic
    If rs_40.EOF = mField_44 Then
        gCon.BeginTrans
    End If
    mField_f8 = mField_fc
    Call Proc_00705630()
    sVar_28 = "11100000001"
    Call Proc_00706fc0()
    mField_fc = "INQ."
    gCon.CommitTrans
    MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
    ctl_400.WindowTitle = 0
    cbo_acc_code.AddItem ctl_400
    If gDbType = 0 Then
        mField_b0 = "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & _
            "where grp_flag <> 'Y'"
    Else
        mField_b0 = "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
            "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
            "from accmst " & "where grp_flag <> 'Y' "
    End If
    Call OpenRecordsetCon(mField_74, "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & _
        "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & _
        "from accmst " & "where grp_flag <> 'Y' ", gCon)
    txt_Name.Text = Format(mField_74.Fields(0), "######0.00")
    If mField_74.Fields(1) >= "######0.00" Then
    Else
        txt_3f0.Text = Format(("######0.00" - mField_74.Fields(1)), "##,##,##0.00  Cr")
    End If
    If mField_74.Fields(1) = mField_74.Fields(0) Then
        txt_3f0.Text = ""
    End If
    Call Proc_00717960()
    Call Proc_0070dd40(ctl_310, 0)
End Sub

Private Sub Proc_011299f0()
    txt_3f4.Text = Format(((mField_e4 + 0) + 0), "##,##,##,##0.00")
    txt_Name.Text = Format(((mField_dc + 0) + 0), "##,##,##,##0.00")
    txt_3f0.Text = ((Format(((mField_dc + 0) + 0), "##,##,##,##0.00") + " ") + IIf(0, 0x51f3f4, 0x51f400))
End Sub
