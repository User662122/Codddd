VERSION 5.00
Begin VB.Form frmMaster1Com
   Caption         =   "frmMaster1Com"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin MSComCtl2.DTPicker dtp_310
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
   Begin VB.TextBox txt_338
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_344
   End
   Begin MSComCtl2.DTPicker dtp_cr_amt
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
   Begin VB.ComboBox cbo_3b8
   End
   Begin VB.ComboBox cbo_3bc
   End
   Begin VB.ComboBox cbo_3c0
   End
   Begin VB.ComboBox cbo_3c4
   End
   Begin VB.ComboBox cbo_3c8
   End
   Begin VB.ComboBox cbo_3cc
   End
   Begin VB.ComboBox cbo_3d0
   End
   Begin MSComctlLib.ProgressBar prg_3d4
   End
   Begin VB.TextBox txt_3d8
   End
   Begin VB.TextBox txt_3dc
   End
   Begin VB.TextBox txt_3e0
   End
   Begin VB.TextBox txt_3e4
   End
   Begin VB.ComboBox cbo_3e8
   End
   Begin VB.CheckBox chk_3f0
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_3fc
   End
   Begin Crystal.CrystalReport CrystalReport_400
   End
   Begin Crystal.CrystalReport CrystalReport_404
   End
   Begin Crystal.CrystalReport CrystalReport_408
   End
End
Attribute VB_Name = "frmMaster1Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMaster1Com (Forms/Masters/frmMaster1Com.frm)
' SQL/ADO Procs : 18 (Total Procedures in Binary: 96)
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
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c6 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_7aee20()
    Dim vVar_110 As Variant
    On Error GoTo ErrHandler
    mField_60.MoveFirst
    mField_60.Find "name = '" & dtp_310.Value & "'"
    If mField_60.EOF Then
        MsgBox "Please Select Type from List", 64, "Message'"
    Else
        If "03'" = mField_60!acc_type Then
            CrystalReport_404.Value = vVar_110
            CrystalReport_408.Value = vVar_110
            mField_a0 = "select * from accgrp " & "where acc_type = '" & mField_60!acc_type & "' " & _
                "order by name"
            Call OpenRecordset(mField_6c, "select * from accgrp " & "where acc_type = '" & _
                mField_60!acc_type & "' " & "order by name")
            CrystalReport_404.Value = vVar_110
            mField_a0 = "select * from AgentMst " & "order by name"
            Call OpenRecordset(mField_70, "select * from AgentMst " & "order by name")
            CrystalReport_408.Value = vVar_110
            Do
                Do
                    CrystalReport_404.Value = vVar_110
                    CrystalReport_408.Value = vVar_110
                Loop
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "QueryData_7aee20", Err.Number, Err.Description)
End Sub

Private Sub Proc_007b0030()
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport_408)) Then
        If mField_70.RecordCount > 0 Then
            mField_70.MoveFirst
        End If
        mField_70.Find "name = '" & CrystalReport_408.Value & "' "
        If mField_70.EOF Then
            MsgBox "Please Select Agent From List", 64, "Message"
            CrystalReport_408.Value = vVar_80
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "Proc_007b0030", Err.Number, Err.Description)
End Sub

Private Sub Proc_007b38d0()
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & cbo_3e8.Value & "'"
    If mRsCheck.EOF Then
        MsgBox "Please Select A/c Name From List", 64, "Message"
    Else
        cbo_3d0.Text = cbo_3e8.Value
        cbo_3d0.Text = cbo_3d0.Text
    End If
End Sub

Private Sub PrintReport_7b3ed0(ByRef pArg1 As Variant)
    Dim rs_20 As ADODB.Recordset
    Dim vVar_34 As Variant
    If pArg1 = 122 Then
        If mField_d4 = 0 Then
            mField_a0 = "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"
            mField_d4 = 65535
        Else
            mField_a0 = "Select * from accmst " & "order by name"
            mField_d4 = txt_3e4
            txt_3e4.Text = "Press F11 Key For Group A/c In Parent Selection"
        End If
        Set rs_20 = New ADODB.Recordset
        rs_20.Open "Select * from accmst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
        mField_a0 = CrystalReport_400.Value
        CrystalReport_400.Value = vVar_34
        CrystalReport_400.ReportFileName = "Acc_Code"
        CrystalReport_400.Value = vVar_34
    End If
End Sub

Private Sub QueryData_7b43a0()
    Dim rs_40 As ADODB.Recordset
    Dim sSqlQuery As String
    On Error GoTo ErrHandler
    If "" = Trim(CrystalReport_400.Value) Then
    Else
        If Trim(cbo_3d0) = Trim(CrystalReport_400.Value) <> 8 Then
            MsgBox "Account And Account Group Must Be Different", 64, "Duplicate Entry"
        End If
    End If
    mField_a0 = "select * from accmst " & "where name = '" & CrystalReport_400.Value & "' "
    Set rs_40 = New ADODB.Recordset
    rs_40.Open "select * from accmst " & "where name = '" & CrystalReport_400.Value & _
        "' ", gCon, adOpenDynamic, adLockOptimistic
    If 0 <> rs_40!cr_amt Then
        MsgBox "Parent Name Is Not defind As Group " & rs_40!grp_flag & _
            "Balance Exist In Parent Name", 64, "Invalid Parent Name"
    End If
    mField_a0 = "select * from addons " & "where acc_code = '" & rs_40!acc_code & "' " & _
        "   or acc_code_sl = '" & rs_40!acc_code & "' "
    Call OpenRecordsetCon(mField_64, "select * from addons " & "where acc_code = '" & rs_40!acc_code & "' " & _
        "   or acc_code_sl = '" & rs_40!acc_code & "' ", gCon)
    If Not (mField_64.RecordCount) Then
        MsgBox "Addons Account Defination Found : " & mField_64!Name & "select * from addons " & _
            "where acc_code = '" & rs_40!acc_code & "First Remove Addons Defination", 64, "Message"
    Else
        mField_a0 = "select * from item " & "where acc_code = '" & mRsTemp!acc_code & "' " & _
            "   or acc_code_sl = '" & mRsTemp!acc_code & "' "
        Call OpenRecordsetCon(mField_68, "select * from item " & "where acc_code = '" & mRsTemp!acc_code & _
            "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' ", gCon)
        If Not (mField_68.RecordCount) Then
            MsgBox "Item Relation Defination Found : " & mField_68!Name & "select * from item " & _
                "where acc_code = '" & mRsTemp!acc_code & _
                "First Remove Item Relation Defination", 64, "Message"
        Else
            mField_ac = mRsTemp!acc_code
            ctl_3f4.Value = ctl_3f4
            ctl_3f4.Value = -1
            If CrystalReport_400.Value = "A000000001" Then
                If mField_d0 = 0x4f52a8 Then
                    dtp_cr_amt.Value = mRsTemp!acc_code
                End If
            Else
                If CrystalReport_400.Value = "A000000002" Then
                    If mField_d0 = 0x4f52a8 Then
                        dtp_cr_amt.Value = 13
                    End If
                Else
                End If
            End If
            mField_60.MoveFirst
        End If
        dtp_310.Value = mField_60
        ctl_3f4.WindowTitle = 0
    End If
    sSqlQuery = "Select Account Group"
    sSqlQuery = "Please Select Group Of Account "
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "QueryData_7b43a0", Err.Number, Err.Description)
End Sub

Private Sub Proc_007b6ad0()
    Dim vVar_40 As Variant
    Dim vVar_78 As Variant
    If Not ("" = Trim(CrystalReport_404)) Then
        If Not (mField_6c.RecordCount) Then
            mField_6c.MoveFirst
        End If
        MsgBox "Please Select Group From List", 64, "Message"
        If Not (mField_6c.RecordCount) Then
            CrystalReport_408.Value = vVar_40
            CrystalReport_404.Value = vVar_78
        End If
    End If
End Sub

Private Sub QueryData_7b81b0()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_114 As Variant
    mField_a0 = "update comploc set mst_flag = '0'"
    Do
        mField_a0 = "select * from comploc " & "where companyno = " & chk_3f0.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_a0 = "select * from control"
                Call OpenRecordsetCon(mField_88, "select * from control", gConTarget)
                mField_a0 = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                Call OpenRecordsetCon(mField_8c, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gCon)
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                mField_a0 = "select * from accbom order by compon_code"
                Call OpenRecordsetCon(mField_94, "select * from accbom order by compon_code", gCon)
                Call OpenRecordsetCon(mField_98, "select * from accbom order by compon_code", gConTarget)
                mField_a0 = "select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode", gConTarget)
                mField_a0 = "select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code"
                Call OpenRecordsetCon(mField_78, "select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code", gConTarget)
                If "" <> Trim(CrystalReport_404.Value) Then
                    MsgBox "No Group Found . . . " & vbCrLf & vVar_114 & "\dbf\" & chk_3f0.Value & "'" & _
                        chk_3f0.Value, 0
                Else
                End If
                If "" <> Trim(CrystalReport_408.Value) Then
                    Do
                        Do
                            MsgBox "", 0
                        Loop
                    Loop
                End If
            Loop
        Loop
        MsgBox "Please Assign Parent MANUALY To ", 0
        mField_a0 = "select * from addr order by Acc_Code"
        Call OpenRecordsetCon(mField_84, "select * from addr order by Acc_Code", gConTarget)
        mField_a0 = "select * from addr_ship order by Acc_Code"
        Call OpenRecordsetCon(mField_84, "select * from addr_ship order by Acc_Code", gConTarget)
    Loop
    Call Proc_0070dd40(ctl_3ec, 0)
End Sub

Private Sub PrintReport_7c1430(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_44 As Variant
    Dim vVar_84 As Variant
    On Error GoTo ErrHandler
    If 0x1893170 = pArg1 Then
        If CrystalReport_408.Value <> 0 Then
            mField_a0 = CrystalReport_408.Value
            mField_70.Requery
            CrystalReport_408.Value = vVar_84
            CrystalReport_408.ReportFileName = "AgentCode"
            CrystalReport_408.Value = vVar_84
        End If
        If CrystalReport_404.Value <> 65535 Then
            mField_a0 = CrystalReport_404.Value
            mField_6c.Requery
            CrystalReport_404.Value = vVar_84
            CrystalReport_404.ReportFileName = "grp_code"
            CrystalReport_404.Value = vVar_84
        End If
    Else
        If "CBOAGENT" = UCase(0) Then
            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                mField_70.Requery
                CrystalReport_408.Value = vVar_84
            End If
            If "CBOGRPNAME" = UCase(mField_70) Then
                MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection" <> 6 Then
                    mField_6c.Requery
                    CrystalReport_404.Value = vVar_84
                    CrystalReport_404.ReportFileName = "acc_type"
                Else
                    If pArg2 = 4 Then
                        If pArg1 <> 0 Then
                            CrystalReport1.Value = vVar_44
                            cbo_3d0.Text = ""
                            CrystalReport1.Value = vVar_84
                        End If
                        Call Proc_007074d0()
                        If CrystalReport1 <> 0 Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "PrintReport_7c1430", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_7c2cf0()
    Dim rs_38 As ADODB.Recordset
    Dim vVar_5c As Variant
    Dim vVar_60 As Variant
    Dim vVar_c0 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_a0 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_38.EOF Then
            If 0x4f2078 = rs_38!mst_flag Then
            Else
                vVar_5c.Value = 0
            End If
            rs_38.MoveNext
        End If
    Loop
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from AccMst where left(acc_code,2) = 'A0' order by acc_code"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst where left(acc_code,2) = 'A0' order by acc_code", gConMain, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from AccMst order by name"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst order by name", gConMain, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_c0
    CrystalReport1.ReportFileName = "Acc_Code"
    mField_a0 = "select * from addr order by acc_code"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from addr order by acc_code", gConMain, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from Addr_ship order by acc_code"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from Addr_ship order by acc_code", gConMain, adOpenDynamic, adLockOptimistic
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccBom " & "order by Parent_code,compon_code", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from Acc_type Order By Acc_type"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from Acc_type Order By Acc_type", gCon, adOpenDynamic, adLockOptimistic
    rs_38.MoveFirst
    Do
        If Not rs_38.EOF Then
            rs_38.MoveNext
        End If
    Loop
    mField_a0 = "select * from AccGrp Order By Name"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccGrp Order By Name", gCon, adOpenDynamic, adLockOptimistic
    dtp_cr_amt.Value = 10
    mField_a0 = "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "Select * from accmst " & "where grp_flag = 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    CrystalReport_400.Value = vVar_c0
    CrystalReport_400.ReportFileName = "Acc_Code"
    CrystalReport_400.Value = vVar_60
    mField_ac = rs_38!acc_code
    mField_d4 = 65535
    txt_3e4.Text = "Press F11 Key For ALL A/c In Parent Selection"
    mField_a0 = "select * from AgentMst " & "order by name"
    Call OpenRecordset(mField_70, "select * from AgentMst " & "order by name")
    CrystalReport_408.Value = vVar_c0
    CrystalReport_408.ReportFileName = "AgentCode"
    mField_d0 = "INQ."
    Call Proc_00705630()
    rs_38.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "PrintReport_7c2cf0", Err.Number, Err.Description)
End Sub

Private Sub Proc_007c5ba0()
    Dim rs_38 As ADODB.Recordset
    Dim vVar_50 As Variant
    Dim vVar_b0 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_3d0)) Then
        If mField_d0 = 0x4f52a8 Then
            If gDbType = 0 Then
                mField_a0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3d0) & "'"
            Else
                mField_a0 = vVar_50 & "where upper(name) = '" & UCase(cbo_3d0) & "'"
            End If
            Set rs_38 = New ADODB.Recordset
            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        Else
        End If
        If mField_d0 = "Edit" Then
            If gDbType = 0 Then
                mField_a0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3d0) & "' " & _
                    "  and acc_code <> '" & vVar_b0 & "'"
            Else
                mField_a0 = vVar_50 & "where upper(name) = '" & UCase(cbo_3d0) & "' " & _
                    "  and acc_code <> '" & vVar_b0 & "'"
            End If
            Set rs_38 = New ADODB.Recordset
            MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "Proc_007c5ba0", Err.Number, Err.Description)
End Sub

Private Sub Proc_007c75b0()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
End Sub

Private Sub AddRecord_7c7aa0()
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
    mField_a0 = "select * from addr " & "where acc_code = '" & "'"
    Set rs_48 = New ADODB.Recordset
    mField_a0 = "select * from addr_ship " & "where acc_code = '" & "'"
    Set rs_48 = New ADODB.Recordset
    rs_48.AddNew
    rs_48!acc_code = mRsCheck!acc_code
    rs_48!address_1 = cbo_31c.Text
    rs_48!address_2 = cbo_318.Text
    rs_48!address_3 = cbo_3c8.Text
    rs_48!City = cbo_3c4.Text
    rs_48!Pin = cbo_3bc.Text
    rs_48!State = cbo_3c0.Text
    rs_48!phone_1 = cbo_3b8.Text
    rs_48!phone_2 = cbo_3b4.Text
    rs_48!mobile_no = cbo_3ac.Text
    rs_48!0x4fecf4 = cbo_3b0.Text
    rs_48!Email = cbo_3a8.Text
    rs_48!cst_no = cbo_36c.Text
    rs_48!tin_no = cbo_314.Text
    rs_48!sst_no = cbo_370.Text
    rs_48!pan_no = cbo_378.Text
    rs_48!ecc_no = cbo_374.Text
    rs_48!exc_range = cbo_350.Text
    rs_48!exc_division = cbo_34c.Text
    rs_48!exc_coll = cbo_32c.Text
    rs_48!cont_pers = cbo_354.Text
    rs_48!cont_phone1 = cbo_358.Text
    rs_48!cont_phone2 = cbo_35c.Text
    rs_48!CONT_FAX = cbo_360.Text
    rs_48!cont_mobile = cbo_364.Text
    rs_48!cont_email = cbo_368.Text
    rs_48!cr_day = CStr(Val(cbo_324.Text))
    rs_48!cr_amt = CStr(Val(cbo_328.Text))
    rs_48.Update
    If Not (mField_54.RecordCount) Then
        mField_54.MoveFirst
        mField_54.Find "Acc_code = '" & mField_c0 & "'"
        If mField_54.EOF Then
            mField_54.AddNew
        End If
    End If
    mField_54!acc_code = mField_c0
    mField_54!address_1 = cbo_31c.Text
    mField_54!address_2 = cbo_318.Text
    mField_54!address_3 = cbo_3c8.Text
    mField_54!City = cbo_3c4.Text
    mField_54!Pin = cbo_3bc.Text
    mField_54!State = cbo_3c0.Text
    mField_54!phone_1 = cbo_3b8.Text
    mField_54!phone_2 = cbo_3b4.Text
    mField_54!mobile_no = cbo_3ac.Text
    mField_54!0x4fecf4 = cbo_3b0.Text
    mField_54!Email = cbo_3a8.Text
    mField_54!cst_no = cbo_36c.Text
    mField_54!tin_no = cbo_314.Text
    mField_54!sst_no = cbo_370.Text
    mField_54!pan_no = cbo_378.Text
    mField_54!ecc_no = cbo_374.Text
    mField_54!exc_range = cbo_350.Text
    mField_54!exc_division = cbo_34c.Text
    mField_54!exc_coll = cbo_32c.Text
    mField_54!cont_pers = cbo_354.Text
    mField_54!cont_phone1 = cbo_358.Text
    mField_54!cont_phone2 = cbo_35c.Text
    mField_54!CONT_FAX = cbo_360.Text
    mField_54!cont_mobile = cbo_364.Text
    mField_54!cont_email = cbo_368.Text
    mField_54!cr_day = CStr(Val(cbo_324.Text))
    mField_54!cr_amt = CStr(Val(cbo_328.Text))
    mField_54.Update
    rs_48.AddNew
    rs_48!address_1 = cbo_328.Text
    rs_48!address_2 = cbo_3a0.Text
    rs_48!address_3 = cbo_39c.Text
    rs_48!City = cbo_398.Text
    rs_48!Pin = cbo_390.Text
    rs_48!State = cbo_394.Text
    rs_48!phone_1 = cbo_38c.Text
    rs_48!phone_2 = cbo_388.Text
    rs_48!mobile_no = cbo_380.Text
    rs_48!0x4fecf4 = cbo_384.Text
    rs_48!Email = cbo_320.Text
    If Not (mField_54.RecordCount) Then
        mField_5c.Find "Acc_code = '" & mField_c0 & "'"
        If mField_5c.EOF Then
            mField_5c.AddNew
        End If
    End If
    mField_5c!acc_code = mField_c0
    mField_5c!address_1 = cbo_3a4.Text
    mField_5c!address_2 = cbo_3a0.Text
    mField_5c!address_3 = cbo_39c.Text
    mField_5c!City = cbo_398.Text
    mField_5c!Pin = cbo_390.Text
    mField_5c!State = cbo_394.Text
    mField_5c!phone_1 = cbo_38c.Text
    mField_5c!phone_2 = cbo_388.Text
    mField_5c!mobile_no = cbo_380.Text
    mField_5c!0x4fecf4 = cbo_384.Text
    mField_5c!Email = cbo_320.Text
    mField_5c.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "AddRecord_7c7aa0", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_34 As String
    Dim vVar_110 As Variant
    Dim vVar_19c As Variant
    Dim vVar_44 As Variant
    Dim vVar_5c As Variant
    Dim vVar_70 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    CrystalReport_400.Value = vVar_110
    mRsAux.MoveFirst
    mRsAux.Find "compon_code = '" & vVar_44 & "'"
    If Not mRsCheck.EOF Then
        mRsCheck.MoveFirst
        mRsCheck.Find "acc_code = '" & vVar_44 & "'"
        If Not mRsCheck.EOF Then
            CrystalReport_400.Value = vVar_70
        End If
    End If
    txt_338.Text = Format(0, "########0.00")
    txt_33c.Text = Format(0, "########0.00")
    txt_340.Text = IIf("C" = 0, 0x50199c, 0x5019a8)
    txt_344.Text = IIf("C" = 0, 0x50199c, 0x5019a8)
    Me = "select * from addr " & "where acc_code = '" & "'"
    Set rs_40 = New ADODB.Recordset
    mSql.Open mField_a0, 112, adOpenDynamic, adLockOptimistic
    Me = "select * from addr_ship " & "where acc_code = '" & "'"
    Set rs_40 = New ADODB.Recordset
    mField_58.Open mField_a0, 160, adOpenDynamic, adLockOptimistic
    cbo_3d0.Text = 0
    cbo_30c.Text = ""
    cbo_308.Text = ""
    0.Text = cbo_3d0.Text
    cbo_3cc.Text = Format(Val(0), "########0.00")
    dtp_cr_amt.Value = prg_3d4
    mField_60.MoveFirst
    mField_60.Find "acc_type = '" & "'"
    If Not mField_60.EOF Then
        dtp_310.Value = 276
    End If
    If "03'" = vVar_5c Then
        Me = "select * from accgrp " & "where acc_type = '" & "' " & "order by name"
        Call OpenRecordset("select * from accgrp " & "where acc_type = '" & "' " & _
            "order by name", "select * from accgrp " & "where acc_type = '" & "' " & "order by name")
        CrystalReport_404.Value = vVar_110
        CrystalReport_404.ReportFileName = "grp_code"
        If mField_6c.RecordCount > 0 Then
            mField_6c.MoveFirst
        End If
        mField_6c.Find "grp_code = '" & "' "
        If Not mField_6c.EOF Then
            CrystalReport_404.Value = vVar_19c
        Else
            CrystalReport_404.Value = vVar_110
        End If
        CrystalReport_404.Value = vVar_110
        Me = "select * from AgentMst " & "order by name"
        Call OpenRecordset("select * from AgentMst " & "order by name", "select * from AgentMst " & _
            "order by name")
        CrystalReport_408.Value = vVar_110
        CrystalReport_408.ReportFileName = "AgentCode"
        If mField_70.RecordCount > 0 Then
            mField_70.MoveFirst
        End If
        mField_70.Find "AgentCode = " & CStr(Val(""))
        If Not mField_70.EOF Then
            CrystalReport_408.Value = vVar_19c
        Else
            CrystalReport_408.Value = vVar_110
        End If
        CrystalReport_408.Value = vVar_110
    Else
        CrystalReport_404.Value = vVar_110
        CrystalReport_408.Value = vVar_110
    End If
    cbo_31c.Text = 0
    cbo_318.Text = 0
    cbo_3c8.Text = 0
    cbo_3c4.Text = 0
    cbo_3bc.Text = 0
    cbo_3c0.Text = 0
    cbo_3b8.Text = 0
    cbo_3b4.Text = 0
    cbo_3ac.Text = 0
    cbo_3b0.Text = 0
    cbo_3a8.Text = 0
    cbo_36c.Text = 0
    cbo_314.Text = 0
    cbo_370.Text = 0
    cbo_378.Text = 0
    cbo_374.Text = 0
    cbo_350.Text = 0
    cbo_34c.Text = 0
    cbo_32c.Text = 0
    cbo_354.Text = 0
    cbo_358.Text = 0
    cbo_35c.Text = 0
    cbo_360.Text = 0
    cbo_364.Text = 0
    cbo_368.Text = 0
    cbo_324.Text = 0
    cbo_328.Text = 0
    If mField_58.EOF Then
        cbo_3a4.Text = 0
        cbo_3a0.Text = 0
        cbo_39c.Text = 0
        cbo_398.Text = 0
        cbo_390.Text = 0
        cbo_394.Text = 0
        cbo_38c.Text = 0
        cbo_388.Text = 0
        cbo_380.Text = 0
        cbo_384.Text = 0
        cbo_320.Text = 0
    End If
    Call Proc_00707b50()
    If mField_70.RecordCount <> 94 Then
    Else
        sVar_34 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_007dc540()
    Dim sVar_14 As String
    Dim vVar_24 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_d0 = 0x4f52a8
    sVar_14 = "ACCMST"
    mField_b0 = 0
    CrystalReport_400.Value = vVar_24
    Call Proc_00705630()
    ctl_3f4.WindowTitle = 0
    cbo_3d0.Text = "New Account"
    cbo_3d0.AddItem ctl_3f4
End Sub

Private Sub Proc_007dc800()
    Dim sVar_20 As String
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    If "Y" = mRsCheck!sys_flag Then
        MsgBox "You Can't Edit System Group", 64, "Group Not Deleted"
    Else
        sVar_20 = "00011000001"
        Call Proc_00706fc0()
        mField_d0 = "Edit"
        CrystalReport_400.Value = vVar_80
        Call Proc_00705630()
        mField_ac = mRsCheck!acc_code
        mRsAux.MoveFirst
        mRsAux.Find "parent_code = '" & mRsCheck!acc_code & "'"
        CrystalReport_400.Value = vVar_80
        cbo_3d0.AddItem ctl_3f4
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "Proc_007dc800", Err.Number, Err.Description)
End Sub

Private Sub QueryData_7dd060()
    Dim sSqlQuery As String
    Dim vVar_ec As Variant
    On Error GoTo ErrHandler
    If gVar_18930f6 = 0 Then
    Else
        mField_ac = mRsCheck!acc_code
        mField_a0 = "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & "' " & _
            "   or acc_code_sl = '" & mRsCheck!acc_code & "' "
        Call OpenRecordsetCon(mField_64, "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & _
            "' " & "   or acc_code_sl = '" & mRsCheck!acc_code & "' ", gCon)
        If Not (mField_64.RecordCount) Then
            MsgBox "Addons Account Defination Found : " & mField_64!Name & _
                "First Remove Addons Defination", 64, "Message"
        Else
            mField_a0 = mField_ac
            Call OpenRecordsetCon(mField_68, mField_ac, gCon)
            If Not (mField_68.RecordCount) Then
                MsgBox "Item Relation Defination Found : " & mField_68!Name & _
                    "First Remove Item Relation Defination", 64, "Message"
            Else
                mRsAux.MoveFirst
                mRsAux.Find vVar_ec & "'"
                If 0 <> mField_68!Name Then
                Else
                    If 0 <> "" Then
                        Do
                            MsgBox "Transaction Exist Can't Delete", 64, "Message"
                            If "Y" = "Transaction Exist Can't Delete" Then
                                MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                            Else
                                MsgBox "Do You Want To Delete Current Record " & _
                                    "You Can't Delete System Group" & "Account Name :  " & _
                                    "Message", 36, "Confirmation"
                                gCon.BeginTrans
                                mRsAux.MoveFirst
                                MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                                mField_ac = "You Can't Delete System Group"
                                Call Proc_00705d30()
                                mField_d0 = "INQ."
                            End If
                        Loop
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "select * from item "
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "QueryData_7dd060", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_7ded60()
    Dim rs_3c As ADODB.Recordset
    Dim vVar_58 As Variant
    Dim vVar_dc As Variant
    On Error GoTo ErrHandler
    If "" = Trim(cbo_3d0) Then
        MsgBox "Invalid A/c Name", 64, "Message"
    End If
    If mField_d0 = 0x4f52a8 Then
        If gDbType = 0 Then
            mField_a0 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3d0) & "'"
        Else
            mField_a0 = vVar_58 & "where upper(name) = '" & UCase(cbo_3d0) & "'"
        End If
        Set rs_3c = New ADODB.Recordset
        mField_c0 = Left(0, 1) & Format(Val(Right(0, 9)), "000000000")
        mField_c0 = vVar_58 & "where upper(name) = '" & UCase(cbo_3d0) & "'"
        mField_c0 = "A000000001"
        mRs!no_1 = Val(Right(mField_b0, 9))
        mRs.Update
        mField_a0 = Right(mField_b0, 9)
        mField_cc = mField_d0
        MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        ctl_3f4.WindowTitle = 0
    Else
        If mField_d0 = "Edit" Then
            mField_a0 = mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_3d0) & "' " & _
                "  and acc_code <> '" & mRsCheck!acc_code & "'"
            Set rs_3c = New ADODB.Recordset
            mField_c0 = rs_3c!acc_code
            mField_cc = mField_d0
        End If
        CrystalReport_400.Value = vVar_dc
        mField_d0 = "INQ."
        gCon.CommitTrans
        Call Proc_0070dd40(ctl_3ec, 0)
        If mRsTemp <> 0 Then
            If gVar_1893278 <> 0 Then
                Call Proc_00717960()
                MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
                ctl_3f4.WindowTitle = 0
                cbo_3d0.AddItem ctl_3f4
            Else
                Call Proc_0070dd40(ctl_3ec, 0)
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1Com", "SaveRecord_7ded60", Err.Number, Err.Description)
End Sub

Private Sub Proc_007e0f10()
    mField_d0 = "INQ."
    mRsCheck.MoveFirst
    mField_d0 = "INQ."
    mRsCheck.MoveLast
End Sub
