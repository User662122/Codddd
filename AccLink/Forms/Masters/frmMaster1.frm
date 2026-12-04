VERSION 5.00
Begin VB.Form frmMaster1
   Caption         =   "frmMaster1"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSComCtl2.DTPicker dtp_Name
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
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
   Begin MSComCtl2.DTPicker dtp_acc_code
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
   Begin VB.ComboBox cbo_Email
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
   Begin VB.TextBox txt_3c4
   End
   Begin VB.TextBox txt_3c8
   End
   Begin MSComctlLib.ProgressBar prg_3cc
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin VB.CheckBox chk_3d4
   End
   Begin VB.ComboBox cbo_3d8
   End
   Begin VB.ComboBox cbo_3e4
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_3ec
   End
End
Attribute VB_Name = "frmMaster1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMaster1 (Forms/Masters/frmMaster1.frm)
' SQL/ADO Procs : 18 (Total Procedures in Binary: 88)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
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
Private mField_a6 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_a71ef0()
    Dim vVar_110 As Variant
    On Error GoTo ErrHandler
    mSql.MoveFirst
    mSql.Find "name = '" & dtp_Name.Value & "'"
    If mSql.EOF Then
        MsgBox "Please Select Type from List", 64, "Message'"
    Else
        If "03'" = mSql!acc_type Then
            mField_88 = "select * from accgrp " & "where acc_type = '" & mSql!acc_type & "' " & "order by name"
            Call OpenRecordset(mField_5c, "select * from accgrp " & "where acc_type = '" & mSql!acc_type & _
                "' " & "order by name")
            CrystalReport1.Value = vVar_110
            mField_88 = "select * from AgentMst " & "order by name"
            Call OpenRecordset(mField_60, "select * from AgentMst " & "order by name")
            CrystalReport_3ec.Value = vVar_110
            Do
                Do
                    CrystalReport1.Value = vVar_110
                    CrystalReport_3ec.Value = vVar_110
                Loop
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMaster1", "QueryData_a71ef0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00a72ec0()
    Dim vVar_70 As Variant
    If Not ("" = Trim(CrystalReport_3ec)) Then
        If Not (mField_60.RecordCount) Then
            mField_60.MoveFirst
        End If
        mField_60.Find "name = '" & CrystalReport_3ec.Value & "' "
        If mField_60.EOF Then
            MsgBox "Please Select Agent From List", 64, "Message"
            CrystalReport_3ec.Value = vVar_70
        End If
    End If
End Sub

Private Sub Proc_00a734c0()
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & cbo_3d8.Value & "'"
    If mRsCheck.EOF Then
        MsgBox "Please Select A/c Name From List", 64, "Message"
    Else
        cbo_3c0.Text = cbo_3d8.Value
        cbo_3c0.Text = cbo_3c0.Text
    End If
End Sub

Private Sub PrintReport_a73ac0(ByRef pArg1 As Variant)
    Dim rs_20 As ADODB.Recordset
    If pArg1 = 122 Then
        If mField_b4 = 0 Then
            mField_88 = "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"
            mField_b4 = 65535
        Else
            mField_88 = "Select * from accmst " & "order by name"
            mField_b4 = txt_acc_code
            txt_acc_code.Text = "Press F11 Key For Group A/c In Parent Selection"
        End If
        Set rs_20 = New ADODB.Recordset
        rs_20.Open "Select * from accmst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
        mField_88 = ctl_3e0.Value
        ctl_3e0.ReportFileName = "Acc_Code"
    End If
End Sub

Private Sub QueryData_a73f90()
    Dim rs_38 As ADODB.Recordset
    Dim sSqlQuery As String
    If "" = Trim(ctl_3e0.Value) Then
    Else
        If Trim(cbo_3c0) = Trim(ctl_3e0.Value) Then
            MsgBox "Account And Account Group Must Be Different", 64, "Duplicate Entry"
        End If
    End If
    mField_88 = "select * from accmst " & "where name = '" & ctl_3e0.Value & "' "
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from accmst " & "where name = '" & ctl_3e0.Value & _
        "' ", gCon, adOpenDynamic, adLockOptimistic
    If 0 <> rs_38!cr_amt Then
        MsgBox "Parent Name Is Not defind As Group " & rs_38!grp_flag & _
            "Balance Exist In Parent Name", 64, "Invalid Parent Name"
    End If
    mField_88 = "select * from addons " & "where acc_code = '" & mRsTemp!acc_code & "' " & _
        "   or acc_code_sl = '" & mRsTemp!acc_code & "' "
    Call OpenRecordsetCon(mField_54, "select * from addons " & "where acc_code = '" & mRsTemp!acc_code & _
        "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' ", gCon)
    If mField_54.RecordCount > 0 Then
        MsgBox "Addons Account Defination Found : " & mField_54!Name & "select * from addons " & _
            "where acc_code = '" & mRsTemp!acc_code & "First Remove Addons Defination", 64, "Message"
    Else
        mField_88 = "select * from item " & "where acc_code = '" & mRsTemp!acc_code & "' " & _
            "   or acc_code_sl = '" & mRsTemp!acc_code & "' "
        Call OpenRecordsetCon(mField_58, "select * from item " & "where acc_code = '" & mRsTemp!acc_code & _
            "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' ", gCon)
        If mField_58.RecordCount > 0 Then
            MsgBox "Item Relation Defination Found : " & mField_58!Name & "select * from item " & _
                "where acc_code = '" & mRsTemp!acc_code & _
                "First Remove Item Relation Defination", 64, "Message"
        Else
            mField_94 = mRsTemp!acc_code
            ctl_3dc.Value = ctl_3dc
            ctl_3dc.Value = -1
            If ctl_3e0.Value = "A000000001" Then
                If mField_b0 = 0x4f52a8 Then
                    dtp_acc_code.Value = mRsTemp!acc_code
                End If
            Else
                If ctl_3e0.Value = "A000000002" Then
                    If mField_b0 = 0x4f52a8 Then
                        dtp_acc_code.Value = 13
                    End If
                Else
                End If
            End If
            mSql.MoveFirst
        End If
        dtp_Name.Value = mSql
        ctl_3dc.WindowTitle = 0
    End If
    sSqlQuery = "Select Account Group"
    sSqlQuery = "Please Select Group Of Account "
End Sub

Private Sub Proc_00a76610()
    Dim vVar_40 As Variant
    Dim vVar_78 As Variant
    If Not ("" = Trim(CrystalReport1)) Then
        If Not (mField_5c.RecordCount) Then
            mField_5c.MoveFirst
        End If
        MsgBox "Please Select Group From List", 64, "Message"
        CrystalReport_3ec.Value = vVar_40
        CrystalReport1.Value = vVar_78
    End If
End Sub

Private Sub QueryData_a77cb0()
    Dim rs_30 As ADODB.Recordset
    mField_88 = "update comploc set mst_flag = '0'"
    Do
        mField_88 = "select * from comploc " & "where companyno = " & chk_3d4.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_88 = "select * from control"
                Call OpenRecordsetCon(0, "select * from control", gConTarget)
                mField_88 = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
                Call OpenRecordsetCon(mField_6c, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                Call OpenRecordsetCon(0, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gCon)
                Call OpenRecordsetCon(mField_78, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", gConTarget)
                mField_88 = "select * from accbom order by compon_code"
                Call OpenRecordsetCon(mField_7c, "select * from accbom order by compon_code", gCon)
                Call OpenRecordsetCon(0, "select * from accbom order by compon_code", gConTarget)
                MsgBox "Please Assign Parent MANUALY To ", 0
                mField_88 = "select * from addr order by Acc_Code"
                Call OpenRecordsetCon(mField_6c, "select * from addr order by Acc_Code", gConTarget)
                If 0 = "" Then
                    mField_88 = "select * from addr_ship order by Acc_Code"
                    Call OpenRecordsetCon(mField_6c, "select * from addr_ship order by Acc_Code", gConTarget)
                End If
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_3f0, 0)
End Sub

Private Sub PrintReport_a7fe60(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_7c As Variant
    If 0x1893170 = pArg1 Then
        If CrystalReport_3ec.Value <> 0 Then
            mField_88 = CrystalReport_3ec.Value
            mField_60.Requery
            CrystalReport_3ec.Value = vVar_7c
            CrystalReport_3ec.ReportFileName = "AgentCode"
            CrystalReport_3ec.Value = vVar_7c
        End If
        If CrystalReport1.Value <> 65535 Then
            mField_88 = CrystalReport1.Value
            mField_5c.Requery
            CrystalReport1.Value = vVar_7c
            CrystalReport1.ReportFileName = "grp_code"
            CrystalReport1.Value = vVar_7c
        End If
    Else
        If "CBOAGENT" = UCase(0) Then
            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                mField_60.Requery
                CrystalReport_3ec.Value = vVar_7c
            End If
            If "CBOGRPNAME" = UCase(mField_60) Then
                MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Party Group Master ?", 36, "Selection" <> 6 Then
                    mField_5c.Requery
                    CrystalReport1.Value = vVar_7c
                    CrystalReport1.ReportFileName = "acc_type"
                Else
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
End Sub

Private Sub PrintReport_a813a0()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_54 As Variant
    Call Proc_00703b80()
    mField_88 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_30.EOF Then
            If 0x4f2078 = rs_30!mst_flag Then
            Else
                vVar_54.Value = 0
            End If
            rs_30.MoveNext
        End If
    Loop
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from AccMst order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_88 = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from AccBom " & "order by Parent_code,compon_code", gCon, adOpenDynamic, adLockOptimistic
    mField_88 = "select * from Acc_type Order By Acc_type"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from Acc_type Order By Acc_type", gCon, adOpenDynamic, adLockOptimistic
    rs_30.MoveFirst
    Do
        If Not rs_30.EOF Then
            rs_30.MoveNext
        End If
    Loop
    mField_88 = "select * from AccGrp Order By Name"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from AccGrp Order By Name", gCon, adOpenDynamic, adLockOptimistic
    dtp_acc_code.Value = 10
    mField_88 = "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from accmst " & "where grp_flag = 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_3e0.ReportFileName = "Acc_Code"
    mField_94 = rs_30!acc_code
    mField_b4 = 65535
    txt_acc_code.Text = "Press F11 Key For ALL A/c In Parent Selection"
    mField_b0 = "INQ."
    Call Proc_00705630()
    rs_30.MoveFirst
End Sub

Private Sub Proc_00a83850()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_48 As Variant
    Dim vVar_a8 As Variant
    If Not ("" = Trim(cbo_3c0)) Then
        If mField_b0 = 0x4f52a8 Then
            If gDbType = 0 Then
                mField_88 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3c0) & "'"
            Else
                mField_88 = vVar_48 & "where upper(name) = '" & UCase(cbo_3c0) & "'"
            End If
            Set rs_30 = New ADODB.Recordset
            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        Else
        End If
        If mField_b0 = "Edit" Then
            If gDbType = 0 Then
                mField_88 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3c0) & "' " & _
                    "  and acc_code <> '" & vVar_a8 & "'"
            Else
                mField_88 = vVar_48 & "where upper(name) = '" & UCase(cbo_3c0) & "' " & _
                    "  and acc_code <> '" & vVar_a8 & "'"
            End If
            Set rs_30 = New ADODB.Recordset
            MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
        End If
    End If
End Sub

Private Sub Proc_00a85150()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
End Sub

Private Sub AddRecord_a85640()
    Dim rs_3c As ADODB.Recordset
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    mField_88 = "select * from addr " & "where acc_code = '" & "'"
    Set rs_3c = New ADODB.Recordset
    mField_88 = "select * from addr_ship " & "where acc_code = '" & "'"
    Set rs_3c = New ADODB.Recordset
    rs_3c.AddNew
    rs_3c!acc_code = mRsCheck!acc_code
    rs_3c!address_1 = cbo_328.Text
    rs_3c!address_2 = cbo_3b8.Text
    rs_3c!address_3 = cbo_3b4.Text
    rs_3c!City = cbo_3b0.Text
    rs_3c!Pin = cbo_3a8.Text
    rs_3c!State = cbo_3ac.Text
    rs_3c!phone_1 = cbo_3a4.Text
    rs_3c!phone_2 = cbo_3a0.Text
    rs_3c!mobile_no = cbo_398.Text
    rs_3c!0x4fecf4 = cbo_39c.Text
    rs_3c!Email = cbo_394.Text
    rs_3c!cst_no = cbo_354.Text
    rs_3c!tin_no = cbo_30c.Text
    rs_3c!sst_no = cbo_358.Text
    rs_3c!pan_no = cbo_360.Text
    rs_3c!ecc_no = cbo_35c.Text
    rs_3c!exc_range = cbo_350.Text
    rs_3c!exc_division = cbo_34c.Text
    rs_3c!exc_coll = Left(cbo_32c.Text, 15)
    rs_3c!cont_pers = cbo_324.Text
    rs_3c!cont_phone1 = cbo_320.Text
    rs_3c!cont_phone2 = cbo_31c.Text
    rs_3c!CONT_FAX = cbo_318.Text
    rs_3c!cont_mobile = cbo_314.Text
    rs_3c!cont_email = cbo_310.Text
    rs_3c.Update
    If "" <> Trim(cbo_Email) Then
        rs_3c.AddNew
        rs_3c!acc_code = mRsCheck!acc_code
        rs_3c!address_1 = cbo_390.Text
        rs_3c!address_2 = cbo_38c.Text
        rs_3c!address_3 = cbo_388.Text
        rs_3c!City = cbo_384.Text
        rs_3c!Pin = cbo_37c.Text
        rs_3c!State = cbo_380.Text
        rs_3c!phone_1 = cbo_378.Text
        rs_3c!phone_2 = cbo_374.Text
        rs_3c!mobile_no = cbo_36c.Text
        rs_3c!0x4fecf4 = cbo_370.Text
        rs_3c!Email = cbo_Email.Text
        rs_3c.Update
    End If
End Sub

Public Sub Data_Assign()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_34 As String
    Dim vVar_110 As Variant
    Dim vVar_44 As Variant
    Dim vVar_80 As Variant
    Call Proc_00705d30()
    mRsAux.MoveFirst
    mRsAux.Find "compon_code = '" & vVar_44 & "'"
    If Not mRsCheck.EOF Then
        mRsCheck.MoveFirst
        mRsCheck.Find "acc_code = '" & vVar_44 & "'"
    End If
    txt_338.Text = Format(0, "########0.00")
    txt_33c.Text = Format(0, "########0.00")
    txt_340.Text = IIf("C" = 0, 0x50199c, 0x5019a8)
    txt_344.Text = IIf("C" = 0, 0x50199c, 0x5019a8)
    Me = "select * from addr " & "where acc_code = '" & "'"
    Set rs_40 = New ADODB.Recordset
    mField_48.Open mField_88, 112, adOpenDynamic, adLockOptimistic
    Me = "select * from addr_ship " & "where acc_code = '" & "'"
    Set rs_40 = New ADODB.Recordset
    mField_4c.Open mField_88, 160, adOpenDynamic, adLockOptimistic
    cbo_3c0.Text = 0
    0.Text = cbo_3c0.Text
    cbo_3bc.Text = Format(Val(0), "########0.00")
    dtp_acc_code.Value = prg_3cc
    mSql.MoveFirst
    mSql.Find "acc_type = '" & "'"
    If Not mSql.EOF Then
        dtp_Name.Value = ""
    End If
    Me = "select * from accgrp " & "where acc_type = '" & "' " & "order by name"
    Call OpenRecordset("select * from accgrp " & "where acc_type = '" & "' " & _
        "order by name", "select * from accgrp " & "where acc_type = '" & "' " & "order by name")
    CrystalReport1.Value = vVar_110
    CrystalReport1.ReportFileName = "grp_code"
    If mField_5c.RecordCount > 0 Then
        mField_5c.MoveFirst
    End If
    mField_5c.Find "grp_code = '" & "' "
    If Not mField_5c.EOF Then
        CrystalReport1.Value = vVar_80
    Else
        CrystalReport1.Value = vVar_110
    End If
    CrystalReport1.Value = vVar_110
    Me = "select * from AgentMst " & "order by name"
    Call OpenRecordset("select * from AgentMst " & "order by name", "select * from AgentMst " & "order by name")
    CrystalReport_3ec.Value = vVar_110
    CrystalReport_3ec.ReportFileName = "AgentCode"
    If mField_60.RecordCount > 0 Then
        mField_60.MoveFirst
    End If
    mField_60.Find "AgentCode = " & CStr(Val(""))
    If Not mField_60.EOF Then
        CrystalReport_3ec.Value = vVar_80
    Else
        CrystalReport_3ec.Value = vVar_110
    End If
    CrystalReport_3ec.Value = vVar_110
    CrystalReport1.Value = vVar_110
    CrystalReport_3ec.Value = vVar_110
    cbo_328.Text = ""
    cbo_3b8.Text = ""
    cbo_3b4.Text = ""
    cbo_3b0.Text = ""
    cbo_3a8.Text = ""
    cbo_3ac.Text = ""
    cbo_3a4.Text = ""
    cbo_3a0.Text = ""
    cbo_398.Text = ""
    cbo_39c.Text = ""
    cbo_394.Text = ""
    cbo_354.Text = ""
    cbo_30c.Text = ""
    cbo_358.Text = ""
    cbo_360.Text = ""
    cbo_35c.Text = ""
    cbo_350.Text = ""
    cbo_34c.Text = ""
    cbo_32c.Text = ""
    cbo_324.Text = ""
    cbo_320.Text = ""
    cbo_31c.Text = ""
    cbo_318.Text = ""
    cbo_314.Text = ""
    cbo_310.Text = ""
    cbo_390.Text = ""
    cbo_38c.Text = ""
    cbo_388.Text = ""
    cbo_384.Text = ""
    cbo_37c.Text = ""
    cbo_380.Text = ""
    cbo_378.Text = ""
    cbo_374.Text = ""
    cbo_36c.Text = ""
    cbo_370.Text = ""
    cbo_Email.Text = ""
    Call Proc_00707b50()
    If mField_60.RecordCount <> 94 Then
    Else
        sVar_34 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00a96d30()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_b0 = 0x4f52a8
    sVar_14 = "ACCMST"
    mField_98 = 0
    Call Proc_00705630()
    ctl_3dc.WindowTitle = 0
    cbo_3c0.Text = "New Account"
    cbo_3c0.AddItem ctl_3dc
End Sub

Private Sub Proc_00a96ff0()
    Dim sVar_14 As String
    If "Y" = mRsCheck!sys_flag Then
        MsgBox "You Can't Edit System Group", 64, "Group Not Deleted"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_b0 = "Edit"
        Call Proc_00705630()
        mField_94 = mRsCheck!acc_code
        mRsAux.MoveFirst
        mRsAux.Find "parent_code = '" & mRsCheck!acc_code & "'"
        cbo_3c0.AddItem ctl_3dc
    End If
End Sub

Private Sub QueryData_a976e0()
    Dim sSqlQuery As String
    Dim vVar_e0 As Variant
    If gVar_18930f6 = 0 Then
    Else
        mField_94 = mRsCheck!acc_code
        mField_88 = "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & "' " & _
            "   or acc_code_sl = '" & mRsCheck!acc_code & "' "
        Call OpenRecordsetCon(mField_54, "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & _
            "' " & "   or acc_code_sl = '" & mRsCheck!acc_code & "' ", gCon)
        If Not (mField_54.RecordCount) Then
            MsgBox "Addons Account Defination Found : " & mField_54!Name & _
                "First Remove Addons Defination", 64, "Message"
        Else
            mField_88 = mField_94
            Call OpenRecordsetCon(mField_58, mField_94, gCon)
            If Not (mField_58.RecordCount) Then
                MsgBox "Item Relation Defination Found : " & mField_58!Name & _
                    "First Remove Item Relation Defination", 64, "Message"
            Else
                mRsAux.MoveFirst
                mRsAux.Find vVar_e0 & "'"
                If 0 <> mField_58!Name Then
                Else
                    If 0 <> "" Then
                    Else
                        If "Y" = mField_58!Name Then
                            MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                        Else
                            MsgBox "Do You Want To Delete Current Record " & "You Can't Delete System Group" & _
                                "Account Name :  " & "Message", 36, "Confirmation"
                            gCon.BeginTrans
                            mRsAux.MoveFirst
                            MsgBox "You Can't Delete System Group", 64, "Group Not Deleted"
                            mField_94 = "You Can't Delete System Group"
                            Call Proc_00705d30()
                            mField_b0 = "INQ."
                            MsgBox "To Remove Group First Remove All Account Under Group", 64, "Message"
                        End If
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "select * from item "
End Sub

Private Sub AddRecord_a99240()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_44 As Variant
    If "" = Trim(cbo_3c0) Then
        MsgBox "Invalid A/c Name", 64, "Message"
    Else
        If mField_b0 = 0x4f52a8 Then
            If gDbType = 8 Then
                mField_88 = "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3c0) & "'"
            Else
                mField_88 = vVar_44 & "where upper(name) = '" & UCase(cbo_3c0) & "'"
            End If
            Set rs_30 = New ADODB.Recordset
            rs_30.Open vVar_44 & "where upper(name) = '" & UCase(cbo_3c0) & _
                "'", gCon, adOpenDynamic, adLockOptimistic
            If Not rs_30.EOF Then
                gCon.BeginTrans
                mRsCheck.AddNew
                mRsCheck!acc_code = mField_98
                mRsCheck!0x4f321c = 0
                mRsAux.AddNew
                mRsAux!parent_code = mField_94
                mRsAux!compon_code = mField_98
                mRsAux.Update
                mRs!no_1 = Val(Right(mField_98, 9))
                mRs.Update
                mField_88 = mRsCheck!Name
                mRsCheck.Requery
                mField_ac = mField_b0
            Else
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                ctl_3dc.WindowTitle = 0
            End If
            If mField_b0 = "Edit" Then
                mField_88 = mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_3c0) & "' " & _
                    "  and acc_code <> '" & mRsCheck!acc_code & "'"
                Set rs_30 = New ADODB.Recordset
                rs_30.Open mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_3c0) & "' " & _
                    "  and acc_code <> '" & mRsCheck!acc_code & "'", gCon, adOpenDynamic, adLockOptimistic
                If Not rs_30.EOF Then
                    gCon.BeginTrans
                    mField_ac = mField_b0
                    mField_b0 = "INQ."
                    gCon.CommitTrans
                    Call Proc_00705630()
                    Call Proc_0070dd40(ctl_3f0, 0)
                    If gVar_1893278 <> 0 Then
                        Call Proc_00717960()
                        MsgBox "Account Name Already Exist In Master", 64, "Duplicate Entry"
                        ctl_3dc.WindowTitle = 0
                        cbo_3c0.AddItem ctl_3dc
                    Else
                        Call Proc_0070dd40(ctl_3f0, 0)
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00a9a8a0()
    mField_b0 = "INQ."
    mRsCheck.MoveFirst
    mField_b0 = "INQ."
    mRsCheck.MoveLast
End Sub
