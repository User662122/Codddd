VERSION 5.00
Begin VB.Form frmAddon
   Caption         =   "frmAddon"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_308
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin MSComctlLib.ProgressBar prg_334
   End
   Begin VB.CheckBox chk_344
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_34c
   End
End
Attribute VB_Name = "frmAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAddon (Forms/Masters/frmAddon.frm)
' SQL/ADO Procs : 14 (Total Procedures in Binary: 37)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00ef5a70()
    On Error GoTo ErrHandler
    mRsAux.MoveFirst
    mRsAux.Find "name = '" & ctl_340.Value & "'"
    If mRsAux.EOF Then
        MsgBox "Please Select Addons From List", 64, "message"
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "Proc_00ef5a70", Err.Number, Err.Description)
End Sub

Private Sub Proc_00ef6400()
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport1.Value)) Then
        mRsTemp.MoveFirst
        mRsTemp.Find "acc_code = '" & CrystalReport1.Value & "'"
        If mRsTemp.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "Proc_00ef6400", Err.Number, Err.Description)
End Sub

Private Sub Proc_00ef6a60()
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport_34c.Value)) Then
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & CrystalReport_34c.Value & "'"
        If mField_44.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "Proc_00ef6a60", Err.Number, Err.Description)
End Sub

Private Sub QueryData_ef70c0()
    Dim rs_30 As ADODB.Recordset
    mField_6c = "update comploc set mst_flag = '0'"
    Do
        mField_6c = "select * from comploc " & "where companyno = " & chk_344.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_6c = "select * from control"
                Call OpenRecordsetCon(mField_5c, "select * from control", gConTarget)
                mField_6c = "select a.*,ucase(name) AS UNAME from AddOns a order by AddOns"
                Call OpenRecordsetCon(0, "select a.*,ucase(name) AS UNAME from AddOns a order by AddOns", gConTarget)
                mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
                Call OpenRecordsetCon(mField_60, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", gCon)
                Call OpenRecordsetCon(0, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", gConTarget)
                MsgBox "A/c Not Assign To ADDONS => " & " " & "uname = '" & UCase(0) & "'", 64, "Message"
                MsgBox "Sales A/c Not Assign To ADDONS => " & " " & "uname = '" & UCase(0) & "'", 64, "Message"
            Loop
        Loop
    Loop
    Call Proc_0070dd40(mshf_308, 0)
End Sub

Private Sub PrintReport_efa6b0()
    Dim vVar_3c As Variant
    Dim vVar_60 As Variant
    Dim vVar_b8 As Variant
    Dim vVar_c0 As Variant
    On Error GoTo ErrHandler
    If 0x1893170 = vVar_b8 Then
        mField_6c = CrystalReport1.Value
        mRsTemp.Requery
        CrystalReport1.Value = vVar_b8
        CrystalReport1.ReportFileName = "Acc_Code"
        CrystalReport1.Value = vVar_b8
        mField_6c = CrystalReport_34c.Value
        mField_44.Requery
        CrystalReport_34c.Value = vVar_b8
        CrystalReport_34c.ReportFileName = "Acc_Code"
        CrystalReport_34c.Value = vVar_b8
    Else
        If CrystalReport_34c = gVar_1893180 Then
            If "CBOPURACC" = UCase(mshf_308) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    mField_6c = CrystalReport_34c.Value
                    mRsTemp.Requery
                    CrystalReport1.Value = vVar_c0
                    CrystalReport1.Value = vVar_60
                    mField_44.Requery
                    CrystalReport_34c.Value = vVar_c0
                Else
                    If "CBOSALACC" = UCase(0) Then
                        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                            mField_6c = vVar_3c.Value
                            mRsTemp.Requery
                            CrystalReport1.Value = vVar_c0
                            mField_44.Requery
                            CrystalReport_34c.Value = vVar_c0
                            CrystalReport_34c.Value = vVar_60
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
    Call Error_Log("frmAddon", "PrintReport_efa6b0", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_efc490()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_60 As Variant
    Dim vVar_6c As Variant
    Dim vVar_c0 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_6c = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_38.EOF Then
            If 0x4f2078 = rs_38!mst_flag Then
            Else
                vVar_6c.Value = 0
            End If
            rs_38.MoveNext
        End If
    Loop
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    mField_6c = "select * from Addons " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from Addons " & "order by name", gCon)
    mField_6c = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mRsTemp, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    CrystalReport1.Value = vVar_c0
    CrystalReport1.ReportFileName = "Acc_Code"
    CrystalReport1.Value = vVar_60
    mField_6c = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_44, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    CrystalReport_34c.Value = vVar_c0
    CrystalReport_34c.ReportFileName = "Acc_Code"
    CrystalReport_34c.Value = vVar_60
    mField_7c = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    Call Proc_00705630()
    If Not mRsAux.EOF Then
        sVar_20 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "PrintReport_efc490", Err.Number, Err.Description)
End Sub

Private Sub QueryData_efe7b0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(ctl_350.Text)) Then
        If mField_7c = 0x4f52a8 Then
            mField_6c = "select * from Addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from Addons " & "where ucase(name) = '" & _
                UCase(ctl_350.Text) & "'", gCon)
            If mRsCheck.EOF <> mRsCheck Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
        End If
        If mField_7c = "Edit" Then
            mField_6c = "select * from addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & "' " & _
                "  and addons <> " & mRsAux!addons
            Call OpenRecordsetCon(0, "select * from addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & _
                "' " & "  and addons <> " & mRsAux!addons, gCon)
            If rsTemp.EOF <> Me Then
                MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "QueryData_efe7b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00eff270()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "Proc_00eff270", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_eff8d0()
    On Error GoTo ErrHandler
    mRsAux!Name = ctl_350.Text
    If "" = Trim(CrystalReport1.Value) Then
        mRsAux!acc_code = ""
    Else
        mRsAux!acc_code = CrystalReport1.Value
    End If
    If "" = Trim(CrystalReport_34c.Value) Then
    Else
        mRsAux!acc_code_sl = CrystalReport_34c.Value
    End If
    mRsAux!def_sign = "-"
    mRsAux!disp_sr = Val(ctl_33c.Text)
    mRsAux!FieldName = ctl_358.Text
    mField_6c = ""
    Do
        mField_6c = Left(ctl_33c.Text, 1)
    Loop
    mRsAux!flag = Left(ctl_33c.Text, 1)
    mRsAux.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "SaveRecord_eff8d0", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim sVar_2c As String
    Dim sVar_38 As String
    Dim vVar_74 As Variant
    Dim vVar_a4 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_2c = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    CrystalReport1.Value = vVar_a4
    CrystalReport_34c.Value = vVar_a4
    mRsTemp.MoveFirst
    mRsTemp.Find "acc_code = '" & "'"
    If Not mRsTemp.EOF Then
        CrystalReport1.Value = vVar_74
    End If
    mField_44.MoveFirst
    mField_44.Find "acc_code = '" & "'"
    If Not mField_44.EOF Then
        CrystalReport_34c.Value = vVar_74
    End If
    Call Proc_00707b50()
    If mRsAux.RecordCount <> 94 Then
    Else
        sVar_38 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_f02de0()
    Dim sVar_14 As String
    If Not ("" = Trim(ctl_350.Text)) Then
        mField_6c = "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & _
            "   or acc_code = '" & mRsAux!acc_code_sl & "' "
        Call OpenRecordsetCon(mField_48, "select * from eff " & "where acc_code = '" & mRsAux!acc_code & _
            "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' ", gCon)
        If mField_48.RecordCount > 0 Then
            MsgBox "Addons Ledger Entry Exist, You Can't Edit Addons", 64, "Message"
        End If
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_7c = "Edit"
        Call Proc_00705630()
    End If
End Sub

Private Sub QueryData_f03380()
    Dim vVar_b8 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(ctl_350.Text)) Then
        mField_6c = "select * from eff " & "where acc_code = '" & ctl_350.Text & "' " & "   or acc_code = '" & _
            0!acc_code_sl & "' "
        Call OpenRecordsetCon(mField_48, "select * from eff " & "where acc_code = '" & ctl_350.Text & "' " & _
            "   or acc_code = '" & 0!acc_code_sl & "' ", gCon)
        If Not (mField_48.RecordCount) Then
            MsgBox "Addons Ledger Entry Exist, You Can't Delete Addons", 64, "Message"
        Else
            MsgBox "select * from eff " & "where acc_code = '" & ctl_350.Text & "' " & _
                "   or acc_code = '", vVar_b8, mRsAux!Name
            If MsgBox "select * from eff " & "where acc_code = '" & ctl_350.Text & "' " & "   or acc_code = '", vVar_b8, mRsAux!Name = 7 Then
                Call Proc_00705d30()
                mField_7c = "INQ."
            Else
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "QueryData_f03380", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_f03ed0()
    Dim vVar_d8 As Variant
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" <> Trim(CrystalReport1.Value) Then
                mRsTemp.MoveFirst
                mRsTemp.Find "acc_code = '" & CrystalReport1.Value & "'"
                If mRsTemp.EOF Then
                    MsgBox "Invalid Account for purchase", 64, "Invalid Account"
                Else
                    If "Y" = mRsTemp!grp_flag Then
                        MsgBox "Purchase account defined as a group", 64, "Restriction"
                    Else
                        If "" <> Trim(CrystalReport_34c.Value) Then
                            mField_44.MoveFirst
                            mField_44.Find "acc_code = '" & CrystalReport_34c.Value & "'"
                            MsgBox "Invalid Account for sales ", 64, "Invalid Account"
                            MsgBox "Sales account defined as a group", 64, "Restriction"
                        Else
                            mField_6c = "select * from addons " & "where ucase(name) = '" & _
                                UCase(ctl_350.Text) & "'"
                            Call OpenRecordsetCon(mRsCheck, "select * from addons " & _
                                "where ucase(name) = '" & UCase(ctl_350.Text) & "'", gCon)
                            gCon.BeginTrans
                            mRsAux.AddNew
                            mRsAux!addons = mField_74
                            mRs!no_1 = Val(mField_74)
                            mRs.Update
                            mField_78 = mField_7c
                            mField_7c = "INQ."
                            mField_6c = "select * from addons " & "where ucase(name) = '" & _
                                UCase(ctl_350.Text) & "' " & "  and addons <> " & mRsAux!addons
                            Call OpenRecordsetCon(mRsCheck, "select * from addons " & _
                                "where ucase(name) = '" & UCase(ctl_350.Text) & "' " & "  and addons <> " & _
                                mRsAux!addons, gCon)
                            gCon.BeginTrans
                            mField_78 = "INQ."
                            MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
                            Call Proc_00705630()
                            CrystalReport1.Value = vVar_d8
                            CrystalReport_34c.Value = vVar_d8
                            mField_7c = "INQ."
                            gCon.CommitTrans
                            Call Proc_0070dd40(mshf_308, 0)
                            Call Proc_00717960()
                            Call Proc_0070dd40(mshf_308, 0)
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddon", "AddRecord_f03ed0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00f05780()
    mField_7c = "INQ."
    mRsAux.MoveFirst
    mField_7c = "INQ."
    mRsAux.MoveLast
End Sub
