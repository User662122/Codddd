VERSION 5.00
Begin VB.Form frmGrpChg
   Caption         =   "frmGrpChg"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin VB.TextBox txt_304
   End
   Begin VB.TextBox txt_308
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.CheckBox chk_318
   End
   Begin VB.CheckBox chk_31c
   End
End
Attribute VB_Name = "frmGrpChg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmGrpChg (Forms/Masters/frmGrpChg.frm)
' SQL/ADO Procs : 11 (Total Procedures in Binary: 18)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_8ff0a0 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c8 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_008ff2a0()
    On Error GoTo ErrHandler
    mField_48.MoveFirst
    mField_48.Find "name = '" & CrystalReport1.Value & "'"
    If mField_48.EOF Then
        MsgBox "Please Select A/c For Group From List", 64, "Message"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "Proc_008ff2a0", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_8ff690()
    Dim rs_38 As ADODB.Recordset
    Dim vVar_50 As Variant
    On Error GoTo ErrHandler
    mField_4c = "select * from AccMst " & "where grp_flag = 'Y' " & "order by name"
    mField_4c = "select * from AccMst " & "order by name"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_50
    CrystalReport1.ReportFileName = "Acc_Code"
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "PrintReport_8ff690", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_8fff20()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim sVar_24 As String
    Dim vVar_5c As Variant
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst order by name", gCon, adOpenDynamic, adLockOptimistic
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from AccMst order by name", gCon, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_6c
    CrystalReport1.ReportFileName = "Acc_Code"
    CrystalReport1.Value = vVar_5c
    mField_58 = rs_38!acc_code
    sVar_24 = 0
    sVar_20 = 0
    Call RebuildAccountHierarchy()
    Call Proc_00705d30()
    sVar_20 = "01000000001"
    Call Proc_00706fc0()
    mField_80 = "INQ."
    Call Proc_00705630()
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "PrintReport_8fff20", Err.Number, Err.Description)
End Sub

Private Sub Proc_00900710()
    If mField_80 <> "INQ." Then
        MsgBox "Last Transaction Not Complited", 64, "Message"
    Else
        If mField_7c <> 0 Then
            mRsCheck.Requery
            Call UpdateBOMLevel_Tree()
        End If
    End If
End Sub

Private Sub Proc_009008b0()
    On Error GoTo ErrHandler
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & Trim(0) & "'"
    mField_58 = 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "Proc_009008b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00901860()
    On Error GoTo ErrHandler
    mField_58 = 0
    mRsCheck.MoveFirst
    mRsCheck.Find "acc_code = '" & Trim(0) & "'"
    If Not mRsCheck.EOF Then
    Else
        Call Proc_00705d30()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "Proc_00901860", Err.Number, Err.Description)
End Sub

Private Sub Proc_00901c90()
    MsgBox "Update Line Level ? ", 4
    If Me <> 0 Then
        Call UpdateBOMLevel_Tree()
    End If
End Sub

Private Sub QueryData_901e10()
    Dim vVar_50 As Variant
    Dim vVar_54 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If Not ("A000000005" < vVar_50) Then
        mField_4c = "select * from accbom " & "where compon_code = '" & vVar_50 & "'"
        Call OpenRecordset(0, "select * from accbom " & "where compon_code = '" & vVar_50 & "'")
        If Not (rsTemp.RecordCount) Then
            mField_4c = "select * from accmst " & "where acc_code = '" & rsTemp!parent_code & "'"
            Call OpenRecordset(mRsTemp, "select * from accmst " & "where acc_code = '" & rsTemp!parent_code & "'")
            If Not (mRsTemp.RecordCount) Then
                MsgBox "Data Error", 16, "Error"
            Else
                txt_304.Text = ('IAT', '__vbaVarDup')!Name
                CrystalReport1.Value = vVar_54
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "QueryData_901e10", Err.Number, Err.Description)
End Sub

Private Sub Proc_00902830()
    Dim sVar_14 As String
    If Not ("" = Trim(txt_304)) Then
        If "A100000001" <> mRsCheck!acc_code Then
            MsgBox "You Can't Edit System Group", 64, "Group Not Deleted"
        Else
            sVar_14 = "00011000001"
            Call Proc_00706fc0()
            mField_80 = "Edit"
            Call Proc_00705630()
            gCon.BeginTrans
        End If
    End If
End Sub

Private Sub Proc_00902e00()
    Dim sVar_14 As String
    sVar_14 = "01000000001"
    Call Proc_00706fc0()
    mField_80 = "INQ."
    Call Proc_00705630()
    gCon.RollbackTrans
End Sub

Private Sub QueryData_902fb0()
    Dim rs_6c As ADODB.Recordset
    Dim sVar_54 As String
    Dim sVar_58 As String
    Dim vVar_a8 As Variant
    On Error GoTo ErrHandler
    mField_7c = 65535
    If CrystalReport1.Value <> 0 Then
        MsgBox "Account And Group Must Be Different", 64, "Message"
    End If
    mField_4c = "select * from accmst " & "where name = '" & CrystalReport1.Value & "'"
    Call OpenRecordset(mRsTemp, "select * from accmst " & "where name = '" & CrystalReport1.Value & "'")
    MsgBox "Invalid Group Name", 64, "Message"
    mField_4c = "select * from eff " & "where acc_code = '" & CrystalReport1.Value & "'"
    Call OpenRecordset(mField_44, "select * from eff " & "where acc_code = '" & CrystalReport1.Value & "'")
    mField_4c = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_6c = New ADODB.Recordset
    If 0 <> CrystalReport1.Value Then
        MsgBox "Op. Bal. Exist  Can't Make As Group", 64, "Message"
    End If
    mField_88 = "Op. Bal. Exist  Can't Make As Group"
    Do
        Call Proc_00707580()
        Call Proc_00707660()
        Call Proc_00707580()
        Call Proc_00707660()
        mField_88 = "Op. Bal. Exist  Can't Make As Group"
        If "A000000000" = "Op. Bal. Exist  Can't Make As Group" Then
            mField_88 = "Op. Bal. Exist  Can't Make As Group"
        End If
    Loop
    mField_88 = vVar_a8
    If Not (IsNull(0)) Then
        mField_4c = "select * from accbom " & "where parent_code = '" & _
            "Op. Bal. Exist  Can't Make As Group" & "' " & "  and compon_code <> '" & vVar_a8 & "'"
        Call OpenRecordset(mRsAux, "select * from accbom " & "where parent_code = '" & _
            "Op. Bal. Exist  Can't Make As Group" & "' " & "  and compon_code <> '" & vVar_a8 & "'")
    Else
    End If
    mField_88 = CrystalReport1.Value
    Do
        If Not (IsNull(0)) Then
            Call Proc_00707580()
            Call Proc_00707660()
            Call Proc_00707580()
            Call Proc_00707660()
        End If
        mField_88 = CrystalReport1.Value
        If "A000000000" = CrystalReport1.Value Then
            mField_88 = CrystalReport1.Value
        End If
    Loop
    Call Proc_00705630()
    sVar_54 = "01000000001"
    Call Proc_00706fc0()
    mField_80 = "INQ."
    sVar_58 = 0
    sVar_54 = 0
    Call RebuildAccountHierarchy()
    Call Proc_00705d30()
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrpChg", "QueryData_902fb0", Err.Number, Err.Description)
End Sub
