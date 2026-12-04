VERSION 5.00
Begin VB.Form frmGrp
   Caption         =   "frmGrp"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSComCtl2.DTPicker dtp_308
   End
   Begin VB.ComboBox cbo_Name
   End
   Begin VB.TextBox txt_310
   End
   Begin VB.CheckBox chk_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_324
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmGrp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmGrp (Forms/Masters/frmGrp.frm)
' SQL/ADO Procs : 13 (Total Procedures in Binary: 34)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1ec As Variant
Private mField_204 As Variant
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
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_007fa0a0()
    On Error GoTo ErrHandler
    mField_44.MoveFirst
    mField_44.Find "name = '" & dtp_308.Value & "'"
    If mField_44.EOF Then
        MsgBox "Invalid Type", 64, "Message"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "Proc_007fa0a0", Err.Number, Err.Description)
End Sub

Private Sub Proc_007fa540()
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(CrystalReport1)) Then
        If mField_48.RecordCount > 0 Then
            mField_48.MoveFirst
        End If
        mField_48.Find "name = '" & CrystalReport1.Value & "' "
        If mField_48.EOF Then
            MsgBox "Please Select Agent From List", 64, "Message"
            CrystalReport1.Value = vVar_80
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "Proc_007fa540", Err.Number, Err.Description)
End Sub

Private Sub Proc_007fad00()
    mRsAux.MoveFirst
    mRsAux.Find "name = '" & cbo_31c.Value & "'"
    If mRsAux.EOF Then
        MsgBox "Please Select Group From List", 64, "Message"
    Else
        cbo_Name.Text = cbo_31c.Value
    End If
End Sub

Private Sub QueryData_7fb690()
    Dim rs_30 As ADODB.Recordset
    mField_68 = "update comploc set mst_flag = '0'"
    Do
        mField_68 = "select * from comploc " & "where companyno = " & chk_318.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_68 = "select * from control"
                Call OpenRecordsetCon(0, "select * from control", gConTarget)
                mField_68 = "select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code"
                Call OpenRecordsetCon(mField_54, "select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code", gConTarget)
                mField_68 = "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode"
                Call OpenRecordsetCon(0, "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode", gCon)
                Call OpenRecordsetCon(mField_60, "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode", gConTarget)
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_320, 0)
End Sub

Private Sub PrintReport_7fe310(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    If 0x1893170 = pArg1 Then
        mField_68 = CrystalReport1.Value
        mField_48.Requery
        CrystalReport1.Value = vVar_80
        CrystalReport1.ReportFileName = "AgentCode"
        CrystalReport1.Value = vVar_80
    Else
        If "CBOAGENT" = UCase(0) Then
            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                mField_48.Requery
                CrystalReport1.Value = vVar_80
                CrystalReport1.ReportFileName = "Agentcode"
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
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "PrintReport_7fe310", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_7ff0e0()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_5c As Variant
    Dim vVar_c0 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_68 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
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
    mField_68 = "select * from AgentMst " & "order by name"
    Call OpenRecordset(mField_48, "select * from AgentMst " & "order by name")
    CrystalReport1.Value = vVar_c0
    CrystalReport1.ReportFileName = "AgentCode"
    CrystalReport1.Value = vVar_c0
    mField_68 = "select * from AccGrp " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from AccGrp " & "order by name", gCon)
    mField_68 = "select * from Acc_type " & "where acc_type <= '02' " & "Order By Acc_type"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from Acc_type " & "where acc_type <= '02' " & _
        "Order By Acc_type", gCon, adOpenDynamic, adLockOptimistic
    rs_38.MoveFirst
    Do
        If Not rs_38.EOF Then
            rs_38.MoveNext
        End If
    Loop
    mField_74 = "INQ."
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
    Call Error_Log("frmGrp", "PrintReport_7ff0e0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_8008c0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_Name)) Then
        If mField_74 = 0x4f52a8 Then
            mField_68 = "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from AccGrp " & "where ucase(name) = '" & _
                UCase(cbo_Name) & "'", gCon)
            If mRsCheck.EOF Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Do
                If mField_74 = "Edit" Then
                    mField_68 = "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & _
                        "  and Grp_Code <> '" & mRsAux!grp_code & "' "
                    Call OpenRecordsetCon(0, "select * from AccGrp " & "where ucase(name) = '" & _
                        UCase(cbo_Name) & "' " & "  and Grp_Code <> '" & mRsAux!grp_code & "' ", gCon)
                    If rsTemp.EOF Then
                        MsgBox "Group Name Already Exist In Master", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "QueryData_8008c0", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_801270(ByRef pArg1 As Variant)
    On Error GoTo ErrHandler
    mRs.MoveFirst
    mRs.Find "prog_name = '" & pArg1 & "'"
    If mRs.EOF Then
        mRs.AddNew
        mRs!prog_name = pArg1
        mRs!Series = 0x502c98
        mRs!no_1 = 0
        mRs.Find "prog_name = '" & pArg1 & "'"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "AddRecord_801270", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_801b40()
    On Error GoTo ErrHandler
    mRsAux!Name = cbo_Name.Text
    mRsAux!agentcode = CrystalReport1!agentcode
    mRsAux!agentcode = 0
    mRsAux.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "SaveRecord_801b40", Err.Number, Err.Description)
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_5c As Variant
    Dim vVar_7c As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        mField_44.MoveFirst
        mField_44.Find "acc_type = '" & "'"
        If Not mField_44.EOF Then
            dtp_308.Value = 0x428cb6
        End If
        cbo_Name.Text = 0
        If mField_48.RecordCount > 0 Then
            mField_48.MoveFirst
        End If
        mField_48.Find "AgentCode = " & CStr(Val(""))
        If Not mField_48.EOF Then
            CrystalReport1.Value = vVar_5c
        Else
            CrystalReport1.Value = vVar_7c
        End If
        Call Proc_00707b50()
        If mField_48.RecordCount <> 94 Then
        Else
            sVar_34 = "Data Assign"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00803c40()
    Dim vVar_70 As Variant
    Dim vVar_a0 As Variant
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_Name)) Then
        MsgBox "Do You Want To Delete Current Record " & cbo_Name & vVar_70 & "Group Name  :  " & _
            vVar_a0, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & cbo_Name & vVar_70 & "Group Name  :  " & vVar_a0, 36, "Confirmation" = 7 Then
            Call Proc_00705d30()
            mField_74 = "INQ."
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "Proc_00803c40", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_804350()
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If mField_74 = 0x4f52a8 Then
                mField_68 = "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "'"
                Call OpenRecordsetCon(mRsCheck, "select * from AccGrp " & "where ucase(name) = '" & _
                    UCase(cbo_Name) & "'", gCon)
                mRsAux.AddNew
                mRsAux!grp_code = mField_6c
                mRs!no_1 = Val(Right(mField_6c, 9))
                mRs.Update
                mField_70 = mField_74
                mField_74 = "INQ."
            End If
            If "INQ." = "Edit" Then
                mField_68 = "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & _
                    "  and Grp_Code <> '" & mRsAux!grp_code & "'"
                Call OpenRecordsetCon(mRsCheck, "select * from AccGrp " & "where ucase(name) = '" & _
                    UCase(cbo_Name) & "' " & "  and Grp_Code <> '" & mRsAux!grp_code & "'", gCon)
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Call Proc_00705630()
            mField_74 = "INQ."
            gCon.CommitTrans
            If -1 <> 0 Then
                If gVar_1893278 <> 0 Then
                    Call Proc_00717960()
                    MsgBox "Group Name Already Exist In Master", 64, "Duplicate Entry"
                    cbo_Name.AddItem 0x804fea
                Else
                    Call Proc_0070dd40(cbo_Name, 8)
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmGrp", "AddRecord_804350", Err.Number, Err.Description)
End Sub

Private Sub Proc_00805000()
    mField_74 = "INQ."
    mRsAux.MoveFirst
    mField_74 = "INQ."
    mRsAux.MoveLast
End Sub
