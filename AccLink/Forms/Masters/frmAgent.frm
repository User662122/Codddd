VERSION 5.00
Begin VB.Form frmAgent
   Caption         =   "frmAgent"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.Label lbl_300
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_agentcode
   End
   Begin VB.ComboBox cbo_Name
   End
   Begin VB.ComboBox cbo_address_1
   End
   Begin VB.ComboBox cbo_address_2
   End
   Begin VB.ComboBox cbo_address_3
   End
   Begin VB.ComboBox cbo_City
   End
   Begin VB.ComboBox cbo_State
   End
   Begin VB.ComboBox cbo_phone_1
   End
   Begin VB.ComboBox cbo_phone_2
   End
   Begin VB.ComboBox cbo_Email
   End
   Begin VB.ComboBox cbo_comm_per
   End
   Begin VB.CheckBox chk_344
   End
   Begin VB.ComboBox cbo_348
   End
End
Attribute VB_Name = "frmAgent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAgent (Forms/Masters/frmAgent.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 28)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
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
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0113acc0()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    mRs.Find "Name = '" & cbo_348.Value & "'"
    If mRs.EOF Then
        MsgBox "Please Select Agent Name From List", 64, "Message"
    Else
        cbo_Name.Text = cbo_348.Value
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "Proc_0113acc0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_113b2d0()
    Dim rs_30 As ADODB.Recordset
    mField_58 = "update comploc set mst_flag = '0'"
    Do
        mField_58 = "select * from comploc " & "where companyno = " & chk_344.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_58 = "select * from control"
                Call OpenRecordsetCon(mSql, "select * from control", gConTarget)
                mField_58 = "select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode", gConTarget)
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_308, 0)
End Sub

Private Sub QueryData_113e640()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_58 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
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
    mField_58 = "select * from Control"
    Call OpenRecordsetCon(mRsCheck, "select * from Control", gCon)
    mField_58 = "select * from AgentMst order by AgentCode"
    Call OpenRecordsetCon(mRs, "select * from AgentMst order by AgentCode", gCon)
    mField_60 = "INQ."
    If Not (mRs.RecordCount) Then
        mRs.MoveLast
    End If
    Call Proc_00705630()
    If Not mRs.EOF Then
        sVar_20 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mRsCheck.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "QueryData_113e640", Err.Number, Err.Description)
End Sub

Private Sub QueryData_113f7e0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_Name)) Then
        cbo_Name.Text = Trim(cbo_Name)
        If mField_60 = 0x4f52a8 Then
            mField_58 = "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & "' "
            Call OpenRecordsetCon(mRsAux, "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & _
                "' ", gCon)
            If mRsAux.EOF <> mRsAux Then
                MsgBox "Duplicate Agent Name Found In Master", 64, "Duplicate Entry"
            Else
            End If
            If mField_60 = "Edit" Then
                mField_58 = "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & "' " & _
                    "  and AgentCode <> " & mRs!agentcode
                Call OpenRecordsetCon(__vbaVarDup, "select * from AgentMst " & "where Name = '" & _
                    Trim(cbo_Name) & "' " & "  and AgentCode <> " & mRs!agentcode, gCon)
                If ('IAT', '__vbaVarDup').EOF Then
                    MsgBox "Agent Name Already Exist In Master", 64, "Duplicate Entry"
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "QueryData_113f7e0", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_1140230()
    On Error GoTo ErrHandler
    gCon.BeginTrans
    mRs!agentcode = cbo_agentcode
    mRs!Name = cbo_Name.Text
    mRs!address_1 = cbo_address_1.Text
    mRs!address_2 = cbo_address_2.Text
    mRs!address_3 = cbo_address_3.Text
    mRs!City = cbo_City.Text
    mRs!State = cbo_State.Text
    mRs!phone_1 = cbo_phone_1.Text
    mRs!phone_2 = cbo_phone_2.Text
    mRs!0x4fecf4 = cbo_30c.Text
    mRs!Email = cbo_Email.Text
    mRs!comm_per = Val(cbo_comm_per.Text)
    mRs.Update
    gCon.CommitTrans
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "SaveRecord_1140230", Err.Number, Err.Description)
End Sub

Private Sub Proc_01142040()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_60 = 0x4f52a8
    Call Proc_00705630()
    mRsCheck.MoveFirst
    mRsCheck.Find "Prog_Name = '" & "AgentCode" & "'"
    cbo_agentcode.Text = (mRsCheck!No_1 + 1)
    cbo_Name.AddItem 0
End Sub

Private Sub Proc_011425a0()
    Dim rs_38 As ADODB.Recordset
    On Error GoTo ErrHandler
    mField_58 = "select id_no from pth " & "where agentcode = " & mRs!agentcode
    Set rs_38 = New ADODB.Recordset
    MsgBox "Transaction Exist Can't Delete Agent", 64, "Data Found"
    MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
    If MsgBox "Do You Want To Delete Current Record", 36, "Delete Message" = 7 Then
        Call Proc_00705d30()
        mField_60 = "INQ."
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "Proc_011425a0", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_1142d20()
    Dim vVar_dc As Variant
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_agentcode) Then
                MsgBox "Agent Code cannot be blank", 64, "Save Message"
                Do
                    If "" = Trim(cbo_Name) Then
                        MsgBox cbo_Name, 64, Trim(cbo_Name)
                    Else
                        If mField_60 = 0x4f52a8 Then
                            mField_58 = "select * from AgentMst where AgentCode = " & cbo_agentcode.Text
                            Call OpenRecordsetCon(mRsAux, "select * from AgentMst where AgentCode = " & _
                                cbo_agentcode.Text, gCon)
                            If Not mRsAux.EOF Then
                                mField_58 = "select * from AgentMst where Name = '" & cbo_Name.Text & "'"
                                Call OpenRecordsetCon(mRsAux, "select * from AgentMst where Name = '" & _
                                    cbo_Name.Text & "'", gCon)
                                mRs.AddNew
                                mRsCheck!No_1 = (mRsCheck!No_1 + 1)
                                mField_5c = mField_60
                                mField_60 = "INQ."
                                MsgBox "Duplicate Agent Name Found In Master", 64, "Save Message"
                            End If
                        End If
                    End If
                Loop
            End If
            MsgBox "Duplicate Agent Code Found In Master", 64, "Save Message"
        Else
            If mField_60 = "Edit" Then
                mField_58 = "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & "' " & _
                    "  and AgentCode <> " & mRs!agentcode
                Call OpenRecordsetCon(mRsAux, "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & _
                    "' " & "  and AgentCode <> " & mRs!agentcode, gCon)
                mField_5c = mField_60
            End If
            Call Proc_00705630()
            mField_60 = "INQ."
            mRs.MoveLast
            Call Proc_0070dd40(ctl_308, 0)
            If gVar_1893278 <> 0 Then
                chk_344.Value = vVar_dc
                MsgBox "This Agent Name Already Exist In Master", 64, "Save Message"
                cbo_Name.AddItem 0x114426b
            Else
                Call Proc_0070dd40(cbo_Name, 8)
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAgent", "AddRecord_1142d20", Err.Number, Err.Description)
End Sub
