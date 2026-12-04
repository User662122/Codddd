VERSION 5.00
Begin VB.Form frmAddonOth
   Caption         =   "frmAddonOth"
   Begin VB.CommandButton cmd_300
   End
   Begin VB.CheckBox chk_mst_flag
   End
   Begin VB.TextBox txt_Name
   End
End
Attribute VB_Name = "frmAddonOth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAddonOth (Forms/Masters/frmAddonOth.frm)
' SQL/ADO Procs : 10 (Total Procedures in Binary: 30)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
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

Private Sub Proc_00e27990()
    On Error GoTo ErrHandler
    mRsAux.MoveFirst
    mRsAux.Find "name = '" & ctl_310.Value & "'"
    If mRsAux.EOF Then
        MsgBox "Please Select Other Addon From List", 64, "Message"
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonOth", "Proc_00e27990", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_e28400()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_114 As Variant
    mField_58 = "update comploc set mst_flag = '0'"
    gConMain.Execute "update comploc set mst_flag = '0'"
    Do
        mField_44.MoveFirst
        mField_58 = "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        rs_30.Open "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & _
            "  and location = '" & "'", gConMain, adOpenDynamic, adLockOptimistic
        Do
            Do
                If Not rs_30.EOF Then
                    rs_30!mst_flag = 1
                    rs_30.Update
                    If Format(vVar_114, "yyyymmdd") = Format(rs_30!lastdate, "yyyymmdd") Then
                        Call OpenConnection()
                        mField_58 = "select * from control"
                        Call OpenRecordsetCon(mSql, "select * from control", gConTarget)
                        mField_58 = "select a.*,ucase(name) AS UNAME from Addons1 a order by addons"
                        Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from Addons1 a order by addons", gConTarget)
                        If Not (rs_30.RecordCount) Then
                            rs_30.MoveFirst
                        End If
                        rs_30.Find "uname = '" & UCase(mRsAux!Name) & "'"
                        If rs_30.EOF Then
                            mSql.MoveFirst
                            If rs_30.EOF Then
                                mSql.AddNew
                                mSql!prog_name = "ADDONS1"
                            End If
                            If rs_30.EOF Then
                                rs_30.AddNew
                                rs_30!addons = mRsAux!addons
                                If mSql!no_1 > rs_30!addons Then
                                    mSql!no_1 = rs_30!addons
                                    rs_30.AddNew
                                    rs_30!addons = (rs_30!no_1 + 1)
                                    mSql!no_1 = (rs_30!no_1 + 1)
                                End If
                            End If
                            mSql.Update
                            rs_30!Name = mRsAux!Name
                            rs_30.Update
                        End If
                    End If
                End If
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub QueryData_e2ac10()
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
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    mField_58 = "select * from Addons1 " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from Addons1 " & "order by name", gCon)
    mField_64 = "INQ."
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
    Call Error_Log("frmAddonOth", "QueryData_e2ac10", Err.Number, Err.Description)
End Sub

Private Sub QueryData_e2bf50()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_Name.Text)) Then
        If mField_64 = 0x4f52a8 Then
            mField_58 = "select * from Addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from Addons1 " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "'", gCon)
            If mRsCheck.EOF <> mRsCheck Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
        End If
        If mField_64 = "Edit" Then
            mField_58 = "select * from addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                "  and addons <> " & mRsAux!addons
            Call OpenRecordsetCon(0, "select * from addons1 " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons, gCon)
            If rsTemp.EOF <> Me Then
                MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonOth", "QueryData_e2bf50", Err.Number, Err.Description)
End Sub

Private Sub Proc_00e2ca10()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonOth", "Proc_00e2ca10", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_e2d070()
    mRsAux!Name = txt_Name.Text
    mRsAux.Update
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        If mRsAux.RecordCount <> 94 Then
        Else
            sVar_34 = "Data Assign"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_e2dca0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_Name.Text)) Then
        mField_58 = "select * from PTHL1 " & "where addons = " & mRsAux!addons & " "
        Call OpenRecordsetCon(mRsTemp, "select * from PTHL1 " & "where addons = " & mRsAux!addons & " ", gCon)
        If Not (mRsTemp.RecordCount) Then
            MsgBox "Addons Bill Entry Exist, You Can't Delete Addons", 64, "Message"
        Else
            MsgBox "Do You Want To Delete Current Record " & _
                "Addons Bill Entry Exist, You Can't Delete Addons" & "Addons Name  :  " & _
                mRsAux!Name, 36, "Confirmation"
            If MsgBox "Do You Want To Delete Current Record " & "Addons Bill Entry Exist, You Can't Delete Addons" & "Addons Name  :  " & mRsAux!Name, 36, "Confirmation" = 7 Then
                Call Proc_00705d30()
                mField_64 = "INQ."
            Else
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonOth", "QueryData_e2dca0", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_e2e610()
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If mField_64 = 0x4f52a8 Then
                mField_58 = "select * from addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
                Call OpenRecordsetCon(mRsCheck, "select * from addons1 " & "where ucase(name) = '" & _
                    UCase(txt_Name.Text) & "'", gCon)
                mRsAux.AddNew
                mRsAux!addons = mField_5c
                mRs!no_1 = Val(mField_5c)
                mRs.Update
                mField_60 = mField_64
                mField_64 = "INQ."
            End If
            If "INQ." = "Edit" Then
                mField_58 = "select * from addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                    "  and addons <> " & mRsAux!addons
                Call OpenRecordsetCon(mRsCheck, "select * from addons1 " & "where ucase(name) = '" & _
                    UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons, gCon)
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                mField_60 = "INQ."
            End If
            Call Proc_00705630()
            mField_64 = "INQ."
            gCon.CommitTrans
            Call Proc_0070dd40(ctl_2fc, 0)
            If mRsCheck <> 0 Then
                If gVar_1893278 <> 0 Then
                    Call Proc_00717960()
                    MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
                Else
                    Call Proc_0070dd40(txt_Name, 8)
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonOth", "AddRecord_e2e610", Err.Number, Err.Description)
End Sub

Private Sub Proc_00e2f570()
    mField_64 = "INQ."
    mRsAux.MoveFirst
    mField_64 = "INQ."
    mRsAux.MoveLast
End Sub
