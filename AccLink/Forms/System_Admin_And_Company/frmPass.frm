VERSION 5.00
Begin VB.Form frmPass
   Caption         =   "frmPass"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_user_pass
   End
   Begin VB.ComboBox cbo_user_name
   End
   Begin VB.ComboBox cbo_318
   End
End
Attribute VB_Name = "frmPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPass (Forms/System_Admin_And_Company/frmPass.frm)
' SQL/ADO Procs : 13 (Total Procedures in Binary: 27)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_15c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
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
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b7af00()
    mRs.MoveFirst
    cbo_user_name.Text = cbo_318.Value
End Sub

Private Sub Proc_00b7b250()
    mRs.MoveFirst
    cbo_user_name.Text = cbo_318.Value
End Sub

Private Sub QueryData_b7bd20()
    Dim rs_2c As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    mField_44 = "select * from pass " & "where companyno = " & CStr("select * from pass " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "order by user_name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from pass " & "where companyno = " & CStr("select * from pass " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "order by user_name", gConPass, adOpenDynamic, adLockOptimistic
    mField_44 = "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & _
        "where companyno = ") & " " & "and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "order by user_name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & _
        "where companyno = ") & " " & "and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "order by user_name", gConPass, adOpenDynamic, adLockOptimistic
    mField_44 = "select * from sysmenu " & "order by menu_no,form_no"
    Set rs_2c = New ADODB.Recordset
    mSql = "INQ."
    Call Proc_00705630()
    If Not rs_2c.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub DeleteRecord_b7dc10()
    Dim vVar_20 As Variant
    Dim vVar_cc As Variant
    mRs!companyno = 0
    mRs!location = Left(Right(gDataPath, 5), 4)
    mRs!user_name = cbo_user_name.Text
    mRs!user_pass = cbo_user_pass.Text
    mRs!full_name = cbo_308.Text
    mRs!user_init = cbo_304.Text
    mRs.Update
    mField_44 = "delete from passline " & "where companyno = " & CStr(vVar_20) & " " & "  and location = '" & _
        Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & cbo_user_name.Text & "'"
    gConPass.Execute "delete from passline " & "where companyno = " & CStr(vVar_20) & " " & _
        "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & _
        cbo_user_name.Text & "'"
    mRsAux.Requery
    Do
        If 1 <= 0 Then
            mRsAux.AddNew
            mRsAux!companyno = 0
            mRsAux!location = Left(Right(gDataPath, 5), 4)
            mRsAux!user_name = cbo_user_name.Text
            mRsAux!user_pass = cbo_user_pass.Text
            mRsAux!form_caption = ctl_320.Value
            mRsAux!f_enable = -1
            mRsAux!f_add = -1
            mRsAux!f_edit = -1
            mRsAux!f_delete = vVar_cc
            mRsAux.Update
        End If
    Loop
End Sub

Private Sub Proc_00b7f2e0()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRs.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        cbo_user_name.Text = 0
        cbo_user_pass.Text = 0
        cbo_308.Text = 0
        cbo_304.Text = 0
        Call Proc_00707b50()
        If mRs.RecordCount <> 94 Then
        Else
            MsgBox CStr(mRs.RecordCount) & " :  " & vVar_2c, 48, "Error.."
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmPass", "Proc_00b7f2e0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00b80070()
    Dim sVar_14 As String
    Dim vVar_18 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mSql = 0x4f52a8
    Call Proc_00705630()
    cbo_user_name.Text = "New ID"
    cbo_user_name.AddItem vVar_18
    gConPass.BeginTrans
End Sub

Private Sub Proc_00b80260()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mSql = "Edit"
    Call Proc_00705630()
    cbo_user_pass.AddItem 0
    gConPass.BeginTrans
End Sub

Private Sub Proc_00b80420()
    Dim vVar_28 As Variant
    Dim vVar_48 As Variant
    MsgBox "Do You Want To Delete Current Record " & vVar_28 & vVar_48 & "Addons Name  :  " & _
        mRs!user_name, 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & vVar_28 & vVar_48 & "Addons Name  :  " & mRs!user_name, 36, "Confirmation" = 7 Then
        Call Proc_00705d30()
        mSql = "INQ."
    End If
End Sub

Private Sub Proc_00b80850()
    mSql = "INQ."
    Call Proc_00705630()
    gConPass.RollbackTrans
End Sub

Private Sub AddRecord_b80920()
    Dim rs_1c As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_160 As Variant
    If "" = Trim(cbo_user_name) Then
        MsgBox "Short Name Require", 64, "Message"
        cbo_user_name.AddItem vVar_160
        Do
            Do
                If mSql = 0x4f52a8 Then
                    mField_44 = "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & _
                        "' " & "  and companyno = " & cbo_user_name & " " & "  and location = '" & _
                        Left(Right(gDataPath, 5), 4) & "' "
                    Set rs_1c = New ADODB.Recordset
                    rs_1c.Open "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & _
                        "' " & "  and companyno = " & cbo_user_name & " " & "  and location = '" & _
                        Left(Right(gDataPath, 5), 4) & "' ", gConPass, adOpenDynamic, adLockOptimistic
                    If Not (rs_1c.RecordCount) Then
                        MsgBox "Duplicate User ID Found ", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        Loop
    End If
    mRs.AddNew
    sVar_14 = mSql
    mSql = "INQ."
    gConPass.CommitTrans
    Call Proc_00705630()
    mSql = "INQ."
End Sub

Private Sub Proc_00b810f0()
    mSql = "INQ."
    mRs.MoveFirst
    mSql = "INQ."
    mRs.MoveLast
End Sub

Private Sub QueryData_b81940()
    Dim rs_1c As ADODB.Recordset
    cbo_user_name.Text = UCase(cbo_user_name)
    If mSql = 0x4f52a8 Then
        mField_44 = "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & "' " & _
            "  and companyno = " & UCase(cbo_user_name) & " " & "  and location = '" & _
            Left(Right(gDataPath, 5), 4) & "' "
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & "' " & _
            "  and companyno = " & UCase(cbo_user_name) & " " & "  and location = '" & _
            Left(Right(gDataPath, 5), 4) & "' ", gConPass, adOpenDynamic, adLockOptimistic
        If rs_1c.RecordCount > 0 Then
            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
        End If
    End If
End Sub

Private Sub QueryData_b81ed0()
    Dim rs_30 As ADODB.Recordset
    ctl_320.WindowTitle = 1
    ctl_320.Value = 3500
    ctl_320.Value = 800
    ctl_320.Value = "Prog. Name"
    ctl_320.Value = "Access"
    ctl_320.Value = 0x4f52a8
    ctl_320.Value = "Edit"
    ctl_320.Value = "Delete"
    mField_44 = "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "  and user_name = '" & mRs!user_name & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "  and user_name = '" & mRs!user_name & "'", gConPass, adOpenDynamic, adLockOptimistic
    mRsTemp.MoveFirst
    Do
        Do
            If Not mRsTemp.EOF Then
                mField_4c = ctl_320
                ctl_320.WindowTitle = ctl_320
                ctl_320.Value = mRsTemp!form_caption
                If rs_30.RecordCount > 0 Then
                    rs_30.MoveFirst
                    rs_30.Find "form_caption = '" & mRsTemp!form_caption & "'"
                End If
            End If
        Loop
    Loop
End Sub
