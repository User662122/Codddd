VERSION 5.00
Begin VB.MDIForm MDIMainAcc
   Caption         =   "MDIMainAcc"
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_318
   End
   Begin MSComctlLib.ProgressBar prg_320
   End
   Begin MSComctlLib.ProgressBar prg_324
   End
   Begin MSComctlLib.ProgressBar prg_328
   End
   Begin MSComctlLib.ProgressBar prg_32c
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin MSComctlLib.ProgressBar prg_334
   End
   Begin MSComctlLib.ProgressBar prg_36c
   End
   Begin MSComctlLib.ProgressBar prg_374
   End
   Begin MSComctlLib.ProgressBar prg_378
   End
   Begin MSComctlLib.ProgressBar prg_39c
   End
   Begin MSComctlLib.ProgressBar prg_3ac
   End
   Begin MSComctlLib.ProgressBar prg_3b8
   End
   Begin MSComctlLib.ProgressBar prg_3bc
   End
End
Attribute VB_Name = "MDIMainAcc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : MDIMainAcc (Forms/System_Admin_And_Company/MDIMainAcc.frm)
' SQL/ADO Procs : 17 (Total Procedures in Binary: 59)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_154 As Variant
Private mField_1d4 As Variant
Private mField_2b0 As Variant
Private mField_2ec As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_b8 As Variant
Private mField_c0 As Variant
Private mField_c8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_ddf1d0()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_228 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    If Format(vVar_e8, "yyyymmdd") > Format(Date, "yyyymmdd") Then
        txt_314.Text = ""
        txt_318.Text = "             " & "Problem With System Date"
        txt_314.Text = "Your System Date Does Not Match With A/c Period"
    End If
    Me = "select * from ver_no " & "order by major,minor,revision"
    Set rs_28 = New ADODB.Recordset
    mRsAux.Open mField_48, 1, txt_314, vVar_228
    If mRsAux.RecordCount > 0 Then
        mRsAux.MoveLast
        If Format("O", "O") <> vVar_44 Then
            MsgBox "Please Update Structure For Ver.No. " & Format(8, "0") & &H537AB0 & Format("0", "0") & _
                &H537AB0 & Format("0", "0"), 0
        Else
            mSql = 1
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("MDIMainAcc", "QueryData_ddf1d0", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_de0fe0()
    Dim rs_1c As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    Set rs_1c = New ADODB.Recordset
    mField_48 = "select * from sysinfo " & "where code = 83"
    rs_1c.Open "select * from sysinfo " & "where code = 83", gConMain, adOpenDynamic, adLockOptimistic
    If rs_1c.RecordCount > 0 Then
        Call Proc_010357b0()
        MsgBox "Picture File Not Found", 16, "Accurate Message"
    End If
    mField_48 = "select * from control " & "where prog_name = 'SLPUMENU'"
    Call OpenRecordset(mRsTemp, "select * from control " & "where prog_name = 'SLPUMENU'")
    mField_48 = "select * from control " & "where prog_name = 'PURSALAC'"
    Call OpenRecordset(mRsTemp, "select * from control " & "where prog_name = 'PURSALAC'")
    mField_48 = "select * from control " & "where prog_name = 'USER-SER' "
    Set rs_34 = New ADODB.Recordset
    rs_34.Open "select * from control " & "where prog_name = 'USER-SER' ", gCon, adOpenDynamic, adLockOptimistic
    If rs_34.RecordCount <= 0 Then
        rs_34.AddNew
        rs_34!prog_name = "USER-SER"
        rs_34!Series = "Y"
        rs_34.Update
    End If
    mField_48 = "select * from control " & "where prog_name = 'COMPSET-UP' "
    Set rs_34 = New ADODB.Recordset
    rs_34.Open "select * from control " & "where prog_name = 'COMPSET-UP' ", gCon, adOpenDynamic, adLockOptimistic
    If rs_34.RecordCount > 0 Then
        If rs_34!flag <> 0 Then
            mField_54 = 65535
        End If
    End If
    If gVar_18931c4 <> 0 Then
        mField_48 = "select * from eff"
        Set rs_34 = New ADODB.Recordset
        rs_34.Open "select * from eff", gCon, adOpenDynamic, adLockOptimistic
        If rs_34.RecordCount >= 500 Then
            gReadOnlyMode = 65535
        End If
    End If
    mField_48 = "select * from Company"
    Set rs_34 = New ADODB.Recordset
    rs_34.Open "select * from Company", gCon, adOpenDynamic, adLockOptimistic
    gFirstDate = rs_34!bill2bill
    mField_48 = "select * from COMPLOC " & "where companyno = " & CStr("select * from COMPLOC " & _
        "where companyno = ") & " order by firstdate DESC"
    Set rs_34 = New ADODB.Recordset
    If rs_34.RecordCount <> 1 Then
        Do
            If IsNull(rs_34!Resp_designation) Then
                prg_308.MoveNext
            End If
        Loop
    End If
    Call LoadSysSetup()
End Sub

Private Sub Proc_00de5e50(ByRef pArg1 As Variant)
    If pArg1 <> 0 Then
        rsTemp.MoveFirst
        Call OpenCompanyDB()
        mField_52 = 65535
    End If
End Sub

Private Sub Form_Load_de65e0()
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_de7110()
    Call CheckUserFormRights()
    If gVar_18931c6 <> 0 Then
        Call Proc_00708900()
    Else
        Call Proc_00708900()
        If gVar_18931c6 <> 0 Then
            Call Proc_00708900()
        Else
            Call Proc_00708900()
        End If
    End If
End Sub

Private Sub Form_Load_de7f20()
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_de8b20()
    Call CheckUserFormRights()
    Call CompactDatabaseFile()
End Sub

Private Sub Form_Load_deaaa0()
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_deace0()
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_debdb0()
    Dim sVar_1c As String
    sVar_1c = "Purchase"
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_dec4b0(ByRef pArg1 As Variant)
    Call CheckUserFormRights()
    If pArg1 = 4 Then
        Call Proc_00708900()
    End If
    Call Proc_00708900()
End Sub

Private Sub Form_Load_deca30()
    Dim sVar_1c As String
    sVar_1c = "Sales"
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub Form_Load_ded0b0()
    Call CheckUserFormRights()
    Call Proc_00708900()
End Sub

Private Sub QueryData_deedc0()
    Dim rs_40 As ADODB.Recordset
    Dim vVar_140 As Variant
    Dim vVar_148 As Variant
    Dim vVar_28 As Variant
    On Error GoTo ErrHandler
    Me = "select * from passline " & "where companyno = " & CStr("select * from passline " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "  and user_name = '" & gUserName & "'"
    Set rs_40 = New ADODB.Recordset
    mField_44.Open mField_48, 0, adOpenDynamic, adLockOptimistic
    Do
        mField_44.MoveFirst
        mField_44.Find "form_caption = '" & vVar_28 & "'"
    Loop
    Do
        If "-" <> vVar_140 Then
            mField_44.MoveFirst
            mField_44.Find "form_caption = '" & vVar_28 & "'"
        End If
    Loop
    Do
        If "Final Reports" = vVar_148 Then
            If "-" <> 0 Then
                mField_44.MoveFirst
                mField_44.Find "form_caption = '" & "form_caption = '" & "'"
            End If
        End If
    Loop
    Do
        If "-" <> 0 Then
            mField_44.MoveFirst
            mField_44.Find "form_caption = '" & "form_caption = '" & "'"
        End If
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("MDIMainAcc", "QueryData_deedc0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00df84e0()
    mField_44.MoveFirst
End Sub

Private Sub DeleteRecord_df8780()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    mField_48 = "Select * from PayHist Where Disc_amt > 0"
    Set rs_18 = New ADODB.Recordset
    mField_48 = "Select * from BillHist"
    Set rs_20 = New ADODB.Recordset
    mField_48 = "Select * from Inf"
    Set rs_14 = New ADODB.Recordset
    mField_48 = "Select * from JvXref"
    Set rs_1c = New ADODB.Recordset
    Set rs_18 = New ADODB.Recordset
    Do
        Do
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            MsgBox "Record not found from billhist", 0
            Set rs_20 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            MsgBox "Record not found from inf", 0
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            rs_18!disc_amt = 0
            Set rs_18 = New ADODB.Recordset
        Loop
    Loop
    mField_48 = "delete from jvxref"
    mField_48 = "delete from inf where Bt = 'JV' and Tran_type = '00'"
    mField_48 = "delete from EFF where Bt = 'JV' and Tran_type = '00'"
    MsgBox "Process Over", 0
End Sub

Private Sub QueryData_df9e20()
    Dim rs_18 As ADODB.Recordset
    Dim vVar_38 As Variant
    mField_48 = "select * from sysmenu "
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from sysmenu ", gConPass, adOpenDynamic, adLockOptimistic
    Do
        If "select * from sysmenu " <> 0 Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & vVar_38 & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
    Do
        If "Y" = rs_18!form_visable Then
            rs_18.MoveFirst
            rs_18.Find "form_caption = '" & rs_18!form_visable & "'"
        End If
    Loop
End Sub
