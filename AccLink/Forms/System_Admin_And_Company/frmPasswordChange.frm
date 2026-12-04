VERSION 5.00
Begin VB.Form frmPasswordChange
   Caption         =   "frmPasswordChange"
   Begin VB.Label lbl_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.TextBox txt_310
   End
End
Attribute VB_Name = "frmPasswordChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPasswordChange (Forms/System_Admin_And_Company/frmPasswordChange.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub SaveRecord_b83f30()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_18 As Variant
    gConPass.BeginTrans
    mRs!user_pass = cbo_308.Text
    mRs.Update
    mRsCheck = "select * from passline " & "where companyno = " & CStr(vVar_18) & " " & "  and location = '" & _
        Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & gUserName & "' "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from passline " & "where companyno = " & CStr(vVar_18) & " " & "  and location = '" & _
        Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & gUserName & _
        "' ", gConPass, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_2c.EOF Then
                rs_2c!user_pass = cbo_308.Text
            End If
        Loop
    Loop
    gConPass.CommitTrans
    MsgBox "Password Changed", 64, "Change"
End Sub

Private Sub QueryData_b846b0()
    Dim rs_2c As ADODB.Recordset
    Call Proc_00703b80()
    mRsCheck = "select * from pass " & "where companyno = " & CStr("select * from pass " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "  and user_name = '" & gUserName & "' "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from pass " & "where companyno = " & CStr("select * from pass " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & _
        "  and user_name = '" & gUserName & "' ", gConPass, adOpenDynamic, adLockOptimistic
    txt_310.Text = gUserName
End Sub

Private Sub Proc_00b84ac0()
    cbo_308.Text = UCase(cbo_308)
End Sub

Private Sub Proc_00b84bf0()
    cbo_304.Text = UCase(cbo_304)
    If cbo_308.Text <> cbo_304.Text Then
        MsgBox "Re-Type Password Not Correct", 64, "Re-Type Error"
    Else
    End If
End Sub

Private Sub Proc_00b84ed0()
    If mRs.RecordCount <= 0 Then
        MsgBox "Please Contect System Vendor", 64, "Password Error"
    End If
End Sub

Private Sub Proc_00b85210()
    cbo_30c.Text = UCase(cbo_30c)
    If Not ("" = Trim(cbo_30c)) Then
        If mRs!user_pass <> cbo_30c.Text Then
            MsgBox "Invalid Password", 64, "Message"
        End If
    End If
End Sub
