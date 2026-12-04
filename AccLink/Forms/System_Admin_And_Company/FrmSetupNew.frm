VERSION 5.00
Begin VB.Form FrmSetupNew
   Caption         =   "FrmSetupNew"
   Begin VB.ComboBox cbo_344
   End
   Begin MSComctlLib.ListView lvw_348
   End
   Begin MSComctlLib.ListView lvw_34c
   End
   Begin VB.TextBox txt_3ac
   End
   Begin VB.TextBox txt_3b4
   End
   Begin VB.TextBox txt_3b8
   End
   Begin VB.TextBox txt_3bc
   End
   Begin VB.TextBox txt_grp_flag
   End
   Begin VB.TextBox txt_3c4
   End
   Begin VB.TextBox txt_3d8
   End
   Begin VB.TextBox txt_3e4
   End
   Begin VB.CommandButton cmd_3f0
   End
   Begin VB.Label lbl_3f4
   End
   Begin VB.CommandButton cmd_3fc
   End
   Begin VB.TextBox txt_404
   End
   Begin VB.CheckBox chk_410
   End
End
Attribute VB_Name = "FrmSetupNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmSetupNew (Forms/System_Admin_And_Company/FrmSetupNew.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 23)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_174 As Variant
Private mField_1c8 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_11fbe80()
    Dim sSqlQuery As String
    MsgBox "Account Missing from master", 0
    Do
        mField_5c = "Y"
    Loop
    MsgBox "Do You Want To Remove All A/c Relation From Item ?", 36, "Confirmation"
    MsgBox "NO Data Saved", 64, "DATA NOT SAVE"
    Set mField_44 = New ADODB.Recordset
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    MsgBox "Select Proper JV Book", 0
    Set mField_44 = New ADODB.Recordset
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Set mField_44 = New ADODB.Recordset
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Set mField_44 = New ADODB.Recordset
    MsgBox "DATA SAVED", 0, "Accurate Message"
    sSqlQuery = "Delete from SysInfo where code = "
    sSqlQuery = "Select * from sysinfo where code = 83"
    sSqlQuery = "Select * from sysinfo where code = 81"
    sSqlQuery = "Select * from sysinfo where code = 97"
    sSqlQuery = "Select * from sysinfo where code = 98"
    sSqlQuery = "Select * from sysinfo where code = 99"
    sSqlQuery = "update item set acc_code = '', acc_code_sl = ''"
End Sub

Private Sub PrintReport_1204ec0()
    Dim sSqlQuery As String
    ctl_414.ReportFileName = "All Files *.* |*.*|Bitmaps *.bmp |*.bmp|Metafiles *.wmf *.emf|*.wmf;*.emf|JPEG FILE *.jpg|*.jpg"
    cbo_344.Text = ctl_414.Value
    sSqlQuery = "Select Picture File.."
End Sub

Private Sub Proc_01205110()
    Dim rs_1c As ADODB.Recordset
    Dim sSqlQuery As String
    Call Proc_00703b80()
    Set rs_1c = New ADODB.Recordset
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Set mField_44 = New ADODB.Recordset
    Do
        If mField_58 <= 3 Then
            mField_58 = 1
        End If
    Loop
    mField_5c = Trim(0)
    Set mField_44 = New ADODB.Recordset
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Set mField_44 = New ADODB.Recordset
    Set Me = New ADODB.Recordset
    sSqlQuery = "select * from sysinfo"
    sSqlQuery = "select * from Company where companyno = "
    sSqlQuery = "select * from control"
    sSqlQuery = "select * from AccMst order by Name"
    sSqlQuery = "Select * From Company"
    sSqlQuery = "Select * From TranType"
    sSqlQuery = "Select * from sysinfo where code = "
End Sub

Private Sub Proc_0120b810()
    If Me = 13 Then
        mField_54 = 0
    Else
        If ctl_740 = 27 Then
            txt_grp_flag.Text = ""
            Do
                txt_3c4.Text = ""
                txt_3d8.Text = ""
            Loop
            txt_3e4.Text = ""
            txt_3b8.Text = ""
            mRsTemp.Filter = ""
        End If
    End If
End Sub

Private Sub Proc_0120bd40()
    mRsTemp.MoveFirst
    mRsTemp.Filter = "Name = '" & Trim(mField_54) & "'"
    If "Y" = mRsTemp!grp_flag Then
        MsgBox "Selected Account define as Group . . . ", 0
    Else
        mRsTemp.Filter = ""
        If mSql = 1 Then
            txt_grp_flag.Text = mField_54
        End If
        If mSql = 2 Then
            txt_3c4.Text = mField_54
        End If
        If mSql = 3 Then
            txt_3d8.Text = mField_54
        End If
        If mSql = 4 Then
            txt_3e4.Text = mField_54
        End If
        If mSql = 6 Then
            txt_3b8.Text = mField_54
        End If
    End If
End Sub

Private Sub Proc_0120c3e0()
    Dim sVar_14 As String
    Dim sVar_18 As String
    If mField_4c = 0 Then
        sVar_18 = 0
        sVar_14 = 0
        Call RebuildAccountHierarchy()
        mField_4c = 65535
    Else
    End If
End Sub

Private Sub Proc_0120c6a0()
    If mField_4c = 0 Then
        Call InitDefaultTranTypes()
        mField_4e = 65535
    Else
    End If
End Sub

Private Sub QueryData_120d230()
    Dim rs_2c As ADODB.Recordset
    mRsCheck = "Select * from inf " & "where bt = 'JV' and tran_type = '" & ctl_314.Value & "' " & "order by vchno"
    Set rs_2c = New ADODB.Recordset
    If rs_2c.State = 1 Then
        rs_2c.Close
    End If
    rs_2c.Open "Select * from inf " & "where bt = 'JV' and tran_type = '" & ctl_314.Value & "' " & _
        "order by vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub
