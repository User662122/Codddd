VERSION 5.00
Begin VB.Form frmCreatSysMenu
   Caption         =   "frmCreatSysMenu"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
End
Attribute VB_Name = "frmCreatSysMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCreatSysMenu (Forms/System_Admin_And_Company/frmCreatSysMenu.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_100 As Variant
Private mField_54 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00a2b0e0()
    Dim rs_20 As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_28 As String
    Dim vVar_5c As Variant
    Dim vVar_7c As Variant
    sSql_28 = "select * from company order by companyno"
    Set rs_20 = New ADODB.Recordset
    Set rs_34 = New ADODB.Recordset
    Do
        MsgBox "Do You Want To Copy Report To ..." & vVar_5c & vVar_7c, 36, "Confirmation"
        If MsgBox "Do You Want To Copy Report To ..." & vVar_5c & vVar_7c, 36, "Confirmation" <> 6 Then
            Set rs_30 = New ADODB.Recordset
        End If
    Loop
    MsgBox "All Reports Are Copied To All Company" & _
        "For Proper Result Make All Database Strucure Letest", 64, "Extra Comment"
    sSqlQuery = "select * from sysinfo "
    sSqlQuery = "where code = 2"
    sSqlQuery = "select * from comploc "
    sSqlQuery = "where companyno = "
End Sub

Private Sub DeleteRecord_a2bf00()
    Dim cn_24 As ADODB.Connection
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Dim sSql_28 As String
    Set cn_24 = New ADODB.Connection
    cn_24.CommandTimeout = 100
    cn_24.CursorLocation = adUseClient
    cn_24.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\dbf" & _
        "\AccPass.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=accpass0"
    sSql_28 = "select * from sysmenu "
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from sysmenu ", cn_24, adOpenDynamic, adLockOptimistic
    sSql_28 = "select * from pass"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from pass", cn_24, adOpenDynamic, adLockOptimistic
    sSql_28 = "select * from passline"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from passline", cn_24, adOpenDynamic, adLockOptimistic
    sSql_28 = "select * from comploc order by companyno"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from comploc order by companyno", gConMain, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_30.EOF Then
                cn_24.Execute "delete from pass " & "where companyno = " & rs_30!companyno & " " & _
                    "  and location = '" & rs_30!location & "' " & "  and user_name = 'SYSTEM'"
                cn_24.Execute "delete from passline " & "where companyno = " & rs_30!companyno & " " & _
                    "  and location = '" & rs_30!location & "' " & "  and user_name = 'SYSTEM'"
                rs_1c.Requery
                rs_1c.AddNew
                rs_1c!companyno = rs_30!companyno
                rs_1c!location = rs_30!location
                rs_1c!user_name = "SYSTEM"
                rs_1c!user_pass = "MANAGER"
                rs_1c!full_name = "System Admin"
                rs_1c!user_init = "SA"
                rs_1c.Update
                rs_20.MoveFirst
                Do
                    Do
                        If Not rs_20.EOF Then
                            rs_2c.AddNew
                            rs_2c!companyno = rs_30!companyno
                            rs_2c!location = rs_30!location
                            rs_2c!user_name = "SYSTEM"
                            rs_2c!user_pass = "MANAGER"
                            rs_2c!form_caption = rs_20!form_caption
                            rs_2c!f_enable = rs_20!form_caption
                            rs_2c!f_add = 0
                            rs_2c!f_edit = 0
                            rs_2c!f_delete = 0
                            rs_2c.Update
                        End If
                    Loop
                Loop
            End If
        Loop
    Loop
End Sub

Private Sub Proc_00a2d890()
    If "" = Trim(cbo_300) Then
        If Me < 0 Then
            cbo_300.Text = UCase(cbo_300)
        End If
    End If
End Sub

Private Sub Proc_00a2dc10()
    If Not ("" = Trim(cbo_300)) Then
        cbo_300.Text = UCase(cbo_300)
    End If
End Sub
