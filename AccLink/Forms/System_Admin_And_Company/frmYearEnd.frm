VERSION 5.00
Begin VB.Form frmYearEnd
   Caption         =   "frmYearEnd"
   Begin VB.TextBox txt_remark1
   End
   Begin VB.ComboBox cbo_user_name
   End
   Begin VB.TextBox txt_lastdate
   End
   Begin VB.TextBox txt_firstdate
   End
End
Attribute VB_Name = "frmYearEnd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmYearEnd (Forms/System_Admin_And_Company/frmYearEnd.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1c8 As Variant
Private mField_2b0 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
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
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00a0dc70()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_164 As Variant
    Dim vVar_74 As Variant
    mField_84 = "select * from sysinfo order by code"
    Set rs_28 = New ADODB.Recordset
    mField_9c = gCompName
    mField_84 = "select * from company " & "where companyno = " & CStr("select * from company " & _
        "where companyno = ")
    Set rs_28 = New ADODB.Recordset
    mField_9c = "Company NO Not Found In ACCMAIN"
    mField_84 = "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & _
        " order by LAST_ACCESS DESC"
    Set rs_28 = New ADODB.Recordset
    If "" = Trim(cbo_user_name) Then
        MsgBox "Enter Location", 64, "Message"
    End If
    MsgBox "Account Period already defined", 16, "Restriction"
    mField_88 = "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & _
        " order by LAST_ACCESS DESC" & "\dbf\ACCURATEYEAREND.MDB"
    mField_8c = "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & _
        " order by LAST_ACCESS DESC" & "\dbf\" & mField_9c
    mField_94 = "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & _
        " order by LAST_ACCESS DESC" & "\dbf\" & mField_9c & "'" & "select * from COMPLOC " & _
        "where companyno = " & "Company NO Not Found In ACCMAIN" & " order by LAST_ACCESS DESC"
    MsgBox "Restriction", vVar_74, "Can't Create Compny"
    mField_84 = "select * from issuemst " & "where ReceiptFin <> 'Y' "
    Set rs_28 = New ADODB.Recordset
    mField_84 = "select * from issuemst "
    Set rs_28 = New ADODB.Recordset
    mField_84 = "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & "order by acc_code"
    Set rs_28 = New ADODB.Recordset
    Do
        Do
            mField_84 = "' "
            Set rs_28 = New ADODB.Recordset
            Do
                Do
                    mField_84 = vVar_164
                    Set rs_28 = New ADODB.Recordset
                    Me = "select * from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & _
                        Right(0, 8) & "' " & "  and our_tran_type = '" & _
                        Format(txt_lastdate.Text, "yyyymmdd") & "' " & "  and acc_code = '" & _
                        Format(0, "yyyymmdd") <= Format(txt_lastdate.Text, "yyyymmdd") & "' "
                    Set rs_28 = New ADODB.Recordset
                    Me = "select * from billhist " & "where bt = '" & "' " & "  and vchno = '" & Right(0, 7) & _
                        "' " & "  and tran_type = '" & Format(txt_lastdate.Text, "yyyymmdd") & "' "
                    Set rs_28 = New ADODB.Recordset
                Loop
            Loop
        Loop
    Loop
    mField_84 = "select * from recdet " & "where sal_netWgt < netWgt"
    Set rs_28 = New ADODB.Recordset
    mField_84 = "select * from recmst"
    Set rs_28 = New ADODB.Recordset
    MsgBox "Data Transfer Complited For New A/c Year", 64, "Sucessfully Done"
    sSqlQuery = "where bt2 = '"
    sSqlQuery = "select * from oppayhist "
End Sub

Private Sub DeleteRecord_a17270()
    Dim cn_20 As ADODB.Connection
    Dim rs_20 As ADODB.Recordset
    txt_remark1.Text = "Creating New Folder " & mField_94
    txt_remark1.Text = "Copy File " & mField_88 & " TO " & mField_90
    mField_90 = mField_94 & "\Accurate.Mdb"
    FileCopy mField_88, mField_94 & "\Accurate.Mdb"
    txt_remark1.Text = "Find System Requirenment"
    mField_84 = "select * from sysinfo " & "where code = 2"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from sysinfo " & "where code = 2", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_20.EOF Then
            mField_88 = App.Path & "\reports\" & Trim(rs_20!remark1) & ".rpt"
            mField_90 = mField_94 & "'" & Trim(rs_20!remark1) & ".rpt"
            txt_remark1.Text = "Copy File " & App.Path & "\reports\" & Trim(rs_20!remark1) & ".rpt" & " TO " & _
                mField_94 & "'" & Trim(rs_20!remark1) & ".rpt"
            rs_20.MoveNext
        End If
    Loop
    txt_remark1.Text = "Create New Accounting Year"
    mField_54.AddNew
    mField_54!companyno = mRsAux!companyno
    mField_54!location = cbo_user_name.Text
    mField_54!firstdate = txt_firstdate.Value
    mField_54!lastdate = txt_lastdate.Text
    mField_54.Update
    mField_54.Requery
    txt_remark1.Text = "Test New Connection"
    Set cn_20 = New ADODB.Connection
    cn_20.CommandTimeout = 100
    cn_20.CursorLocation = adUseClient
    cn_20.Open gConStr
    txt_remark1.Text = "Copy system Base Data"
    mField_84 = "delete from company"
    cn_20.Execute "delete from company"
    mField_84 = "select * from company " & "order by comp_name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from company " & "order by comp_name", cn_20, adOpenDynamic, adLockOptimistic
    rs_20.AddNew
    rs_20!comp_name = mRsAux!comp_name
    rs_20!comp_adr1 = mRsAux!comp_adr1
    rs_20!comp_adr2 = mRsAux!comp_adr2
    rs_20!comp_adr3 = mRsAux!comp_adr3
    rs_20!comp_city = mRsAux!comp_city
    rs_20!phone_no = mRsAux!phone_no
    rs_20!Pin = mRsAux!Pin
    rs_20!fax_no = mRsAux!fax_no
    rs_20!gst_no = mRsAux!gst_no
    rs_20!cst_no = mRsAux!cst_no
    rs_20!pan_no = mRsAux!pan_no
    rs_20!ecc_no = rs_20!ecc_no
    rs_20!bill2bill = rs_20
    rs_20!fin_year_from = txt_firstdate.Value
    rs_20!fin_year_upto = txt_lastdate.Text
    rs_20!comp_2adr1 = mRsAux!comp_2adr1
    rs_20!comp_2adr2 = mRsAux!comp_2adr2
    rs_20!comp_2adr3 = mRsAux!comp_2adr3
    rs_20!comp_2city = mRsAux!comp_2city
    rs_20!phone_2no = mRsAux!phone_2no
    rs_20!fax_2no = mRsAux!fax_2no
    rs_20!exc_range = mRsAux!exc_range
    rs_20!exc_div = mRsAux!exc_div
    rs_20!pla_no = mRsAux!pla_no
    rs_20!tin_no = mRsAux!tin_no
    rs_20!comp_Style = mRsAux!comp_Style
    rs_20.Update
End Sub

Private Sub DeleteRecord_a1a930()
    Dim rs_30 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_18 As String
    Dim vVar_124 As Variant
    Dim vVar_164 As Variant
    Dim vVar_e4 As Variant
    mField_84 = "select * from accmst order by acc_code"
    Set rs_30 = New ADODB.Recordset
    mField_84 = "select * from accmst order by acc_code"
    Set rs_30 = New ADODB.Recordset
    mField_84 = "select * from accbom order by compon_code"
    Set mSql = New ADODB.Recordset
    sVar_18 = "AccGrp"
    sVar_18 = "Addons"
    sVar_18 = "Addons1"
    sVar_18 = "Addr"
    sVar_18 = "addr_ship"
    sVar_18 = "agentmst"
    sVar_18 = "RemMst"
    sVar_18 = "RemMstP"
    sVar_18 = "TaxCode"
    sVar_18 = "Bank"
    sVar_18 = "PriseList"
    sVar_18 = "unitmst"
    sVar_18 = "control"
    sVar_18 = "syssetupO"
    sVar_18 = "Acc_Type"
    sVar_18 = "CatMast"
    sVar_18 = "Colormst"
    sVar_18 = "MillMst"
    sVar_18 = 0x51ca20
    sVar_18 = "Nar_Help"
    sVar_18 = "TDS_SECTION"
    sVar_18 = "Transport"
    mField_84 = "select * from item"
    Set mField_58 = New ADODB.Recordset
    mField_84 = "select * from trantype"
    Set mField_58 = New ADODB.Recordset
    Set mField_60 = New ADODB.Recordset
    If gFirstDate <> 0 Then
        mField_84 = "update inf set adj_amt = 0"
        mField_84 = "update billhist set adj_amt = 0"
        mField_84 = "update oppayhist set adj_amt = 0"
        mField_84 = "select * from payhist"
        Set mField_80 = New ADODB.Recordset
        Do
            Do
                mField_84 = "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & _
                    ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & _
                    "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' " & _
                    "  and acc_code = '" & vVar_164 & "' "
                mField_84 = "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                    ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & _
                    "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' "
                mField_84 = "update  billhist set adj_amt = adj_amt + " & _
                    ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & _
                    "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                    ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & _
                    "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & _
                    "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & _
                    ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "' " & _
                    "  and vchno = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                    ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & _
                    "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' " & _
                    "' "
            Loop
        Loop
    End If
    mField_84 = "select * from billhist " & "where adj_amt < tran_amt"
    Set mField_58 = New ADODB.Recordset
    mField_84 = "select * from opbill"
    Set mField_64 = New ADODB.Recordset
    mField_84 = "select * from inf where tran_amt > adj_amt and (bt = 'RE' or bt = 'PA') "
    Set mField_58 = New ADODB.Recordset
    mField_84 = "select * from oppayhist"
    Set mField_78 = New ADODB.Recordset
    Do
        Do
            mField_84 = "select * from eff " & "where bt = '" & ctl_320.Value & "' " & "  and tran_type = '" & _
                "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & _
                " " & "where bt = '" & "' " & "  and vchno = '" & _
                "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & _
                " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & _
                "' " & "  and tran_type = '" & "' " & "  and acc_code <> '" & _
                "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & _
                " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & _
                "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & _
                "  and tran_type = '" & vVar_e4 & "' " & "' " & "  and vchno = '" & "'"
            Set rs_30 = New ADODB.Recordset
            Do
                Do
                    mField_84 = "select sum(adj_amt) from " & "payhist where bt = '" & ctl_320.Value & "' " & _
                        "  and our_tran_type = '" & "update  billhist set adj_amt = adj_amt + " & _
                        ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "' " & _
                        "  and our_vchno = '" & "update  billhist set adj_amt = adj_amt + " & _
                        ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & _
                        "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                        ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & _
                        "'") & "' " & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & _
                        "update  billhist set adj_amt = adj_amt + " & _
                        ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & _
                        "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
                        ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & _
                        "'") & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & _
                        " " & "where bt = '" & _
                        ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & _
                        "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "' " & "  and vchno = '" & _
                        "'"
                    Set rs_30 = New ADODB.Recordset
                Loop
            Loop
        Loop
    Loop
    mField_84 = "select * from item " & "order by itemcode"
    Set rs_30 = New ADODB.Recordset
    mField_84 = "select * from Addons " & "order by addons"
    Set rs_30 = New ADODB.Recordset
    mField_84 = "select * from accmst " & "where op_bal = 0 " & "  and cr_amt = 0 " & "  and db_amt = 0 " & _
        "  and cl_bal = 0 " & "  and sys_flag <> 'Y' " & "order by acc_code"
    Set rs_30 = New ADODB.Recordset
    Do
        mField_84 = "delete from addr " & "where acc_code = '" & ctl_320.Value & "'"
        mField_84 = "delete from accbom " & "where compon_code = '" & "'"
    Loop
    sSqlQuery = "delete from unitmst"
    sSqlQuery = "delete from control"
    sSqlQuery = "delete from syssetupO"
    sSqlQuery = "delete from Acc_Type"
    sSqlQuery = "delete from CatMast"
    sSqlQuery = "delete from Colormst"
    sSqlQuery = "delete from MillMst"
    sSqlQuery = "delete from MR"
    sSqlQuery = "delete from Nar_Help"
    sSqlQuery = "delete from TDS_SECTION"
    sSqlQuery = "delete from trantype"
End Sub

Private Sub SaveRecord_a27fb0(ByRef pArg1 As Variant)
    Dim rs_1c As ADODB.Recordset
    mField_84 = "select * from " & pArg1
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from " & pArg1, gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        If Not (rs_1c.RecordCount) Then
            txt_remark1.Text = "Transfer Data ...." & pArg1
        End If
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from " & pArg1, mRs, adOpenDynamic, adLockOptimistic
        Do
            rs_1c.Update
            rs_1c.MoveNext
        Loop
    End If
End Sub

Private Sub AddRecord_a287f0()
    Dim cn_20 As ADODB.Connection
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim sSql_24 As String
    Set cn_20 = New ADODB.Connection
    cn_20.CommandTimeout = 100
    cn_20.CursorLocation = adUseClient
    cn_20.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\dbf" & _
        "\AccPass.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=accpass0"
    sSql_24 = "select * from sysmenu "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from sysmenu ", cn_20, adOpenDynamic, adLockOptimistic
    sSql_24 = "select * from pass"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from pass", cn_20, adOpenDynamic, adLockOptimistic
    sSql_24 = "select * from passline"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from passline", cn_20, adOpenDynamic, adLockOptimistic
    rs_18.AddNew
    rs_18!companyno = 0
    rs_18!location = gDataPath
    rs_18!user_name = "SYSTEM"
    rs_18!user_pass = "MANAGER"
    rs_18!full_name = "System Admin"
    rs_18!user_init = "SA"
    rs_18.Update
    rs_1c.MoveFirst
    Do
        Do
            If Not rs_1c.EOF Then
                rs_28.AddNew
                rs_28!companyno = 0
                rs_28!location = 0
                rs_28!user_name = "SYSTEM"
                rs_28!user_pass = "MANAGER"
                rs_28!form_caption = rs_1c!form_caption
                rs_28!f_enable = rs_1c!form_caption
                rs_28!f_add = 0
                rs_28!f_edit = 0
                rs_28!f_delete = 0
                rs_28.Update
            End If
        Loop
    Loop
End Sub

Private Sub DeleteRecord_a29550()
    Dim cn_20 As ADODB.Connection
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim sSql_24 As String
    Set cn_20 = New ADODB.Connection
    cn_20.CommandTimeout = 100
    cn_20.CursorLocation = adUseClient
    cn_20.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\dbf" & _
        "\AccPass.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=accpass0"
    sSql_24 = "select * from sysmenu "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from sysmenu ", cn_20, adOpenDynamic, adLockOptimistic
    sSql_24 = "select * from pass"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from pass", cn_20, adOpenDynamic, adLockOptimistic
    sSql_24 = "select * from passline"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from passline", cn_20, adOpenDynamic, adLockOptimistic
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from comploc " & "where companyno = " & CStr("select * from comploc " & _
        "where companyno = ") & " " & "  and location = '" & cbo_user_name.Text & _
        "'", gConMain, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_2c.EOF Then
                cn_20.Execute "delete from pass " & "where companyno = " & rs_2c!companyno & " " & _
                    "  and location = '" & rs_2c!location & "' " & "  and user_name = 'SYSTEM'"
                cn_20.Execute "delete from passline " & "where companyno = " & rs_2c!companyno & " " & _
                    "  and location = '" & rs_2c!location & "' " & "  and user_name = 'SYSTEM'"
                rs_18.Requery
                rs_18.AddNew
                rs_18!companyno = rs_2c!companyno
                rs_18!location = rs_2c!location
                rs_18!user_name = "SYSTEM"
                rs_18!user_pass = "MANAGER"
                rs_18!full_name = "System Admin"
                rs_18!user_init = "SA"
                rs_18.Update
                rs_1c.MoveFirst
                Do
                    Do
                        If Not rs_1c.EOF Then
                            rs_28.AddNew
                            rs_28!companyno = rs_2c!companyno
                            rs_28!location = rs_2c!location
                            rs_28!user_name = "SYSTEM"
                            rs_28!user_pass = "MANAGER"
                            rs_28!form_caption = rs_1c!form_caption
                            rs_28!f_enable = rs_1c!form_caption
                            rs_28!f_add = 0
                            rs_28!f_edit = 0
                            rs_28!f_delete = 0
                            rs_28.Update
                        End If
                    Loop
                Loop
            End If
        Loop
    Loop
End Sub
