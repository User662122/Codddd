VERSION 5.00
Begin VB.Form frmCompany
   Caption         =   "frmCompany"
   Begin VB.ComboBox cbo_comp_Style
   End
   Begin VB.CommandButton cmd_304
   End
   Begin MSComCtl2.DTPicker dtp_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComCtl2.DTPicker dtp_314
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_324
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.ComboBox cbo_Resp_designation
   End
   Begin VB.ComboBox cbo_Resp_person
   End
   Begin VB.CommandButton cmd_334
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_tin_no
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.ComboBox cbo_short_name
   End
   Begin VB.ComboBox cbo_34c
   End
   Begin VB.ComboBox cbo_364
   End
   Begin VB.ComboBox cbo_Pin
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.ComboBox cbo_exc_range
   End
   Begin VB.ComboBox cbo_exc_coll
   End
   Begin VB.ComboBox cbo_pla_no
   End
   Begin VB.ComboBox cbo_exc_div
   End
   Begin VB.ComboBox cbo_380
   End
   Begin VB.ComboBox cbo_384
   End
   Begin VB.ComboBox cbo_pla_no_388
   End
   Begin VB.ComboBox cbo_38c
   End
   Begin VB.ComboBox cbo_short_name_390
   End
   Begin VB.ComboBox cbo_394
   End
   Begin MSComctlLib.ListView lvw_common_master
   End
   Begin VB.ComboBox cbo_pan_no
   End
   Begin VB.ComboBox cbo_ecc_no
   End
   Begin VB.ComboBox cbo_gst_no
   End
   Begin VB.ComboBox cbo_cst_no
   End
   Begin VB.ComboBox cbo_comp_name
   End
   Begin VB.ComboBox cbo_3bc
   End
   Begin VB.ComboBox cbo_3c0
   End
   Begin VB.ComboBox cbo_3c4
   End
   Begin VB.ComboBox cbo_prog_name
   End
   Begin VB.ComboBox cbo_comp_name_3cc
   End
   Begin VB.ComboBox cbo_companyno
   End
   Begin VB.ComboBox cbo_phone_no
   End
   Begin VB.ComboBox cbo_fax_no
   End
   Begin VB.ComboBox cbo_comp_city
   End
   Begin VB.ComboBox cbo_comp_adr3
   End
   Begin VB.ComboBox cbo_comp_adr2
   End
   Begin VB.ComboBox cbo_comp_adr1
   End
   Begin VB.Label lbl_3f4
   End
   Begin VB.ComboBox cbo_dir_name
   End
   Begin VB.Label lbl_3fc
   End
   Begin VB.ComboBox cbo_400
   End
   Begin VB.ComboBox cbo_404
   End
   Begin VB.ComboBox cbo_408
   End
   Begin VB.ComboBox cbo_40c
   End
   Begin VB.ComboBox cbo_410
   End
   Begin VB.TextBox txt_lastdate
   End
   Begin VB.TextBox txt_firstdate
   End
   Begin VB.CommandButton cmd_438
   End
   Begin VB.ComboBox cbo_Series
   End
   Begin VB.ComboBox cbo_444
   End
   Begin VB.TextBox txt_460
   End
   Begin VB.TextBox txt_firstdate_46c
   End
   Begin VB.TextBox txt_lastdate_470
   End
End
Attribute VB_Name = "frmCompany"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCompany (Forms/System_Admin_And_Company/frmCompany.frm)
' SQL/ADO Procs : 11 (Total Procedures in Binary: 56)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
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
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub SaveRecord_8ae2d0()
    Dim rs_24 As ADODB.Recordset
    If mRs.RecordCount > 0 Then
        mRs.MoveFirst
        mField_68 = "select * from COMPLOC " & "where companyno = " & ctl_468!companyno & " " & _
            "order by LAST_ACCESS DESC"
        Set rs_24 = New ADODB.Recordset
        If Not (mRs.RecordCount) Then
            txt_firstdate.Text = rs_24!firstdate
            txt_lastdate.Text = rs_24!lastdate
            rs_24!LAST_ACCESS = rs_24!lastdate
            rs_24.Update
        End If
    End If
End Sub

Private Sub SaveRecord_8b12a0()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_84 As Variant
    mRs!comp_name = cbo_comp_name.Text
    mRs!comp_adr1 = cbo_comp_adr1.Text
    mRs!comp_adr2 = cbo_comp_adr2.Text
    mRs!comp_adr3 = cbo_comp_adr3.Text
    mRs!comp_city = cbo_comp_city.Text
    mRs!Pin = cbo_Pin.Text
    mRs!phone_no = cbo_phone_no.Text
    mRs!fax_no = cbo_fax_no.Text
    mRs!Resp_person = cbo_Resp_person.Text
    mRs!Resp_designation = cbo_Resp_designation.Text
    mRs!comp_Style = cbo_comp_Style.Text
    mRs!tin_no = cbo_tin_no.Text
    mRs!gst_no = cbo_gst_no.Text
    mRs!cst_no = cbo_cst_no.Text
    mRs!pan_no = cbo_pan_no.Text
    mRs!ecc_no = cbo_ecc_no.Text
    mRs!exc_coll = cbo_exc_coll.Text
    mRs!exc_range = cbo_exc_range.Text
    mRs!exc_div = cbo_exc_div.Text
    mRs!pla_no = cbo_pla_no.Text
    mRs!short_name = cbo_short_name.Text
    mRs!common_master = vVar_84
    mRs.Update
    mField_68 = "select * from comploc " & "where companyno = " & mRs!companyno
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from comploc " & "where companyno = " & _
        mRs!companyno, gConMain, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_2c.EOF Then
                mField_70 = App.Path & "\dbf\" & ctl_468.Value
                mField_70 = App.Path & "\dbf\" & ctl_468.Value & "'" & rs_2c!location
                Call OpenCompanyDB()
                mField_68 = "select * from company " & "order by comp_name"
                Set rs_2c = New ADODB.Recordset
                rs_2c.Open "select * from company " & "order by comp_name", gCon, adOpenDynamic, adLockOptimistic
                rs_2c!comp_name = cbo_comp_name.Text
                rs_2c!comp_adr1 = cbo_comp_adr1.Text
                rs_2c!comp_adr2 = cbo_comp_adr2.Text
                rs_2c!comp_adr3 = cbo_comp_adr3.Text
                rs_2c!comp_city = cbo_comp_city.Text
                rs_2c!Pin = cbo_Pin.Text
                rs_2c!phone_no = cbo_phone_no.Text
                rs_2c!fax_no = cbo_fax_no.Text
                rs_2c!Resp_person = cbo_Resp_person.Text
                rs_2c!Resp_designation = cbo_Resp_designation.Text
                rs_2c!comp_Style = cbo_comp_Style.Text
                rs_2c!tin_no = cbo_tin_no.Text
                rs_2c!gst_no = cbo_gst_no.Text
                rs_2c!cst_no = cbo_cst_no.Text
                rs_2c!pan_no = cbo_pan_no.Text
                rs_2c!ecc_no = cbo_ecc_no.Text
                rs_2c!exc_coll = cbo_exc_coll.Text
                rs_2c!exc_range = cbo_exc_range.Text
                rs_2c!exc_div = cbo_exc_div.Text
                rs_2c!pla_no = cbo_pla_no.Text
                rs_2c.Update
                gCon.Close
            End If
        Loop
    Loop
End Sub

Private Sub Form_Load_8b3f90()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_4c As Variant
    If "" = Trim(cbo_34c) Then
        MsgBox "Enter Location", 64, "Message"
    End If
    MsgBox "Account Period already defined", 16, "Restriction"
    mField_6c = "\dbf\ACCURATE.MDB"
    mField_70 = "\dbf\" & ctl_468.Value
    mField_78 = "\dbf\" & ctl_468.Value & "'" & cbo_34c.Text
    MsgBox "Location alredy exist . . ." & ctl_468.Value & "Can't Create Compny", 64, "Restriction"
    cbo_companyno.AddItem vVar_4c
    mField_74 = ('IAT', '__vbaVarCat') & "\Accurate.Mdb"
    FileCopy mField_6c, ('IAT', '__vbaVarCat') & "\Accurate.Mdb"
    mField_68 = "select * from sysinfo " & "where code = 2"
    Set rs_28 = New ADODB.Recordset
    mField_48.AddNew
    mField_48!companyno = mRs!companyno
    mField_48!location = cbo_34c.Text
    mField_48!firstdate = ctl_45c.Value
    mField_48!lastdate = ctl_458.Value
    Call OpenCompanyDB()
    mField_68 = "delete from company"
    gCon.Execute "delete from company"
    mField_68 = "select * from company " & "order by comp_name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from company " & "order by comp_name", gCon, adOpenDynamic, adLockOptimistic
    rs_28.AddNew
    rs_28!comp_name = cbo_dir_name.Text
    rs_28!comp_adr1 = cbo_400.Text
    rs_28!comp_adr2 = cbo_404.Text
    rs_28!comp_adr3 = cbo_408.Text
    rs_28!comp_city = cbo_40c.Text
    rs_28!Pin = cbo_36c.Text
    rs_28!phone_no = cbo_410.Text
    rs_28!fax_no = cbo_394.Text
    rs_28!Resp_person = cbo_328.Text
    rs_28!Resp_designation = cbo_324.Text
    rs_28!comp_Style = cbo_320.Text
    rs_28!tin_no = cbo_344.Text
    rs_28!gst_no = cbo_3c4.Text
    rs_28!cst_no = cbo_364.Text
    rs_28!pan_no = cbo_3bc.Text
    rs_28!ecc_no = cbo_3c0.Text
    rs_28!exc_coll = cbo_384.Text
    rs_28!exc_range = cbo_380.Text
    rs_28!exc_div = cbo_38c.Text
    rs_28!pla_no = cbo_pla_no_388.Text
    rs_28!fin_year_from = ctl_45c.Value
    rs_28!fin_year_upto = ctl_458.Value
    rs_28!bill2bill = -1
    gCompanyNo = ctl_458.Value
    Call OpenPassDB()
    Call ApplyMenuSecurity()
    MsgBox "Company Sucessfully Created", 64, "Message"
End Sub

Private Sub DeleteRecord_8b6bc0()
    Dim rs_28 As ADODB.Recordset
    If "PLEASEDELETE" = UCase(cbo_33c) Then
        Call OpenPassDB()
        mField_68 = "delete from pass " & "where companyno = " & mRs!companyno & " "
        gConPass.Execute "delete from pass " & "where companyno = " & mRs!companyno & " "
        mField_68 = "delete from passline " & "where companyno = " & mRs!companyno & " "
        gConPass.Execute "delete from passline " & "where companyno = " & mRs!companyno & " "
        mField_68 = "select * from COMPLOC " & "where companyno = " & mRs!companyno & " order by LAST_ACCESS DESC"
        Set rs_28 = New ADODB.Recordset
        rs_28.Open "select * from COMPLOC " & "where companyno = " & mRs!companyno & _
            " order by LAST_ACCESS DESC", gConMain, adOpenDynamic, adLockOptimistic
        If Not (rs_28.RecordCount) Then
            Do
                If Not rs_28.EOF Then
                    rs_28.Delete
                    rs_28.Update
                    rs_28.MoveNext
                End If
            Loop
        End If
    End If
    mRs.Delete
    mRs.Update
    mRs.Requery
    ctl_468.ReportFileName = "dir_name"
    ctl_464.ReportFileName = "dir_name"
    If Not (mRs.RecordCount) Then
        MsgBox "No Company Exist" & mRs & "Enter New Company", 64, "Message"
        ctl_44c.WindowTitle = 1
    Else
        ctl_44c.WindowTitle = 0
        mRs.MoveFirst
    End If
    MsgBox "Company Successfully Deleted", 64, "Deletion Successfull"
End Sub

Private Sub AddRecord_8b7f90()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_138 As Variant
    Dim vVar_d8 As Variant
    If 0x50a400 & Format(Date, "ddmm") = UCase(cbo_444) Then
        mField_68 = "select * from sysinfo " & "where code = 100"
        Set rs_30 = New ADODB.Recordset
        rs_30.Open "select * from sysinfo " & "where code = 100", gConMain, adOpenDynamic, adLockOptimistic
        If rs_30.RecordCount <= 0 Then
            rs_30.AddNew
            rs_30!code = 100
            rs_30!remark1 = "My Power Lock"
        End If
        If "" = Trim(cbo_Series) Then
            rs_30!Series = Format(Date, "ddmm") & vVar_d8 & vVar_138
        Else
            rs_30!Series = Format(Date, "ddmm") & vVar_d8 & Date
        End If
        rs_30.Update
    End If
End Sub

Private Sub Form_Load_8b8f80()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_40 As Variant
    If "" = Trim(cbo_328) Then
        MsgBox "Please Enter Resp. Person", 64, "message"
        If cbo_328 < 0 Then
            If "" = Trim(cbo_324) Then
                MsgBox "Please Enter Resp. Person", 64, "message"
                cbo_324.AddItem cbo_328
            End If
        End If
    End If
    mField_68 = "select * from company " & "order by companyno"
    Set rs_28 = New ADODB.Recordset
    MsgBox "Company Already Created" & "Please Enter Resp. Person" & _
        "Please Select Other Name", 64, "Duplicate Name"
    mField_68 = "select * from COMPLOC " & "where companyno = " & "Please Enter Resp. Person" & _
        " order by LAST_ACCESS DESC"
    mField_68 = "select * from COMPLOC "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from COMPLOC ", gConMain, adOpenDynamic, adLockOptimistic
    txt_firstdate.Text = rs_28!firstdate
    mField_6c = rs_28!lastdate & "\dbf\ACCURATE.MDB"
    mField_70 = rs_28!lastdate & "\dbf\" & rs_28!lastdate & "\dbf\ACCURATE.MDB"
    mField_78 = rs_28!lastdate & "\dbf\" & rs_28!lastdate & "\dbf\ACCURATE.MDB" & "'" & cbo_companyno.Text
    MsgBox "Location alredy exist . . ." & rs_28!lastdate & "Can't Create Compny", 64, "Restriction"
    cbo_companyno.AddItem vVar_40
    mField_74 = cbo_companyno & "\Accurate.Mdb"
    FileCopy rs_28!lastdate & "\dbf\ACCURATE.MDB", cbo_companyno & "\Accurate.Mdb"
    mField_68 = "select * from sysinfo " & "where code = 2"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from sysinfo " & "where code = 2", gConMain, adOpenDynamic, adLockOptimistic
    mRs.AddNew
    mRs!companyno = 0
    mRs!comp_name = cbo_dir_name.Text
    mRs!comp_adr1 = cbo_400.Text
    mRs!comp_adr2 = cbo_404.Text
    mRs!comp_adr3 = cbo_408.Text
    mRs!comp_city = cbo_40c.Text
    mRs!Pin = cbo_36c.Text
    mRs!phone_no = cbo_410.Text
    mRs!fax_no = cbo_394.Text
    mRs!Resp_person = cbo_328.Text
    mRs!Resp_designation = cbo_324.Text
    mRs!comp_Style = cbo_320.Text
    mRs!tin_no = cbo_344.Text
    mRs!gst_no = cbo_3c4.Text
    mRs!cst_no = cbo_364.Text
    mRs!pan_no = cbo_3bc.Text
    mRs!ecc_no = cbo_3c0.Text
    mRs!exc_coll = cbo_384.Text
    mRs!exc_range = cbo_380.Text
    mRs!exc_div = cbo_38c.Text
    mRs!pla_no = cbo_pla_no_388.Text
    mRs!short_name = cbo_short_name_390.Text
    mRs!dir_name = cbo_dir_name.Text
    mRs!common_master = lvw_310
    mRs.Update
    mRs.Requery
    rs_28.AddNew
    rs_28!companyno = 0
    rs_28!location = cbo_companyno.Text
    rs_28!firstdate = txt_firstdate_46c.Text
    rs_28!lastdate = txt_lastdate_470.Text
    rs_28.Update
    rs_28.Requery
    Call OpenCompanyDB()
    mField_68 = "delete from company"
    gCon.Execute "delete from company"
    mField_68 = "select * from company " & "order by comp_name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from company " & "order by comp_name", gCon, adOpenDynamic, adLockOptimistic
    rs_28.AddNew
    rs_28!comp_name = cbo_dir_name.Text
    rs_28!comp_adr1 = cbo_400.Text
    rs_28!comp_adr2 = cbo_404.Text
    rs_28!comp_adr3 = cbo_408.Text
    rs_28!comp_city = cbo_40c.Text
    rs_28!Pin = cbo_36c.Text
    rs_28!phone_no = cbo_410.Text
    rs_28!fax_no = cbo_394.Text
    rs_28!Resp_person = cbo_328.Text
    rs_28!Resp_designation = cbo_324.Text
    rs_28!comp_Style = cbo_320.Text
    rs_28!tin_no = cbo_344.Text
    rs_28!gst_no = cbo_3c4.Text
    rs_28!cst_no = cbo_364.Text
    rs_28!pan_no = cbo_3bc.Text
    rs_28!ecc_no = cbo_3c0.Text
    rs_28!exc_coll = cbo_384.Text
    rs_28!exc_range = cbo_380.Text
    rs_28!exc_div = cbo_38c.Text
    rs_28!pla_no = cbo_pla_no_388.Text
    rs_28!bill2bill = lvw_30c
    rs_28!fin_year_from = txt_firstdate_46c.Text
    rs_28!fin_year_upto = txt_lastdate_470.Text
    rs_28.Update
    mField_68 = "select * from control " & "where prog_name = 'COMPSET-UP' "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from control " & "where prog_name = 'COMPSET-UP' ", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_28.RecordCount) Then
        rs_28.AddNew
        rs_28!prog_name = "COMPSET-UP"
    End If
    rs_28!Series = Left(dtp_314.Value, 1)
    rs_28.Update
    If 0x4f7110 = Left(dtp_314.Value, 1) Then
        mField_68 = "select * from control " & "where prog_name = 'ADDONS' "
        Set rs_28 = New ADODB.Recordset
        rs_28.Open "select * from control " & "where prog_name = 'ADDONS' ", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_28.RecordCount) Then
            rs_28.AddNew
            rs_28!prog_name = "ADDONS"
        End If
        rs_28!no_1 = 7
        rs_28.Update
        mField_68 = "delete from addons"
        gCon.Execute "delete from addons"
        mField_68 = "select * from addons"
        Set rs_28 = New ADODB.Recordset
        rs_28.Open "select * from addons", gCon, adOpenDynamic, adLockOptimistic
    End If
    mField_68 = "select * from control " & "where prog_name = 'USER-SER' "
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from control " & "where prog_name = 'USER-SER' ", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_28.RecordCount) Then
        rs_28.AddNew
        rs_28!prog_name = "USER-SER"
    End If
    rs_28!Series = Left(dtp_308.Value, 1)
    gCompanyNo = dtp_308.Value
    Call OpenPassDB()
    Call ApplyMenuSecurity()
    MsgBox "Company Sucessfully Created", 64, "Message"
End Sub

Private Sub AddRecord_8bf9c0()
    Dim rs_2c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_50 As Variant
    If "" = Trim(txt_firstdate.Text) Then
        MsgBox "Please Select A/c Year", 64, "Message"
    End If
    mField_68 = "select * from sysinfo " & "where code = 50"
    Set rs_2c = New ADODB.Recordset
    ('IAT', '__vbaVarDup').Open "select * from sysinfo " & _
        "where code = 50", gConMain, adOpenDynamic, adLockOptimistic
    If Not (('IAT', '__vbaVarDup').RecordCount) Then
        ('IAT', '__vbaVarDup').AddNew
        ('IAT', '__vbaVarDup')!code = 50
        ('IAT', '__vbaVarDup')!Series = "MSTTR"
        ('IAT', '__vbaVarDup')!Value = 1
        ('IAT', '__vbaVarDup')!remark1 = "TRANFER MASTER IN ALL COMPANY SELECTION"
        ('IAT', '__vbaVarDup').Update
    End If
    mField_68 = "select * from sysinfo " & "where code = 100"
    Set rs_2c = New ADODB.Recordset
    ('IAT', '__vbaVarDup').Open "select * from sysinfo " & _
        "where code = 100", gConMain, adOpenDynamic, adLockOptimistic
    If Not (('IAT', '__vbaVarDup').RecordCount) Then
        If 3 <> Len(('IAT', '__vbaVarDup')!Value) Then
            MsgBox "", 2, 0x50a880
        End If
        If Format(mField_7c, "yyyymmdd") > Format(Date, "yyyymmdd") Then
            MsgBox "", 2, 0x50a880
            ('IAT', '__vbaVarDup').Update
        Else
        End If
    End If
    If "" = Trim(ctl_468.Value) Then
    Else
        mRs.MoveFirst
        mRs.Find vVar_50 & vVar_50 & "'"
        If Not mRs.EOF Then
            mRs!LASTACCESS = (Date + Time)
            mRs.Update
        End If
        mField_68 = "select * from COMPLOC " & "where companyno = " & mRs!companyno & " order by firstdate DESC"
        Set rs_2c = New ADODB.Recordset
        rs_2c.Open "select * from COMPLOC " & "where companyno = " & mRs!companyno & _
            " order by firstdate DESC", gConMain, adOpenDynamic, adLockOptimistic
        rs_2c.MoveFirst
        rs_2c.Find "firstdate = "
        rs_2c!LAST_ACCESS = "firstdate = "
        rs_2c.Update
        Me = App.Path & "\dbf\" & ctl_468.Value
        mField_70 = mField_70 & "'" & rs_2c!location
        gCompanyNo = mRs!companyno
        Call OpenCompanyDB()
        Call OpenPassDB()
        mField_68 = "select * from pass " & "where companyno = " & CStr("select * from pass " & _
            "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "'"
        Set rs_2c = New ADODB.Recordset
        rs_2c.Open "select * from pass " & "where companyno = " & CStr("select * from pass " & _
            "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & _
            "'", gConPass, adOpenDynamic, adLockOptimistic
        rs_2c.MoveFirst
        rs_2c.Find "user_name = '" & cbo_comp_name_3cc.Text & "'"
        If rs_2c.EOF Then
            MsgBox "Invalid User Name", 64, "Password"
        Else
            If cbo_prog_name.Text <> ('IAT', '__vbaVarDup')!user_pass Then
                MsgBox "Invalid Password", 64, "Password"
            Else
                mField_68 = "select * from control "
                Set rs_2c = New ADODB.Recordset
                rs_2c.Open "select * from control ", gCon, adOpenDynamic, adLockOptimistic
                rs_2c.Filter = "prog_name = 'DEF_PRINT'"
                If Not (rs_2c.RecordCount) Then
                    rs_2c.AddNew
                    rs_2c!prog_name = "DEF_PRINT"
                    rs_2c!no_1 = 1
                    rs_2c.Update
                End If
                rs_2c.Filter = ""
                rs_2c.Filter = "prog_name = 'ASK_PRINT'"
                If Not (rs_2c.RecordCount) Then
                    rs_2c.AddNew
                    rs_2c!prog_name = "ASK_PRINT"
                    rs_2c!no_1 = 1
                    rs_2c.Update
                End If
            End If
        End If
    End If
    sSqlQuery = "Please Select Correct Company Name"
End Sub

Private Sub Proc_008c2de0()
    If Not ("" = Trim(ctl_468.Value)) Then
        mField_48.Requery
        txt_460.Value = "From Date"
        txt_460.Value = "To Date"
        txt_460.Value = txt_460
        txt_460.Value = 10
        txt_460.Value = 1630
        mField_48.MoveFirst
        Do
            If Not mField_48.EOF Then
                txt_460.WindowTitle = 0
                txt_460.Value = mField_48!firstdate
                txt_460.Value = mField_48!lastdate
                mField_48.MoveNext
            End If
        Loop
    End If
    txt_460.Value = 1515
End Sub

Private Sub Proc_008c4820()
    Dim vVar_30 As Variant
    If mRs.RecordCount <= 0 Then
        MsgBox "No Company Exist.." & vVar_30 & "Enter New Company", 64, "Message"
        ctl_44c.WindowTitle = 1
        cbo_dir_name.AddItem ctl_44c
    Else
        ctl_44c.WindowTitle = 0
        mRs.MoveFirst
        MsgBox "System Already Open On Your Computer", 64, "Only One Instance Allowed"
    End If
End Sub

Private Sub AddRecord_8c5040()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_28 As Variant
    Dim vVar_30 As Variant
    Dim vVar_40 As Variant
    Call Proc_00703b80()
    mField_a8 = ""
    Call Proc_00706340()
    ctl_45c.Value = mField_98
    ctl_458.Value = mField_a0
    gConMain.CommandTimeout = 100
    gConMain.CursorLocation = adUseClient
    If vVar_40 <> "" Then
        MsgBox "File Not Found - \DBF\ACCMAIN.MDB", 16, "Accurate Message"
    End If
    gConMain.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & _
        "\dbf\accmain.mdb;Persist Security Info=False;Jet OLEDB:Database Password=ACCADMIN"
    mField_68 = "select * from sysinfo order by code"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from sysinfo order by code", gConMain, adOpenDynamic, adLockOptimistic
    rs_28.MoveFirst
    rs_28.Find "code = 99"
    If rs_28.EOF Then
        rs_28.AddNew
        rs_28!code = 99
        rs_28!Series = "SAVEF"
        rs_28!Value = 1
        rs_28!remark1 = "Save Confirmation 1= true, 0 = false"
        rs_28.Update
    Else
    End If
    rs_28.MoveFirst
    rs_28.Find "code = 97"
    If rs_28.EOF Then
        rs_28.AddNew
        rs_28!code = 97
        rs_28!Series = "SPOO:"
        rs_28!Value = 1
        rs_28!remark1 = "0 = Spool Name Wihout / 1 = With Date"
        rs_28.Update
    Else
    End If
    rs_28.MoveFirst
    rs_28.Find "code = 98"
    If rs_28.EOF Then
        rs_28.AddNew
        rs_28!code = 98
        rs_28!Series = "AUTOA"
        rs_28!Value = 1
        rs_28!remark1 = "AUTO ADD 1= true, 0 = false"
        rs_28.Update
    Else
    End If
    rs_28.MoveFirst
    rs_28.Find "code = 81"
    If rs_28.EOF Then
        rs_28.AddNew
        rs_28!code = 81
        rs_28!Series = 0x50aedc
        rs_28!Value = 1
        rs_28!remark1 = "Tool Tip"
        rs_28.Update
    Else
    End If
    rs_28.MoveFirst
    rs_28.Find "code = 82"
    If rs_28.EOF Then
        rs_28.AddNew
        rs_28!code = 82
        rs_28!Series = "STBTT"
        rs_28!Value = 1
        rs_28!remark1 = "Tool Tip IN STATUS BAR"
        rs_28.Update
    Else
    End If
    mField_68 = "select * from company " & "order by comp_name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from company " & "order by comp_name", gConMain, adOpenDynamic, adLockOptimistic
    ctl_450.WindowTitle = 1
    ctl_450.Value = mField_a0
    ctl_450.Value = "Company Name"
    ctl_450.Value = ctl_450
    Do
        If Not rs_28.EOF Then
            ctl_450.WindowTitle = ctl_450.WindowTitle
            ctl_450.Value = rs_28!comp_name
            ctl_450.Value = mField_a0
            rs_28.MoveNext
        End If
    Loop
    mField_68 = "select * from company " & "order by LASTACCESS DESC ,comp_name"
    vVar_28.Value = ctl_450
    vVar_28.Open "select * from company " & _
        "order by LASTACCESS DESC ,comp_name", gConMain, adOpenDynamic, adLockOptimistic
    vVar_28.Value = "comp_name"
    vVar_28.Value = "dir_name"
    vVar_28.Value = mField_4
    vVar_28.Value = "comp_name"
    vVar_28.Value = "dir_name"
    If Not (vVar_28.RecordCount) Then
        MsgBox "No Company Exist" & vVar_28 & "Enter New Company", 64, "Message"
        vVar_28.Value = 1
    Else
        vVar_30.Value = ('IAT', '__vbaVarCat')!comp_name
        vVar_28.Value = 0
        ('IAT', '__vbaVarCat').MoveFirst
    End If
    vVar_28.Value = 4
    cbo_comp_name_3cc.Text = gUserName
    vVar_28.Value = ('IAT', '__vbaVarCat')
    cbo_prog_name.Text = gVar_18931e0
End Sub

Private Sub QueryData_8cb560()
    Dim rs_38 As ADODB.Recordset
    mField_68 = "select * from company " & "where comp_name = '" & cbo_comp_name.Text & "' " & _
        "  and dir_name <> '" & ctl_464.Value & "'"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from company " & "where comp_name = '" & cbo_comp_name.Text & "' " & _
        "  and dir_name <> '" & ctl_464.Value & "'", gConMain, adOpenDynamic, adLockOptimistic
    If Not (rs_38.RecordCount) Then
        MsgBox "Company Name Already Exist", 64, "Message"
    End If
End Sub
