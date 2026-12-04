VERSION 5.00
Begin VB.Form frmIntCal
   Caption         =   "frmIntCal"
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin VB.ComboBox cbo_318
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmIntCal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmIntCal (Forms/Transactions_Banking_JV_Cash/frmIntCal.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_c5bf70(ByRef pArg1 As Variant)
    Dim sSqlQuery As String
    Dim sVar_2c As String
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    If pArg1 = 3 Then
    Else
        Do
            mRsCheck.AddNew
            mRsCheck!acc_code = 0
        Loop
        MsgBox "No Data Selected For Report", 64, "Message"
        If pArg1 = 2 Then
        Else
            CrystalReport1.DataFiles(0) = CrystalReport1
            CrystalReport1.ReportFileName = ctl_334
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = ctl_334 & gDbPassword
            CrystalReport1.Value = vVar_e8
            CrystalReport1.Value = vVar_44
            CrystalReport1.Value = gCompAdr2
            CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", Trim(gCompAdr3)) & _
                gCompCity & "'"
            CrystalReport1.Value = CStr(Val(cbo_318.Text))
            CrystalReport1.Value = CStr(0)
            sVar_2c = 0x52d9ac
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
    sSqlQuery = "delete from ldr1"
End Sub

Private Sub AddRecord_c5d6d0()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_68 = "select * from Control " & "where prog_name = 'LDRPRN'"
    Call OpenRecordset(mField_48, "select * from Control " & "where prog_name = 'LDRPRN'")
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!prog_name = "LDRPRN"
        mField_48!no_1 = 1
        mField_48.Update
    Else
        mField_48!no_1 = 0
        mField_48.Update
        If 1 = mField_48!no_1 Then
            mField_78 = 65535
        Else
            mField_48!no_1 = 1
            mField_48.Update
        End If
    End If
    mField_68 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mField_68 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    mField_68 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from accbom " & "order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    mField_68 = "select * from Control " & "where prog_name = 'INTAC'"
    Call OpenRecordset(mSql, "select * from Control " & "where prog_name = 'INTAC'")
    mField_84 = ""
    If Not (mSql.RecordCount) Then
        mField_84 = Trim(mSql!Series) & Format(mSql!no_1, "000000000")
    End If
    mField_68 = 2 & mField_88 & "'"
    Call OpenRecordset(mField_54, 2 & mField_88 & "'")
    mField_68 = "select * from Control " & "where prog_name = 'JV'"
    Call OpenRecordset(mSql, "select * from Control " & "where prog_name = 'JV'")
    mField_68 = 2 & mField_88 & "'"
    Call OpenRecordset(mField_5c, 2 & mField_88 & "'")
    mField_68 = 2 & mField_88 & "'"
    Call OpenRecordset(mField_58, 2 & mField_88 & "'")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
    sSqlQuery = "select * from trantype "
    sSqlQuery = "where bt = 'JV' and tran_type = '"
    sSqlQuery = "select * from inf "
    sSqlQuery = "select * from eff "
End Sub

Private Sub SaveRecord_c5ea00(ByRef pArg1 As Variant)
    If mField_78 = 0 Then
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub DeleteRecord_c5eb50()
    Dim rs_b4 As ADODB.Recordset
    mField_68 = "delete from tmpprn1 where frm_name = 'INTCAL'"
    mField_68 = "select * from tmpprn1 " & "where frm_name = 'INTCAL' " & "order by code1"
    Set rs_b4 = New ADODB.Recordset
    mField_68 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c, ldr1 d " & "where a.grp_flag <> 'Y' " & _
        "  and a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_328.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c, ldr1 d " & "where a.grp_flag <> 'Y' " & _
        "  and a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_328.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    mField_68 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a, ldr1 b  " & _
        "where a.acc_code = b.acc_code " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 "
    Call OpenRecordset(0, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a, ldr1 b  " & _
        "where a.acc_code = b.acc_code " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 ")
    mField_68 = "update tmpprn1 " & "set day_cr = cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date " & _
        "where cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date  > 0 "
    mField_68 = "update tmpprn1 " & "set prod_1 = bal_1 / 365 * day_cr, " & "    prod_2 = bal_2 / 365 * day_cr"
End Sub

Private Sub QueryData_c65600()
    Dim sSqlQuery As String
    Dim sVar_270 As String
    Dim sVar_44 As String
    mField_68 = "Select * from accmst " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "order by name")
    mField_68 = 2 & mField_88 & "' " & "  and format(vchdate,'yyyymmdd') = '" & _
        Format(ctl_328.Text, "yyyymmdd") & "' " & "  and adj_amt < 0"
    Call OpenRecordset(mField_5c, 2 & mField_88 & "' " & "  and format(vchdate,'yyyymmdd') = '" & _
        Format(ctl_328.Text, "yyyymmdd") & "' " & "  and adj_amt < 0")
    Do
        mField_68 = "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & ctl_328.Text & "'"
        Call OpenRecordset(mField_58, "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & _
            ctl_328.Text & "'")
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    sVar_270 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        mField_80 = Trim(Format((ctl_328.Text + 1), "#########0"))
        mField_80 = Trim(Trim(Format((ctl_328.Text + 1), "#########0")))
        mField_80 = Trim(Trim(Format((ctl_328.Text + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((ctl_328.Text + 1), "#########0"))))
    Else
        mField_68 = "select * from trantypeser " & "where bt = '" & _
            Trim(Trim(Format((ctl_328.Text + 1), "#########0"))) & "' " & "  and tran_type = '" & _
            ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "' " & _
            "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & _
            Format(ctl_328.Text, "yyyymm") & "'"
        Call OpenRecordset(mField_60, "select * from trantypeser " & "where bt = '" & _
            Trim(Trim(Format((ctl_328.Text + 1), "#########0"))) & "' " & "  and tran_type = '" & _
            ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "' " & _
            "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & _
            Format(ctl_328.Text, "yyyymm") & "'")
        mField_68 = "select * from trantypeser " & "where bt = '" & ctl_328.Text & "' " & _
            "  and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & _
            "' " & "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & _
            Format(ctl_328.Text, "yymmdd") & "'"
        Call OpenRecordset(mField_60, "select * from trantypeser " & "where bt = '" & ctl_328.Text & "' " & _
            "  and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & _
            "' " & "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & _
            Format(ctl_328.Text, "yymmdd") & "'")
        mField_80 = ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "' " & _
            "  and format(vchdate,'yyyymmdd') = '") & Trim(Format((ctl_328.Text + 1), "0000"))
    End If
    sVar_44 = "JV"
    Call PostLedgerVoucher()
    sVar_44 = "JV"
    Call PostLedgerVoucher()
    sSqlQuery = "select * from inf "
End Sub
