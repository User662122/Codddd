VERSION 5.00
Begin VB.Form frmLdrPrnTreeACGrp
   Caption         =   "frmLdrPrnTreeACGrp"
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin VB.CheckBox chk_344
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmLdrPrnTreeACGrp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLdrPrnTreeACGrp (Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 13)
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
Private mField_6c As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_ed00e0(ByRef pArg1 As Variant)
    Dim sSqlQuery As String
    Dim sVar_2c As String
    Dim vVar_12c As Variant
    mField_84 = 65535
    Do
        mField_44.AddNew
    Loop
    Do
        mField_44.AddNew
        mField_44!acc_code = 0
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    mField_6c = "delete from ldr3"
    mField_6c = "select * from ldr3 order by acc_code_grp,acc_code"
    Call OpenRecordset(mField_68, "select * from ldr3 order by acc_code_grp,acc_code")
    If pArg1 = 2 Then
        MsgBox "Under Devlopment", 0
    Else
        CrystalReport1.DataFiles(0) = gDataPath
        CrystalReport1.ReportFileName = ctl_30c
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = ctl_30c & gDbPassword
        CrystalReport1.Value = vVar_12c
        CrystalReport1.Value = gCompName
        CrystalReport1.Value = gCompAdr2
        CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", Trim(gCompAdr3)) & gCompCity & "'"
        CrystalReport1.Value = CStr(0)
        sVar_2c = 0x4fb0a0
        Call Proc_007171b0()
        CrystalReport1.Action = 1
    End If
    sSqlQuery = "delete from ldr1"
End Sub

Private Sub AddRecord_ed2890()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_84 = 65535
    mField_6c = "select * from Control " & "where prog_name = 'LDRPRN'"
    Call OpenRecordset(mSql, "select * from Control " & "where prog_name = 'LDRPRN'")
    If Not (mSql.RecordCount) Then
        mSql.AddNew
        mSql!prog_name = "LDRPRN"
        mSql!no_1 = 1
        mSql.Update
    Else
        mSql!no_1 = 0
        mSql.Update
        If 1 = mSql!no_1 Then
            mField_7c = 65535
        Else
            mSql!no_1 = 1
            mSql.Update
        End If
    End If
    mField_6c = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mField_44, "select * from ldr1 order by acc_code")
    mField_6c = "Select * from accmst " & "order by name"
    Call OpenRecordset(mRsCheck, "Select * from accmst " & "order by name")
    mField_6c = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsTemp, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    mField_6c = "select a.*,b.name,b.grp_flag from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRsAux, "select a.*,b.name,b.grp_flag from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    mField_6c = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "  and b.grp_flag = 'Y' " & "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and b.grp_flag = 'Y' " & _
        "order by parent_code,compon_code")
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub SaveRecord_ed32e0(ByRef pArg1 As Variant)
    If mField_7c = 0 Then
        mSql!no_1 = 0
        mSql.Update
    End If
End Sub

Private Sub DeleteRecord_ed3960()
    Dim rs_c8 As ADODB.Recordset
    Dim vVar_194 As Variant
    Dim vVar_1d4 As Variant
    mField_6c = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_6c = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_c8 = New ADODB.Recordset
    mField_6c = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(0, "select * from trantype " & "order by bt,tran_type")
    Me = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
        "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' "
    If mField_84 <> 0 Then
        mField_6c = "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' "
    End If
    mField_6c = "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mField_48, "select * from trantype " & "order by bt,tran_type" & _
        "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Do
        Do
            Do
                mField_6c = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & _
                    "yyyymmdd" & "' " & "  and vchno = '" & vVar_194 & "' " & "  and acc_code2 = '" & _
                    vVar_1d4 & "'"
                Call OpenRecordset("select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_348.Text, "yyyymmdd") & "' ", "select * from eff " & "where bt = '" & "' " & _
                    "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_194 & "' " & _
                    "  and acc_code2 = '" & vVar_1d4 & "'")
                mField_6c = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                    "yyyymmdd" & "' " & "  and tran_type = '" & vVar_194 & "' " & "  and line_no = " & _
                    IIf(0 = vVar_1d4, 1, 0)
                Call OpenRecordset("select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_348.Text, "yyyymmdd") & "' ", "select * from effline " & "where bt = '" & _
                    "' " & "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_194 & "' " & _
                    "  and line_no = " & IIf(0 = vVar_1d4, 1, 0))
                Do
                    mField_6c = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                        "yyyymmdd" & "' " & "  and tran_type = '" & vVar_194 & "' " & "  and line_no = " & _
                        IIf(0 = vVar_1d4, 1, 0)
                    Call OpenRecordset(mField_58, "select * from effline " & "where bt = '" & "' " & _
                        "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_194 & "' " & _
                        "  and line_no = " & IIf(0 = vVar_1d4, 1, 0))
                    mField_6c = "bt = '" & "' " & "  and tran_type = '" & "'"
                Loop
            Loop
            mField_6c = "bt = '" & "' " & "  and tran_type = '" & "'"
            If "PA" = "bt = '" & "' " Then
                mField_6c = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & _
                    "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = "") & "' " & _
                    "  and line_no = " & IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & _
                    "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)
                Call OpenRecordset("select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_348.Text, "yyyymmdd") & "' ", "select * from effline " & "where bt = '" & _
                    "' " & "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & _
                    "  and tran_type = '" & (0 Or "" = "") & "' " & "  and line_no = " & _
                    IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & "' and " & _
                    "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0))
            Else
            End If
            If IsNull(0) <> 1 Then
                mField_6c = "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & _
                    "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & (0 Or "" = "") & _
                    "' "
                Call OpenRecordset("select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
                    "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
                    "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & _
                    "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & _
                    "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
                    "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
                    Format(ctl_348.Text, "yyyymmdd") & "' ", "select naration from ptl " & "where bt = '" & _
                    "' " & "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & _
                    "  and acc_code = '" & (0 Or "" = "") & "' ")
            End If
        Loop
    Loop
    Me = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
        "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 "
    Call OpenRecordset("select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & _
        "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 ", "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & _
        "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
End Sub

Private Sub DeleteRecord_ee1ed0()
    Dim rs_f0 As ADODB.Recordset
    Dim vVar_1bc As Variant
    Dim vVar_1fc As Variant
    Dim vVar_2bc As Variant
    mField_6c = "delete from tmpprn1 where frm_name = 'ACCLDR'"
    mField_6c = "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"
    Set rs_f0 = New ADODB.Recordset
    mField_6c = "select * from trantype " & "order by bt,tran_type"
    Call OpenRecordset(0, "select * from trantype " & "order by bt,tran_type")
    Me = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,d.acc_code_grp " & _
        "from accmst a, eff b, inf c, ldr3 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' "
    If mField_84 <> 0 Then
        mField_6c = "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' "
    End If
    mField_6c = "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' " & _
        "order by d.sr_no,d.acc_code_grp,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"
    Call OpenRecordset(mField_48, "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,d.acc_code_grp " & _
        "from accmst a, eff b, inf c, ldr3 d " & "where a.acc_code = d.acc_code " & _
        "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_348.Text, "yyyymmdd") & "' ")
    Do
        mField_6c = "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,b.acc_code_grp  " & _
            "from accmst a ,ldr3 b " & "where a.acc_code = b.acc_code  " & _
            "  and a.acc_code not in (select acc_code from eff) " & "  and b.acc_code_grp = '" & _
            ctl_348.Text & "' " & "  and a.op_bal > 0 "
        Call OpenRecordset(mField_4c, "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,b.acc_code_grp  " & _
            "from accmst a ,ldr3 b " & "where a.acc_code = b.acc_code  " & _
            "  and a.acc_code not in (select acc_code from eff) " & "  and b.acc_code_grp = '" & _
            ctl_348.Text & "' " & "  and a.op_bal > 0 ")
    Loop
    Do
        Do
            Me = "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & _
                "  and vchno = '" & vVar_1bc & "' " & "  and acc_code2 = '" & vVar_1fc & "'"
            Call OpenRecordset(mField_5c, "select * from eff " & "where bt = '" & "' " & _
                "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_1bc & "' " & _
                "  and acc_code2 = '" & vVar_1fc & "'")
            Me = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "yyyymmdd" & "' " & _
                "  and tran_type = '" & vVar_1bc & "' " & "  and line_no = " & IIf(0 = vVar_1fc, 1, 0)
            Call OpenRecordset(mField_58, "select * from effline " & "where bt = '" & "' " & _
                "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_1bc & "' " & _
                "  and line_no = " & IIf(0 = vVar_1fc, 1, 0))
            Do
                mField_6c = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & _
                    "yyyymmdd" & "' " & "  and tran_type = '" & vVar_1bc & "' " & "  and line_no = " & _
                    IIf(0 = vVar_1fc, 1, 0)
                Call OpenRecordset(mField_58, "select * from effline " & "where bt = '" & "' " & _
                    "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_1bc & "' " & _
                    "  and line_no = " & IIf(0 = vVar_1fc, 1, 0))
                mField_6c = "bt = '" & "' " & "  and tran_type = '" & "'"
            Loop
        Loop
        mField_6c = vVar_2bc
        Do
            Call Proc_00707580()
            If "PA" = "" = "" Then
                mField_6c = "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "'" & _
                    "" = 0 & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & "  and line_no = " & _
                    IIf(0 = IIf((0 Or "" = 0), 0, Trim(0) & "'" & "bt = '" & "' and " & "tran_type = '" & _
                    "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)
                Call OpenRecordset(mField_58, "select * from effline " & "where bt = '" & "' " & _
                    "  and vchno = '" & "'" & "" = 0 & "' " & "  and tran_type = '" & "bt = '" & "' and " & _
                    "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & _
                    "  and line_no = " & IIf(0 = IIf((0 Or "" = 0), 0, Trim(0) & "'" & "bt = '" & "' and " & _
                    "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0))
            End If
            If IsNull(0) <> 1 Then
                mField_6c = "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "'" & _
                    "" = 0 & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & _
                    "id_no = '" & Trim(0) & "'" & Trim(0) & "' "
                Call OpenRecordset(mField_60, "select naration from ptl " & "where bt = '" & "' " & _
                    "  and id_no = '" & "'" & "" = 0 & "' " & "  and acc_code = '" & "bt = '" & "' and " & _
                    "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' ")
            End If
        Loop
        Call Proc_00707660()
    Loop
End Sub

Private Sub Proc_00eefee0(ByRef pArg1 As Variant)
    Dim sVar_2c As String
    Dim vVar_74 As Variant
    Dim vVar_b8 As Variant
    sVar_2c = 0x508f6c
    vVar_74 = pArg1
    Do
        If Not (vVar_b8 <> pArg1) Then
            If "N" = "0000" Then
                mField_68!acc_code_grp = pArg1
            End If
        End If
    Loop
End Sub
