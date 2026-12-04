VERSION 5.00
Begin VB.Form frmBrp
   Caption         =   "frmBrp"
   Begin MSComctlLib.ListView lvw_308
   End
   Begin VB.Label lbl_30c
   End
   Begin VB.Label lbl_310
   End
   Begin VB.Label lbl_314
   End
   Begin VB.Label lbl_318
   End
   Begin MSFlexGridLib.MSFlexGrid msf_no_1
   End
   Begin MSFlexGridLib.MSFlexGrid msf_320
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_Line1
   End
End
Attribute VB_Name = "frmBrp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBrp (Forms/Transactions_Banking_JV_Cash/frmBrp.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 15)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_138 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_200 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_ac78e0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_50 As Variant
    Dim vVar_84 As Variant
    Dim vVar_94 As Variant
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete from ldr1"
        Do
            mRs.MoveFirst
            mRs.Find "Name = '" & "'"
            If Not mRs.EOF Then
                mRsCheck.AddNew
                mRsCheck!acc_code = mRs!acc_code
                mRsCheck.Update
            End If
        Loop
        MsgBox "No Data Selected For Report", 64, "Message"
        If pArg1 <> 2 Then
            CrystalReport1.DataFiles(0) = gDataPath
            CrystalReport1.ReportFileName = App.Path
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App.Path & gDbPassword
            CrystalReport1.Value = vVar_84
            CrystalReport1.Value = vVar_50
            CrystalReport1.Value = gCompAdr2
            CrystalReport1.Value = gCompCity
            CrystalReport1.Value = CStr(mRs.EOF)
            CrystalReport1.Value = vVar_94
            CrystalReport1.WindowState = 2
            CrystalReport1.Value = vVar_94
            sVar_28 = 0x5214cc
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub AddRecord_ac8c00()
    Call Proc_00703b80()
    mField_58 = "select * from Control " & "where prog_name = 'LDRPRN'"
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
            mField_68 = 65535
        Else
            mSql!no_1 = 1
            mSql.Update
        End If
    End If
    mField_58 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & _
        "order by name")
    mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03'  " & _
        "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03'  " & _
        "  and sys_flag <> 'Y' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
End Sub

Private Sub DeleteRecord_aca820()
    Dim rs_38 As ADODB.Recordset
    mField_58 = "delete from tmpbrp"
    gCon.Execute "delete from tmpbrp"
    mField_58 = "select * from tmpbrp " & "order by bt,tran_type,acc_code"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select * from tmpbrp " & "order by bt,tran_type,acc_code", gCon, adOpenDynamic, adLockOptimistic
    mRsCheck.MoveFirst
    Do
        mField_58 = "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & _
            "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & _
            "  and a.acc_code = d.acc_code " & "  and format(a.chqdate,'yyyymmdd') <= '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "order by a.bt,b.vchdate"
        mField_58 = "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & _
            "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & _
            "  and a.line_no = d.line_no " & "  and format(a.chqdate,'yyyymmdd') <= '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "order by a.bt,b.vchdate"
        mField_58 = "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & _
            "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & _
            "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "order by a.bt,b.vchdate"
        mField_58 = "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' "
        mField_58 = "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & _
            "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' "
        mField_58 = "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & _
            "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & _
            "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & _
            "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
            mRsCheck!acc_code & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4"
        Call OpenRecordset(mField_48, "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & _
            "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
            "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & mRsCheck!acc_code & "' " & _
            "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
            "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
            "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
            "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & _
            "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & _
            "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
            mRsCheck!acc_code & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & _
            Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4")
        rs_38.AddNew
        rs_38!bt = "PA"
        rs_38!tran_type = "O"
        rs_38!acc_code1 = mRsCheck!acc_code
        rs_38!acc_code = mRsCheck!acc_code
        rs_38!Line1 = "BALANCE AS PER OUR BANK BOOK"
        rs_38!grp_code = 0
        rs_38!tran_amt = mField_6c
        rs_38.Update
        mField_48.MoveFirst
        mField_48.Find "BT = 'PA'"
        If Not mField_48.EOF Then
            rs_38.AddNew
            rs_38!bt = "PA"
            rs_38!tran_type = "O"
            rs_38!acc_code1 = mRsCheck!acc_code
            rs_38!acc_code = mField_48!acc_code
            rs_38!Line1 = "ADD : CHEQUE ISSUE BUT NOT PRESENTED"
            rs_38!grp_code = 1
            rs_38!tran_amt = 0
            rs_38.Update
        End If
        If Not mField_48.EOF Then
            Do
                If "PA" = mField_48!bt Then
                    rs_38.AddNew
                    rs_38!bt = mField_48!bt
                    rs_38!id_no = mField_48!id_no
                    rs_38!VchNo = mField_48!VchNo
                    rs_38!acc_code1 = mRsCheck!acc_code
                    rs_38!acc_code = mField_48!acc_code
                    rs_38!BankName = Left(mField_48!BankName, 25)
                    rs_38!ChqNo = mField_48!ChqNo
                    rs_38!ChqDate = mField_48!ChqDate
                    rs_38!bankdate = mField_48!bankdate
                    rs_38!tran_type = mField_48!tran_type
                    rs_38!tran_amt = rsTemp!tran_amt
                    rs_38!Line1 = 0x5217bc
                    rs_38!grp_code = 2
                    rs_38.Update
                    rsTemp.MoveNext
                End If
            Loop
        End If
        rsTemp.MoveFirst
        rsTemp.Find "BT = 'RE'"
        If Not rsTemp.EOF Then
            rs_38.AddNew
            rs_38!bt = "RE"
            rs_38!tran_type = "O"
            rs_38!acc_code1 = mRsCheck!acc_code
            rs_38!acc_code = mField_48!acc_code
            rs_38!Line1 = "LESS : CHEQUE RECEIVED BUT NOT DEPOSITED"
            rs_38!grp_code = 3
            rs_38!tran_amt = 0
            rs_38.Update
        End If
        If Not mField_48.EOF Then
            Do
                If "RE" = mField_48!bt Then
                    rs_38.AddNew
                    rs_38!bt = mField_48!bt
                    rs_38!id_no = mField_48!id_no
                    rs_38!VchNo = mField_48!VchNo
                    rs_38!acc_code1 = mRsCheck!acc_code
                    rs_38!acc_code = mField_48!acc_code
                    rs_38!BankName = Left(mField_48!BankName, 25)
                    rs_38!ChqNo = mField_48!ChqNo
                    rs_38!ChqDate = mField_48!ChqDate
                    rs_38!bankdate = mField_48!bankdate
                    rs_38!tran_type = mField_48!tran_type
                    rs_38!tran_amt = rsTemp!tran_amt
                    rs_38!Line1 = 0x5217bc
                    rs_38!grp_code = 4
                    rs_38.Update
                    rsTemp.MoveNext
                End If
            Loop
        End If
        rs_38.AddNew
        rs_38!bt = "bt"
        rs_38!tran_type = "O"
        rs_38!acc_code1 = mRsCheck!acc_code
        rs_38!Line1 = "BANK BALANCE AS PER BANK STATEMENT "
        rs_38!grp_code = 5
        rs_38!tran_amt = (0 + rs_38!tran_amt)
        rs_38.Update
        mRsCheck.MoveNext
    Loop
End Sub

Private Sub QueryData_ad15c0()
    Dim vVar_b4 As Variant
    Me = "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code = '" & vVar_b4 & _
        "' " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
        "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & _
        Format(ctl_33c.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsTemp, mField_58)
    mField_58 = "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code = '" & _
        "' " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "
    Call OpenRecordset(mRsTemp, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code = '" & "' " & "  and a.acc_code not in (select acc_code from eff) " & _
        "  and a.op_bal > 0 ")
    mField_6c = (-1 * 0)
End Sub
