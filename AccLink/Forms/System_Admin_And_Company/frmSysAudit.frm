VERSION 5.00
Begin VB.Form frmSysAudit
   Caption         =   "frmSysAudit"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin VB.TextBox txt_id_no
   End
End
Attribute VB_Name = "frmSysAudit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSysAudit (Forms/System_Admin_And_Company/frmSysAudit.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_1c8 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00cd69e0()
    MsgBox "Process Start", 0
    MsgBox "Process End", 0
End Sub

Private Sub QueryData_cd6bb0()
    Dim sVar_18 As String
    mField_48 = "select * from inf where bt = 'PU' order by id_no"
    Call OpenRecordset(mRsTemp, "select * from inf where bt = 'PU' order by id_no")
    Do
        If Not mRsTemp.EOF Then
            txt_id_no.Text = mRsTemp!id_no
            sVar_18 = 0x532318
            sVar_18 = 0x532324
            sVar_18 = 0x532330
            sVar_18 = "BILLHIST"
            sVar_18 = 0x532318
            sVar_18 = "PTHL"
            sVar_18 = "PTLL"
            sVar_18 = 0x532318
            mRsTemp.MoveNext
        End If
    Loop
    MsgBox 0x532374, 0
End Sub

Private Sub QueryData_cd6fb0(ByRef pArg1 As Variant)
    Dim vVar_44 As Variant
    Dim vVar_94 As Variant
    Dim vVar_d4 As Variant
    Me = "select * from " & pArg1 & " " & "where bt = '" & vVar_44 & "' " & "  and id_no = '" & vVar_94 & _
        "' " & "  and vchno <> '" & vVar_d4 & "' "
    Call OpenRecordset(mField_44, "select * from " & pArg1 & " " & "where bt = '" & vVar_44 & "' " & _
        "  and id_no = '" & vVar_94 & "' " & "  and vchno <> '" & vVar_d4 & "' ")
End Sub

Private Sub Proc_00cd7890()
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim sVar_2c As String
    Dim vVar_24 As Variant
    Dim vVar_5c As Variant
    Dim vVar_9c As Variant
    Dim vVar_dc As Variant
    sVar_2c = 0x5323a8
    Call GetPrintSetup()
    Me = 0x5323a8
    Me = "select * from eff " & "where dbcr = 'C' " & "  and bt = 'JV' " & "  and tran_type = '00'"
    Set rs_28 = New ADODB.Recordset
    Me = "select * from JvXRef " & "order by bt2,vchno2,tran_type2"
    Set rs_18 = New ADODB.Recordset
    Me = "select * from payhist " & "where disc_amt > 0 " & "order by bt,our_vchno,our_tran_type"
    Set rs_1c = New ADODB.Recordset
    Do
        Me = "bt2 = '" & vVar_5c & "' " & " and vchno2 = '" & vVar_9c & "' " & " and tran_type2 = '" & _
            vVar_dc & "'"
    Loop
    Me = "acc_code = '" & "0000" & "' " & "  and vchno = '" & Format(vVar_24, "0000") & _
        " JVXREF REC. NOT FOUND...PAYHIST REC : BT = " & "bt2 = '" & vVar_5c & "' " & " and vchno2 = '" & _
        "' "
End Sub

Private Sub Proc_00cd8d20()
    Call Proc_00703b80()
    mField_4c = 9
End Sub

Private Sub QueryData_cd8e50()
    Dim sSqlQuery As String
    Dim vVar_100 As Variant
    Dim vVar_70 As Variant
    Dim vVar_a0 As Variant
    txt_id_no.Text = "In EFF Not In INF"
    txt_id_no.Text = "In EFF Not In TRANTYPE"
    txt_id_no.Text = "In INF Not In TRANTYPE"
    mField_48 = "select * from billhist " & _
        "where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf)"
    mField_48 = "select * from billhist " & "where (bt+tran_type+vchno) in " & _
        "(select bt+tran_type+vchno from billhist " & " MINUS " & " select bt+tran_type+vchno from inf)"
    mField_48 = "select * from billhist order by bt,tran_type,vchno"
    Call OpenRecordset(mRsAux, "select * from billhist order by bt,tran_type,vchno")
    Do
        mField_48 = "select count(*) from  inf " & "where bt = '" & vVar_70 & "' " & "  and tran_type = '" & _
            "Bt = " & vVar_70 & "  TRAN = " & vVar_a0 & " VCHNO = " & "' " & "  and vchno = '" & vVar_100 & _
            "' "
        Call OpenRecordset(mRsCheck, "select count(*) from  inf " & "where bt = '" & vVar_70 & "' " & _
            "  and tran_type = '" & "Bt = " & vVar_70 & "  TRAN = " & vVar_a0 & " VCHNO = " & "' " & _
            "  and vchno = '" & vVar_100 & "' ")
        If 0 <= vVar_70 Then
            MsgBox "Bt = " & vVar_70 & "  TRAN = " & "select count(*) from  inf " & "where bt = '" & vVar_70 & _
                "' " & " VCHNO = " & "select count(*) from  inf " & "where bt = '" & vVar_70 & "' " & _
                "  and tran_type = '" & "Bt = " & vVar_70 & "  TRAN = " & vVar_a0 & " VCHNO = ", 0
        End If
    Loop
    txt_id_no.Text = "In Billhist Not In EFF"
    txt_id_no.Text = "In Payhist Not In INF"
    txt_id_no.Text = "In Payhist Not In EFF"
    mField_48 = "select * from payhist " & _
        "where (bt2+tran_type+vchno) not in (select (bt+tran_type+vchno) from eff)"
    txt_id_no.Text = "In Billhist Not In INF"
    txt_id_no.Text = "Cr. And Db Not Match In EFF"
    mField_48 = "select a.bt,a.tran_type,a.vchno,a.id_no,b.name,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & _
        "from eff a, trantype b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "group by a.bt,a.tran_type,a.vchno,a.id_no,b.name " & _
        "having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'D',0,tran_amt))"
    txt_id_no.Text = "Bill Amt < Rec/pay adjustment"
    mField_48 = "select a.bt,a.tran_type,a.vchno,a.id_no,sum(tran_amt) as billamt,sum(b.adj_amt) AS ADJAMT,sum(b.disc_amt) AS DISCAMT " & _
        "from billhist a, payhist b " & "where a.bt = b.bt2 " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "group by a.bt,a.tran_type,a.vchno,a.id_no " & _
        "having sum(tran_amt) < sum(b.adj_amt+b.disc_amt)"
    txt_id_no.Text = "Dupticate VCH In INF"
    txt_id_no.Text = "Dupticate VCH In PTH"
    txt_id_no.Text = "Dupticate VCH In BillHist"
    mField_48 = "select a.bt,a.tran_type,a.vchno,count(*) AS NOS " & "from billhist a " & _
        "group by a.bt,a.tran_type,a.vchno " & "having count(*) > 1 "
    txt_id_no.Text = "Op. Bill Not match with Master"
    mField_48 = "select a.acc_code,b.name,b.op_bal,sum(amount) AS BILLAMT " & "from opbill a, accmst b " & _
        "where a.acc_code = b.acc_code " & "group by a.acc_code,b.name,b.op_bal " & _
        "having b.op_bal <> sum(amount) "
    txt_id_no.Text = "In BOM NOT IN MST"
    mField_48 = "select compon_code  " & "from  accbom " & _
        "where compon_code not in (select acc_code from accmst) "
    txt_id_no.Text = "Billhist Amont Not Match with EFF "
    mField_48 = "select a.bt,a.tran_type,a.vchno,a.acc_code,a.tran_amt,b.tran_amt from billhist a, eff b where a.bt = b.bt and a.tran_type = b.tran_type  and a.vchno = b.vchno and a.acc_code = b.acc_code  and a.tran_amt <> b.tran_amt"
    Call OpenRecordset(mRsCheck, "select a.bt,a.tran_type,a.vchno,a.acc_code,a.tran_amt,b.tran_amt from billhist a, eff b where a.bt = b.bt and a.tran_type = b.tran_type  and a.vchno = b.vchno and a.acc_code = b.acc_code  and a.tran_amt <> b.tran_amt")
    txt_id_no.Text = "In Valid Final Group"
    mField_48 = "select * from accmst " & "where not (final_grp = 'A000000001' or " & _
        "          final_grp = 'A000000002' or " & "          final_grp = 'A000000003' or " & _
        "          final_grp = 'A000000004')"
    Call OpenRecordset(mRsCheck, "select * from accmst " & "where not (final_grp = 'A000000001' or " & _
        "          final_grp = 'A000000002' or " & "          final_grp = 'A000000003' or " & _
        "          final_grp = 'A000000004')")
    txt_id_no.Text = "In MST NOT IN BOM"
    mField_48 = "select * " & "from  accmst " & "where acc_code not in (select compon_code from accbom) "
    txt_id_no.Text = "Disc. But No Auto JV"
    mField_48 = "select a.name,b.*,c.*,d.*" & "from  accmst a, eff b, payhist c, jvxref d " & _
        "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & _
        "  and b.bt = 'JV' and b.tran_type = '00' " & "  and c.disc_amt > 0 " & "  and d.bt = b.bt " & _
        "  and d.tran_type = b.tran_type " & "  and d.vchno = b.vchno " & "  and d.bt1 = c.bt2" & _
        "  and d.tran_type1 = c.tran_type " & "  and d.vchno1 = c.vchno " & _
        "  and b.tran_amt <> c.disc_amt " & "order by a.name,b.vchno,b.tran_type,b.bt"
    mField_48 = "select a.acc_code,a.name,sum(c.disc_amt) as DISCAMT " & "from  accmst a, payhist c " & _
        "where a.acc_code = c.acc_code " & "  and c.disc_amt > 0 " & "group by a.acc_code,a.name"
    Call OpenRecordset(mRs, "select a.acc_code,a.name,sum(c.disc_amt) as DISCAMT " & _
        "from  accmst a, payhist c " & "where a.acc_code = c.acc_code " & "  and c.disc_amt > 0 " & _
        "group by a.acc_code,a.name")
    Do
        If Not mRs.EOF Then
            mField_48 = "select sum(tran_amt) as JVAMT " & "from  eff " & "where acc_code = '" & _
                mRs!acc_code & "' " & "  and bt = 'JV' " & "  and tran_type = '00'"
            Call OpenRecordset(mRsAux, "select sum(tran_amt) as JVAMT " & "from  eff " & _
                "where acc_code = '" & mRs!acc_code & "' " & "  and bt = 'JV' " & "  and tran_type = '00'")
            If mRs!discamt <> mRsAux!jvamt Then
                MsgBox mRs!discamt & " JV = " & mRs!jvamt & "  DISC : " & mRs!discamt, 0
            Else
            End If
            mRs.MoveNext
        End If
    Loop
    Call OpenRecordset(mRs, "select sum(tran_amt) as JVAMT " & "from  eff " & "where acc_code = '" & _
        mRs!acc_code & "' " & "  and bt = 'JV' " & "  and tran_type = '00'")
    sSqlQuery = "select * from eff "
    sSqlQuery = "where (bt+tran_type) not in (select (bt+tran_type) from trantype)"
    sSqlQuery = "select * from inf "
    sSqlQuery = "where (bt+our_tran_type+our_vchno) not in (select (bt+tran_type+vchno) from inf)"
End Sub

Private Sub Proc_00cdb4d0(ByRef pArg1 As Variant)
    mField_4c = Me
End Sub
