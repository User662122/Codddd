VERSION 5.00
Begin VB.Form frmJobRegister
   Caption         =   "frmJobRegister"
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin VB.Label lbl_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmJobRegister"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJobRegister (Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_80 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00dfdf60()
    mRs = "Date"
    CrystalReport1.Destination = 1
    CrystalReport1.Action = CrystalReport1
End Sub

Private Sub Proc_00dfe130()
    Dim vVar_28 As Variant
    Dim vVar_34 As Variant
    Dim vVar_58 As Variant
    mRs = "Date"
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = vVar_34 & gDbPassword
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_58
    CrystalReport1.Value = vVar_28
    CrystalReport1.Value = vVar_58
    CrystalReport1.Action = 1
End Sub

Private Sub Proc_00dfe7e0()
    CrystalReport1.WindowState = 2
    CrystalReport1.Action = CrystalReport1
End Sub

Public Sub ProcSetLabel(ByRef pArg1 As Variant)
    Dim rs_18 As ADODB.Recordset
    Dim sSql_1c As String
    Set rs_18 = New ADODB.Recordset
    sSql_1c = "select * from company"
    If rs_18.State = 1 Then
        rs_18.Close
    End If
    rs_18.Open "select * from company", gCon, adOpenDynamic, adLockReadOnly
    pArg1.DataFiles(0) = gDataPath & "Accurate.mdb"
    pArg1.ReportFileName = App.Path & "\Reports\JobDate.rpt"
    pArg1.Value = "Add1 = ' " & rs_18!comp_adr1 & "'"
    pArg1.Value = "Add2 = ' " & rs_18!comp_adr2 & "'"
    pArg1.Value = "Add3 = ' " & rs_18!comp_adr3 & "'"
    pArg1.Value = "City = ' " & rs_18!comp_city & "'"
    pArg1.Value = "CName = ' " & rs_18!comp_name & "' "
    pArg1.Value = "Commissionarate = ' " & rs_18!exc_coll & "' "
    pArg1.Value = "Division = ' " & rs_18!exc_div & "' "
    pArg1.Value = "EccNo = ' " & rs_18!ecc_no & "' "
    pArg1.Value = "FromDate = ' " & ctl_324.Text & "' "
    pArg1.Value = "Range = ' " & rs_18!exc_range & "' "
    pArg1.Value = "RegnNo = ' " & rs_18!pla_no & "' "
    pArg1.Value = "ToDate = ' " & ctl_320.Text & "' "
End Sub

Public Sub procSetReport_New()
    Dim rs_30 As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Dim rs_64 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_bc As ADODB.Recordset
    Dim sSql_ac As String
    Dim vVar_104 As Variant
    Dim vVar_10c As Variant
    Dim vVar_310 As Variant
    Dim vVar_318 As Variant
    Dim vVar_340 As Variant
    Dim vVar_348 As Variant
    Dim vVar_dc As Variant
    Dim vVar_e4 As Variant
    Dim vVar_ec As Variant
    Dim vVar_f4 As Variant
    Dim vVar_fc As Variant
    Set rs_bc = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_38 = New ADODB.Recordset
    Set rs_64 = New ADODB.Recordset
    Set rs_34 = New ADODB.Recordset
    Set rs_30 = New ADODB.Recordset
    sSql_ac = "delete * from tempfinal"
    If rs_64.State = 1 Then
        rs_64.Close
    End If
    rs_64.Open "delete * from tempfinal", vVar_348, vVar_340, adLockReadOnly
    Me = "select a.party_cd,a.item_cd,b.name as PartyName,c.name as ItemName, sum(a.qty) as QTY " & _
        "from jobissue a ,accMst b,item c " & "where a.party_cd=b.acc_code " & "  and a.item_cd=c.itemcode " & _
        "  and format(billdt,'yyyymmdd') < '" & Format(ctl_324.Value, "yyyymmdd") & "' " & _
        "group by a.party_cd,a.item_cd,b.name,c.name"
    rs_bc.Open mRsCheck, vVar_318, vVar_310, 0
    Do
        If Not rs_bc.EOF Then
            Me = "select sum(a.ret_qty_kg) as QTYREC, sum(wastage) as QTYWAST " & _
                "from jobreceipt a, jobissue b " & "where a.billno = b.billno " & "  and b.party_cd = '" & _
                vVar_dc & "' " & "  and format(receiptdt,'yyyymmdd') < '" & _
                Format(ctl_324.Value, "yyyymmdd") & "' "
            Set rs_78 = New ADODB.Recordset
            rs_78.Open mRsCheck, -16, adOpenDynamic, adLockOptimistic
            Me = "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,RECEIPTQTYWGT,WASTAGE,sr_no) " & _
                "VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#, " & "       'OP. STOCK'," & "'" & _
                "       '" & vVar_e4 & "'," & Val(0) & "'" & Val(0) & ",-1 )"
            gCon.Execute mRsCheck
            rs_bc.MoveNext
        End If
    Loop
    rs_bc.Close
    If rs_78.State = 1 Then
        rs_78.Close
    End If
    Do
        On Error Resume Next
        On Error GoTo ErrHandler
        rs_bc.Open "select a.*,b.name as PartyName,c.name as ItemName from jobissue a ,accMst b,item c" & _
            " where a.party_cd=b.acc_code " & " and a.item_cd=c.itemcode " & _
            " and format(billdt,'yyyymmdd') = '" & Format(ctl_324.Value, "yyyymmdd") & _
            "'", vVar_318, vVar_310, adLockOptimistic
        Do
            If Not rs_bc.EOF Then
                If rs_38.State = 1 Then
                    rs_38.Close
                End If
                rs_38.Open "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,sr_no) VALUES(#" & _
                    Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & ctl_32c & "'," & vVar_e4 & ",#" & vVar_ec & _
                    "'," & Val(Trim(vVar_f4)) & ",#" & Format(vVar_fc, "mm/dd/yyyy") & "#,'" & "'" & _
                    ")", 200, adOpenDynamic, adLockOptimistic
            Else
            End If
            If rs_38.State = 1 Then
                rs_38.Close
            End If
            rs_38.Open "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,DIFF,sr_no) VALUES(#" & _
                Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & "'," & vVar_e4 & ",#" & vVar_ec & "'," & _
                Val(Trim(0)) & ",#" & Format(0, "mm/dd/yyyy") & "#, " & "'" & _
                ")", 328, adOpenDynamic, adLockOptimistic
            rs_bc.MoveNext
        Loop
        rs_bc.Close
        rs_78.Open "SELECT JOBReceipt.*, AccMst.Name as partyname,  Item.Name as itemname " & _
            "FROM ((JOBReceipt INNER JOIN JOBIssue ON JOBReceipt.BILLNO = JOBIssue.BILLNO) INNER JOIN AccMst ON JOBIssue.PARTY_CD = AccMst.Acc_code) INNER JOIN Item ON JOBReceipt.RET_ItemCode = Item.ItemCode " & _
            "Where (JOBReceipt.ReceiptDT = #" & Format(ctl_324.Value, "mm/dd/yyyy") & _
            "#", 360, adOpenDynamic, adLockOptimistic
        Do
            If rs_38.State = 1 Then
                rs_38.Close
            End If
            rs_38.Open "insert into TEMPFINAL(ISSUEDATE,PARTYNAME,PRODUCEITEM,RECEIPTNO,RECEIPTDATE,RECEIPTQTYWGT,RECEIPTQTYMTR,DIFF,WASTAGE,sr_no) VALUES(#" & _
                Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & "','" & vVar_e4 & "'," & Val(Trim(0)) & ",#" & _
                Format(0, "mm/dd/yyyy") & "#, " & "'" & vVar_104 & "'" & (0 - 0) & "'" & vVar_10c & "'" & _
                ")", 620, adOpenDynamic, adLockOptimistic
            rs_78.MoveNext
        Loop
        rs_78.Close
    Loop
    If rs_38.State = 1 Then
        rs_38.Close
    End If
    sSql_ac = "select * from tempfinal order by partyname,issuedate,sr_no"
    If rs_34.State = 1 Then
        rs_34.Close
    End If
    rs_34.Open "select * from tempfinal order by partyname,issuedate,sr_no", "Party", ctl_324.Value, 128
    If rs_34.RecordCount > 0 Then
        rs_34.MoveFirst
    End If
    If rs_34.RecordCount > 0 Then
        Do
            If Not rs_34.EOF Then
                rs_34!diff = 732
                rs_34.Update
                rs_34.MoveNext
            End If
        Loop
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmJobRegister", "procSetReport_New", Err.Number, Err.Description)
End Sub
