VERSION 5.00
Begin VB.Form frmUpd1
   Caption         =   "frmUpd1"
   Begin VB.TextBox txt_338
   End
End
Attribute VB_Name = "frmUpd1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmUpd1 (Forms/System_Admin_And_Company/frmUpd1.frm)
' SQL/ADO Procs : 12 (Total Procedures in Binary: 16)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00fbc320()
    If Not ("" = Trim(ctl_34c.Value)) Then
        mField_48.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00fbc910()
    If Not ("" = Trim(ctl_350.Value)) Then
        mField_4c.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00fbcf00()
    mRsCheck.MoveFirst
    mRsCheck.Find "name = '" & ctl_348.Value & "'"
    If mRsCheck.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
End Sub

Private Sub QueryData_fbd1a0()
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim sVar_1c As String
    Dim vVar_130 As Variant
    Dim vVar_90 As Variant
    Dim vVar_f0 As Variant
    mField_64 = "select * from accmst order by name"
    Call OpenRecordset(rs_24, "select * from accmst order by name")
    mField_64 = "select distinct trim(a.name) as name " & "from accmst a, opbill b " & _
        "where b.tran_type = '98' " & "  and a.acc_code = b.acc_code "
    Call OpenRecordset(0, "select distinct trim(a.name) as name " & "from accmst a, opbill b " & _
        "where b.tran_type = '98' " & "  and a.acc_code = b.acc_code ")
    Do
        MsgBox "Please Define " & Trim(0) & "(EXC) In Master", 0
        sVar_1c = "Y"
    Loop
    If "Y" = "Y" Then
        MsgBox "First Define EXC Code", 0
    End If
    mField_64 = "select * from accmst order by name"
    Call OpenRecordset(mRs, "select * from accmst order by name")
    Call OpenRecordset(rs_24, "select * from accmst order by name")
    mField_64 = "select * from opbill " & "where tran_type = '98'"
    Call OpenRecordset(rs_20, "select * from opbill " & "where tran_type = '98'")
    Do
        mField_64 = "update billhist " & "set acc_code = '" & ctl_344 & "' " & "where bt = '" & "' " & _
            "  and vchno = '" & vVar_f0 & "' " & "  and tran_type = '" & vVar_130 & "'"
    Loop
    MsgBox "update billhist " & "set acc_code = '" & ctl_344 & "' ", vVar_90, "(EXC) In Master"
    MsgBox "Please RUN System Update", 0
End Sub

Private Sub SaveRecord_fbee00()
    mField_64 = "select * from eff " & "where acc_code2 = '*From SL*' or acc_code2 = '*From PU*' " & _
        "order by bt,id_no"
    Call OpenRecordset(mRsTemp, "select * from eff " & _
        "where acc_code2 = '*From SL*' or acc_code2 = '*From PU*' " & "order by bt,id_no")
    gCon.BeginTrans
    Do
        If Not mRsTemp.EOF Then
            mField_64 = "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & "  and id_no = '" & _
                mRsTemp!id_no & "' " & "  and acc_code2 <> '" & mRsTemp!acc_code2 & "' " & "  and dbcr <> '" & _
                mRsTemp!dbcr & "' " & "order by tran_amt desc"
            Call OpenRecordset(0, "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and id_no = '" & mRsTemp!id_no & "' " & "  and acc_code2 <> '" & mRsTemp!acc_code2 & "' " & _
                "  and dbcr <> '" & mRsTemp!dbcr & "' " & "order by tran_amt desc")
            mRsTemp!acc_code2 = rsTemp!acc_code
            mRsTemp.Update
            mRsTemp.MoveNext
        End If
    Loop
    gCon.CommitTrans
End Sub

Private Sub SaveRecord_fbf960()
    gCon.BeginTrans
    mField_64 = "select * from pthl " & "where addons = " & mField_48!addons & " " & "  and bt = '" & _
        ctl_31c.Text & "' " & "  and tran_type = '" & mRsCheck!tran_type & "' " & "order by bt,id_no"
    Call OpenRecordset(0, "select * from pthl " & "where addons = " & mField_48!addons & " " & _
        "  and bt = '" & ctl_31c.Text & "' " & "  and tran_type = '" & mRsCheck!tran_type & "' " & _
        "order by bt,id_no")
    Do
        If Not rsTemp.EOF Then
            mField_64 = "update eff " & "set acc_code = '" & txt_338.Text & "'" & "    naration = '" & _
                ctl_350.Value & "' " & "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & _
                "' " & "  and acc_code = '" & rsTemp!acc_code & "' " & "  and naration = '" & mField_48!Name & _
                "' "
            gCon.Execute "update eff " & "set acc_code = '" & txt_338.Text & "'" & "    naration = '" & _
                ctl_350.Value & "' " & "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & _
                "' " & "  and acc_code = '" & rsTemp!acc_code & "' " & "  and naration = '" & mField_48!Name & _
                "' "
            rsTemp!addons = mField_4c!addons
            rsTemp!acc_code = txt_338.Text
            rsTemp.Update
            rsTemp.MoveNext
        End If
    Loop
    gCon.CommitTrans
    MsgBox "Process Done", 64, "Over"
End Sub

Private Sub SaveRecord_fc09b0()
    Dim rs_1c As ADODB.Recordset
    mField_64 = "select * from payhist " & "where trim(vchno) = '' or vchno is null "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from payhist " & _
        "where trim(vchno) = '' or vchno is null ", gCon, adOpenDynamic, adLockOptimistic
    If rs_1c.RecordCount <= 0 Then
        MsgBox "No Data For Update", 0
        Do
            mField_64 = "select * from billhist " & "where refno = '" & rs_1c!refno & "' " & "  and bt = '" & _
                rs_1c!bt & "' " & "  and tran_type = '" & rs_1c!tran_type & "'"
            Set rs_1c = New ADODB.Recordset
            rs_1c.Open rs_1c, gCon, adOpenDynamic, adLockOptimistic
            If rs_1c.RecordCount > 0 Then
                rs_1c!VchNo = rs_1c!VchNo
                rs_1c.Update
            End If
            rs_1c.MoveNext
        Loop
    End If
End Sub

Private Sub QueryData_fc15d0()
    mField_64 = "select bt,id_no,sum(tran_qty)As TRNQTY,sum(tran_nos) as TRNNOS " & "from ptl " & _
        "group by bt,id_no"
    Call OpenRecordset(0, "select bt,id_no,sum(tran_qty)As TRNQTY,sum(tran_nos) as TRNNOS " & "from ptl " & _
        "group by bt,id_no")
    Do
        If Not rsTemp.EOF Then
            mField_64 = "update pth set tran_qty = " & rsTemp!trnqty & ", tran_nos = " & rsTemp!trnnos & " " & _
                "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & "'"
            gCon.Execute "update pth set tran_qty = " & rsTemp!trnqty & ", tran_nos = " & rsTemp!trnnos & _
                " " & "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & "'"
            rsTemp.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_fc1d10()
    Dim rs_18 As ADODB.Recordset
    Me = "select * from issuemst " & "where receiptfin = 'N'"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from issuemst " & "where receiptfin = 'N'", gCon, adOpenDynamic, adLockOptimistic
    Me = "update issuemst " & "set receiptfin = 'Y' " & _
        "where issuedocno in (select issuedocno from receiptdet " & _
        "                     where receiptdet.issuedocno = issuemst.issuedocno " & _
        "                       and receiptdet.recfin = 'Y')"
    gCon.Execute "update issuemst " & "set receiptfin = 'Y' " & _
        "where issuedocno in (select issuedocno from receiptdet " & _
        "                     where receiptdet.issuedocno = issuemst.issuedocno " & _
        "                       and receiptdet.recfin = 'Y')"
End Sub

Private Sub SaveRecord_fc1f60()
    mField_64 = "select * from eff " & "where acc_code2 = '*From JV*' " & "order by bt,id_no"
    Call OpenRecordset(mRsTemp, "select * from eff " & "where acc_code2 = '*From JV*' " & "order by bt,id_no")
    gCon.BeginTrans
    Do
        If Not mRsTemp.EOF Then
            mField_64 = "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & "  and id_no = '" & _
                mRsTemp!id_no & "' " & "  and dbcr <> '" & mRsTemp!dbcr & "' " & "order by tran_amt desc"
            Call OpenRecordset(0, "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and id_no = '" & mRsTemp!id_no & "' " & "  and dbcr <> '" & mRsTemp!dbcr & "' " & _
                "order by tran_amt desc")
            If rsTemp.RecordCount = 1 Then
                mRsTemp!acc_code2 = rsTemp!acc_code
                mRsTemp.Update
            End If
            mRsTemp.MoveNext
        End If
    Loop
    gCon.CommitTrans
End Sub

Private Sub PrintReport_fc2970()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_64 = "Select * from accmst " & "order by name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from accmst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_64 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from accbom " & "order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    mField_64 = "select * from AddOns order by name"
    Call OpenRecordsetCon(mField_48, "select * from AddOns order by name", gCon)
    ctl_34c.ReportFileName = "addons"
    Call OpenRecordsetCon(mField_4c, "select * from AddOns order by name", gCon)
    ctl_350.ReportFileName = "addons"
End Sub

Private Sub QueryData_fc2e30()
    Dim rs_2c As ADODB.Recordset
    mField_68 = "Sales"
    mField_64 = "Select * from trantype " & "where bt = '" & ctl_31c.Text & "' " & "order by bt,name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from trantype " & "where bt = '" & ctl_31c.Text & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
End Sub
