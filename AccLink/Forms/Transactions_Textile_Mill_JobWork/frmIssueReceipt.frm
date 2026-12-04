VERSION 5.00
Begin VB.Form frmIssueReceipt
   Caption         =   "frmIssueReceipt"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_318
   End
End
Attribute VB_Name = "frmIssueReceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmIssueReceipt (Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4a As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_8ed330(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_50 As Variant
    Dim vVar_e4 As Variant
    Dim vVar_f4 As Variant
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete from ldr1"
        CrystalReport_318.DataFiles(0) = CrystalReport_318
        CrystalReport_318.ReportFileName = App.Path
        CrystalReport_318.Value = gConStr
        CrystalReport_318.UserName = "admin"
        CrystalReport_318.Password = App.Path & gDbPassword
        CrystalReport_318.Value = vVar_50
        CrystalReport_318.Value = gCompAdr2
        CrystalReport_318.Value = gCompCity
        mRsCheck = mSql
        CrystalReport_318.Value = vVar_e4
        mRsCheck = "' "
        CrystalReport_318.Value = vVar_f4
        CrystalReport_318.SelectionFormula = "{issueMst.IssuedocDate} in date(" & _
            Format(ctl_314.Text, "yyyy,mm,dd") & ") to date(" & Format(CrystalReport1.Text, "yyyy,mm,dd") & _
            ") " & "' "
        sVar_28 = &H50C468
        Call Proc_007171b0()
        CrystalReport_318.Action = 1
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_8ee670()
    Dim vVar_54 As Variant
    Call Proc_00703b80()
    mRsCheck = "select * from control"
    Call OpenRecordset(mRsAux, "select * from control")
    mSql = ""
    mField_54 = ""
    mRsAux.MoveFirst
    mField_54 = Trim(0!Series)
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'RECTRNTYPE'"
    If Not mRsAux.EOF Then
        mSql = Trim(mRsAux!Series)
    End If
    CrystalReport1.Text = vVar_54
End Sub

Private Sub QueryData_8eeb90()
    Dim sVar_30 As String
    Dim vVar_1f8 As Variant
    Dim vVar_30 As Variant
    Dim vVar_34 As Variant
    mRsCheck = "select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr " & _
        "from issuemst a, item b, accmst c,receiptdet d, receiptmst e " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
        "  and d.receiptdocno = e.receiptdocno " & "  and d.tran_type = e.tran_type "
    If CrystalReport1 <> 0 Then
        mRsCheck = "select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr " & _
            "from issuemst a, item b, accmst c,receiptdet d, receiptmst e " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & _
            "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
            "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
            "  and d.receiptdocno = e.receiptdocno " & "  and d.tran_type = e.tran_type " & _
            " and a.Tran_Type = '01' " & "  and d.tran_type = '" & mSql & "' "
    Else
        mRsCheck = "select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr " & _
            "from issuemst a, item b, accmst c,receiptdet d, receiptmst e " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & _
            "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
            "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
            "  and d.receiptdocno = e.receiptdocno " & "  and d.tran_type = e.tran_type " & _
            " and a.Tran_Type = '01' " & "  and d.tran_type = '" & mSql & "' " & " and a.Tran_Type = '02' " & _
            "  and d.tran_type = '" & mField_54 & "' "
    End If
    mRsCheck = "select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr " & _
        "from issuemst a, item b, accmst c,receiptdet d, receiptmst e " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
        "  and d.receiptdocno = e.receiptdocno " & "  and d.tran_type = e.tran_type " & _
        " and a.Tran_Type = '01' " & "  and d.tran_type = '" & mSql & "' " & " and a.Tran_Type = '02' " & _
        "  and d.tran_type = '" & mField_54 & "' " & "order by a.issuedocno,d.receiptdocno"
    Call OpenRecordset(mRs, 0)
    sVar_30 = &H50C468
    Call GetPrintSetup()
    mRsTemp = &H50C468
    Do
        Do
            mField_44 = Format(mRs!issuedocno, "######0")
            Call Proc_00705520()
            mField_44 = vVar_30
            Call Proc_00705520()
            mField_44 = vVar_30
            Call Proc_00705520()
            mField_44 = Format(mRs!ChlnDate, "dd/mm/yy")
            Call Proc_00705520()
            mField_44 = vVar_1f8
            Call Proc_00705520()
            mField_44 = mRs!millname
            Call Proc_00705520()
            mField_44 = vVar_30
            sVar_30 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1f8
            sVar_30 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1f8
            Do
                If mRs!issuedocno = mRs!issuedocno Then
                    Call Proc_00705520()
                    mField_44 = Format(mRs!ReceiptDocno, "######0")
                    Call Proc_00705520()
                    mField_44 = vVar_30
                    sVar_30 = "####0"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_44 = vVar_1f8
                    sVar_30 = "#######0.000"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_44 = vVar_1f8
                    mField_44 = ""
                    mRs.MoveNext
                End If
            Loop
            If mField_44 > 1 Then
                mField_44 = ""
                sVar_30 = "** TOTAL ***"
                Call Proc_00705520()
                mField_44 = vVar_1f8
                sVar_30 = "####0"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_44 = vVar_1f8
                sVar_30 = "#######0.000"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_44 = vVar_34
            End If
            mField_4a = Me
        Loop
    Loop
End Sub

Private Sub Proc_008f0b40()
    Dim vVar_114 As Variant
    mField_4a = gCompAdr1 & "'" & gCompAdr2
    mField_44 = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    mField_44 = vVar_114
    mField_44 = "Mill Issue Vs Receive Register From " & Format(ctl_314.Text, "dd/mm/yyyy") & " To " & _
        Format(CrystalReport1.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mField_44 = mField_44
End Sub
