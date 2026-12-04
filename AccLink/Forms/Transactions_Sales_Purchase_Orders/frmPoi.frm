VERSION 5.00
Begin VB.Form frmPoi
   Caption         =   "frmPoi"
   Begin VB.Label lbl_2fc
   End
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin VB.Label lbl_304
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin VB.TextBox txt_op_dbcr
   End
End
Attribute VB_Name = "frmPoi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPoi (Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_10c As Variant
Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00925350()
    If Not ("" = Trim(ctl_330)) Then
        mRs.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
    End If
End Sub

Private Sub QueryData_925b30()
    mField_44 = "select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD " & _
        "from billhist " & "where acc_code = '" & ctl_330.Value & "' " & _
        "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and bt = '" & _
        IIf("SL", "SL", "PU") & "' "
    mField_44 = "select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD " & _
        "from billhist " & "where acc_code = '" & ctl_330.Value & "' " & _
        "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and bt = '" & _
        IIf("SL", "SL", "PU") & "' " & "  and tran_amt - adj_amt > 0 "
    mField_44 = "select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD " & _
        "from billhist " & "where acc_code = '" & ctl_330.Value & "' " & _
        "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and bt = '" & _
        IIf("SL", "SL", "PU") & "' " & "  and tran_amt - adj_amt > 0 " & "order by vchdate,vchno"
    Call OpenRecordset(mRsAux, "select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD " & _
        "from billhist " & "where acc_code = '" & ctl_330.Value & "' " & _
        "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and bt = '" & _
        IIf("SL", "SL", "PU") & "' " & "  and tran_amt - adj_amt > 0 " & "order by vchdate,vchno")
    If mRsAux.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub PrintReport_927990()
    mField_44 = "select * from trantype " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & _
        "  and tran_type = '" & "'"
    Call OpenRecordset(mRsTemp, "select * from trantype " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & _
        "  and tran_type = '" & "'")
    mRs.Requery
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_330.Value & "'"
    If mRs.EOF = -1 Then
        MsgBox "Party Not Found", 64, "Message"
    End If
    ctl_330.ReportFileName = "acc_code"
    txt_op_dbcr.Text = Format(mRs!op_bal, "#####0.000") & " " & mRs!op_dbcr
End Sub

Private Sub PrintReport_9291c0()
    mField_44 = "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & _
        "  and tran_type = '" & "'"
    Call OpenRecordset(mRsTemp, "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & _
        "  and tran_type = '" & "'")
    mRs.Requery
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_330.Value & "'"
    If mRs.EOF = -1 Then
        MsgBox "Party Not Found", 64, "Message"
    End If
    ctl_330.ReportFileName = "acc_code"
    txt_op_dbcr.Text = Format(mRs!op_bal, "#####0.000") & " " & mRs!op_dbcr
End Sub

Private Sub PrintReport_92ae70()
    Call Proc_00703b80()
    mField_44 = "Select * from accmst " & "where (acc_type = '02' or acc_type  = '01' " & _
        "       or acc_type = '52' or acc_type  = '51') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where (acc_type = '02' or acc_type  = '01' " & _
        "       or acc_type = '52' or acc_type  = '51') " & "order by name")
    ctl_330.ReportFileName = "acc_code"
End Sub

Private Sub QueryData_92b1e0()
    mField_44 = "select Our_vchno,Our_vchdate,Total_amt,adj_amt,Our_tran_type " & "from payhist " & _
        "where vchno = '" & "' " & "  and bt2 = '" & IIf("SL", "SL", "PU") & "' " & "  and tran_type = '" & _
        "' " & "order by our_vchno"
    Call OpenRecordset(mRsCheck, "select Our_vchno,Our_vchdate,Total_amt,adj_amt,Our_tran_type " & _
        "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & IIf("SL", "SL", "PU") & "' " & _
        "  and tran_type = '" & "' " & "order by our_vchno")
End Sub
