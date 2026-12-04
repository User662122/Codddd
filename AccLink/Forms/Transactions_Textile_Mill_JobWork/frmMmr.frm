VERSION 5.00
Begin VB.Form frmMmr
   Caption         =   "frmMmr"
   Begin VB.Label lbl_2fc
   End
End
Attribute VB_Name = "frmMmr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMmr (Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 11)
' =============================================================================

Private mField_10c As Variant
Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00933860()
    If Not ("" = Trim(ctl_318)) Then
        mRs.MoveFirst
        mRs.Find "name = '" & ctl_318.Value & "'"
        If mRs.EOF = -1 Then
            MsgBox "Party Not Found", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_933b50()
    mRsTemp = "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, item b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = '" & _
        ctl_318.Value & "' " & "order by format(a.receiptdocno,'0000000000')"
    Call OpenRecordset(mRsAux, "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, item b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = '" & _
        ctl_318.Value & "' " & "order by format(a.receiptdocno,'0000000000')")
    If Not (mRsAux.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub Proc_00935970()
    mRsCheck.MoveFirst
    mRsCheck.Find "tran_type = '" & "'"
End Sub

Private Sub PrintReport_936530()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mRsTemp = "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from trantype " & "where bt = 'PU' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mRsTemp = "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & _
        "order by name")
    ctl_318.ReportFileName = "acc_code"
End Sub
