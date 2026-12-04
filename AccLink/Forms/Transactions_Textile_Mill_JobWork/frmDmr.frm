VERSION 5.00
Begin VB.Form frmDmr
   Caption         =   "frmDmr"
   Begin VB.Label lbl_2fc
   End
End
Attribute VB_Name = "frmDmr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmDmr (Forms/Transactions_Textile_Mill_JobWork/frmDmr.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 9)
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
Private mSql As String

Private Sub QueryData_92cb00()
    mRsCheck = "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,c.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, item b, accmst c, issuemst d " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(Date, "yyyymmdd") & "' " & "  and a.issuedocno = d.issuedocno " & _
        "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & _
        "order by format(a.receiptdocno,'0000000000')"
    Call OpenRecordset(mRs, "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,c.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, item b, accmst c, issuemst d " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(Date, "yyyymmdd") & "' " & "  and a.issuedocno = d.issuedocno " & _
        "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & _
        "order by format(a.receiptdocno,'0000000000')")
    If Not (mRs.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    End If
End Sub

Private Sub Proc_0092ea30()
    mRsAux.MoveFirst
    mRsAux.Find "tran_type = '" & "'"
End Sub

Private Sub QueryData_92f5f0()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mRsCheck = "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from trantype " & "where bt = 'PU' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
End Sub
