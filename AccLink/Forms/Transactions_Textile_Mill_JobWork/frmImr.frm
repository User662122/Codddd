VERSION 5.00
Begin VB.Form frmImr
   Caption         =   "frmImr"
   Begin VB.Label lbl_2fc
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_318
   End
End
Attribute VB_Name = "frmImr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmImr (Forms/Transactions_Textile_Mill_JobWork/frmImr.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 11)
' =============================================================================

Private mField_10c As Variant
Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0092fc60()
    If Not ("" = Trim(mshf_318)) Then
        mRsTemp.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
        mRs.Find "acc_code = '" & mshf_318!acc_code & "'"
    End If
End Sub

Private Sub QueryData_930120()
    Dim rs_20 As ADODB.Recordset
    mField_48 = "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, accmst b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.issuedocno = d.issuedocno " & "  and d.millcode = b.acc_code " & "  and a.itemcode = " & _
        mshf_318.Value & " " & "order by format(a.receiptdocno,'0000000000')"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, accmst b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.issuedocno = d.issuedocno " & "  and d.millcode = b.acc_code " & "  and a.itemcode = " & _
        mshf_318.Value & " " & _
        "order by format(a.receiptdocno,'0000000000')", gCon, adOpenDynamic, adLockOptimistic
    Call OpenRecordset(rs_20, "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & _
        "from receiptmst a, accmst b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.issuedocno = d.issuedocno " & "  and d.millcode = b.acc_code " & "  and a.itemcode = " & _
        mshf_318.Value & " " & "order by format(a.receiptdocno,'0000000000')")
    If rs_20.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub Proc_00932060()
    mField_44.MoveFirst
    mField_44.Find "tran_type = '" & "'"
End Sub

Private Sub Proc_00932760()
    Dim vVar_b4 As Variant
    If 0x1893160 = 0x18931f4 Then
        Do
            If 0x1893150 = vVar_b4 Then
                If "CBOACCHEAD" = UCase(lbl_2fc) Then
                    mRsTemp.MoveFirst
                End If
            End If
        Loop
    End If
    MsgBox "Party Not Found", 64, "Message"
    mRs.Find "acc_code = '" & mshf_318!acc_code & "'"
End Sub

Private Sub PrintReport_933050()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_54 As Variant
    Call Proc_00703b80()
    mField_48 = "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from trantype " & "where bt = 'PU' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_48 = "Select * from accmst " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "order by name")
    mField_48 = "Select * from Item " & "order by name"
    Call OpenRecordset(mRsTemp, "Select * from Item " & "order by name")
    mshf_318.Value = vVar_54
    mshf_318.ReportFileName = "itemcode"
End Sub
