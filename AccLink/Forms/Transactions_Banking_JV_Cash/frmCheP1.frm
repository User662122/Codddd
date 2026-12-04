VERSION 5.00
Begin VB.Form frmCheP1
   Caption         =   "frmCheP1"
End
Attribute VB_Name = "frmCheP1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCheP1 (Forms/Transactions_Banking_JV_Cash/frmCheP1.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 3)
' =============================================================================

Private mField_48 As Variant
Private mField_58 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_1821fd0()
    Dim rs_48 As ADODB.Recordset
    mField_64 = "select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty " & _
        "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.vchno = b.vchno " & _
        "  and a.tran_type = b.tran_type " & "  and a.bt = '" & mField_58 & "' " & "  and a.bt = b.bt " & _
        "  and b.itemcode = c.itemcode " & "  and b.rec_qty < b.tran_qty "
    If mRsTemp <> "" Then
        mField_64 = "select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty " & _
            "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & _
            "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = '" & mField_58 & _
            "' " & "  and a.bt = b.bt " & "  and b.itemcode = c.itemcode " & "  and b.rec_qty < b.tran_qty " & _
            "  and not (" & mRsTemp & ") "
    End If
    mField_64 = "select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty " & _
        "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.vchno = b.vchno " & _
        "  and a.tran_type = b.tran_type " & "  and a.bt = '" & mField_58 & "' " & "  and a.bt = b.bt " & _
        "  and b.itemcode = c.itemcode " & "  and b.rec_qty < b.tran_qty " & "  and not (" & mRsTemp & ") " & _
        "order by a.vchno,b.line_no"
    Set rs_48 = New ADODB.Recordset
    rs_48.Open "select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty " & _
        "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.vchno = b.vchno " & _
        "  and a.tran_type = b.tran_type " & "  and a.bt = '" & mField_58 & "' " & "  and a.bt = b.bt " & _
        "  and b.itemcode = c.itemcode " & "  and b.rec_qty < b.tran_qty " & "  and not (" & mRsTemp & ") " & _
        "order by a.vchno,b.line_no", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub Proc_01823000()
    Dim vVar_24 As Variant
    On Error Resume Next
    Me = vVar_24
End Sub

Private Sub Proc_018233d0()
    If Me = 13 Then
        If Me < 0 Then
            If Me = 27 Then
                mRsAux = ""
            End If
        End If
    End If
End Sub
