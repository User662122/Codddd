VERSION 5.00
Begin VB.Form frmPurchaseC1
   Caption         =   "frmPurchaseC1"
End
Attribute VB_Name = "frmPurchaseC1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseC1 (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseC1.frm)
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

Private Sub QueryData_15265f0()
    Dim rs_40 As ADODB.Recordset
    If mField_58 <> &H4F557C Then
        mField_64 = "select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty " & _
            "from chh a,chl b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.chno = b.chno " & _
            "  and b.itemcode = c.itemcode " & "  and b.status = 'O' "
        If mRsTemp <> "" Then
            mField_64 = "select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty " & _
                "from chh a,chl b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.chno = b.chno " & _
                "  and b.itemcode = c.itemcode " & "  and b.status = 'O' " & "  and not (" & mRsTemp & ") "
        End If
        mField_64 = "select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty " & _
            "from chh a,chl b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.chno = b.chno " & _
            "  and b.itemcode = c.itemcode " & "  and b.status = 'O' " & "  and not (" & mRsTemp & ") " & _
            "order by a.chno,b.line_no"
        Set rs_40 = New ADODB.Recordset
        rs_40.Open "select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty " & _
            "from chh a,chl b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.chno = b.chno " & _
            "  and b.itemcode = c.itemcode " & "  and b.status = 'O' " & "  and not (" & mRsTemp & ") " & _
            "order by a.chno,b.line_no", gCon, adOpenDynamic, adLockOptimistic
    Else
        mField_64 = "select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty " & _
            "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & _
            "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = b.bt " & _
            "  and a.bt  = 'SO' " & "  and b.itemcode = c.itemcode " & "  and b.tran_nos > b.rec_qty "
        If mRsTemp <> "" Then
            mField_64 = "select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty " & _
                "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & _
                "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = b.bt " & _
                "  and a.bt  = 'SO' " & "  and b.itemcode = c.itemcode " & "  and b.tran_nos > b.rec_qty " & _
                "  and not (" & mRsTemp & ") "
        End If
        mField_64 = "select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty " & _
            "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & _
            "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = b.bt " & _
            "  and a.bt  = 'SO' " & "  and b.itemcode = c.itemcode " & "  and b.tran_nos > b.rec_qty " & _
            "  and not (" & mRsTemp & ") " & "order by a.vchno,b.line_no"
        Set rs_40 = New ADODB.Recordset
        rs_40.Open "select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty " & _
            "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & _
            "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = b.bt " & _
            "  and a.bt  = 'SO' " & "  and b.itemcode = c.itemcode " & "  and b.tran_nos > b.rec_qty " & _
            "  and not (" & mRsTemp & ") " & _
            "order by a.vchno,b.line_no", gCon, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Proc_01528010()
    Dim vVar_24 As Variant
    On Error Resume Next
    Me = vVar_24
End Sub

Private Sub Proc_015283e0()
    If Me = 13 Then
        If Me < 0 Then
            If Me = 27 Then
                mRsAux = ""
            End If
        End If
    End If
End Sub
