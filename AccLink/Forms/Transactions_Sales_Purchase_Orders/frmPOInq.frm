VERSION 5.00
Begin VB.Form frmPOInq
   Caption         =   "frmPOInq"
   Begin MSComctlLib.ProgressBar prg_304
   End
End
Attribute VB_Name = "frmPOInq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPOInq (Forms/Transactions_Sales_Purchase_Orders/frmPOInq.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_181fa40()
    Dim rs_40 As ADODB.Recordset
    mRsAux = "select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname " & _
        "from pth_po a, ptl_po b, item c, accmst d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.itemcode " & _
        "  and a.acc_code = d.acc_code " & "  and a.bt = '" & mRsCheck & "' " & _
        "  and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "' "
    mRsAux = "select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname " & _
        "from pth_po a, ptl_po b, item c, accmst d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.itemcode " & _
        "  and a.acc_code = d.acc_code " & "  and a.bt = '" & mRsCheck & "' " & _
        "  and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and b.tran_qty <= b.rec_qty "
    mRsAux = "select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname " & _
        "from pth_po a, ptl_po b, item c, accmst d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.itemcode " & _
        "  and a.acc_code = d.acc_code " & "  and a.bt = '" & mRsCheck & "' " & _
        "  and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and b.tran_qty <= b.rec_qty " & "order by b.vchno,b.line_no"
    Set rs_40 = New ADODB.Recordset
    rs_40.Open "select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname " & _
        "from pth_po a, ptl_po b, item c, accmst d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.itemcode " & _
        "  and a.acc_code = d.acc_code " & "  and a.bt = '" & mRsCheck & "' " & _
        "  and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and b.tran_qty <= b.rec_qty " & _
        "order by b.vchno,b.line_no", gCon, adOpenDynamic, adLockOptimistic
    If rs_40.RecordCount <= 0 Then
        MsgBox "No Data For Display", 64, "Message"
    End If
    ctl_31c.WindowTitle = 1
    ctl_31c.Value = 3
    ctl_31c.Value = "Line"
    ctl_31c.Value = "Date"
    ctl_31c.Value = "Item"
    ctl_31c.Value = "Party"
    ctl_31c.Value = "Unit"
    ctl_31c.Value = "Ord.Qty"
    ctl_31c.Value = "Rate"
    ctl_31c.Value = "Value"
    ctl_31c.Value = "Rec.Qty"
    ctl_31c.Value = "Pnd.Qty"
    Do
        If Not rs_40.EOF Then
            ctl_31c.WindowTitle = ctl_31c.WindowTitle
            ctl_31c.Value = rs_40!VchNo
            ctl_31c.Value = rs_40!Line_No
            ctl_31c.Value = Format(rs_40!vchdate, "dd/mm/yy")
            ctl_31c.Value = rs_40!IName
            ctl_31c.Value = rs_40!pname
            ctl_31c.Value = rs_40!UNIT
            ctl_31c.Value = rs_40!tran_qty
            ctl_31c.Value = rs_40!unit_rate
            ctl_31c.Value = rs_40!Value
            ctl_31c.Value = rs_40!Rec_Qty
            ctl_31c.Value = (rs_40!tran_qty - rs_40!Rec_Qty)
            rs_40.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_01821c90()
    Dim sVar_18 As String
    sVar_18 = gDefaultTranType
    If gDefaultTranType = "Quotation" Then
        mRsCheck = "SL"
    Else
        If gDefaultTranType = 0x512028 Then
            mRsCheck = 0x511af4
            mRsTemp = "P.O."
            mField_44 = "D"
        Else
            If gDefaultTranType = 0x51204c Then
                mRsCheck = 0x51214c
                mRsTemp = "S.O."
                mField_44 = "C"
                mField_48 = "D"
            End If
        End If
    End If
End Sub
