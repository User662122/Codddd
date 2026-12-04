VERSION 5.00
Begin VB.Form frmPpi
   Caption         =   "frmPpi"
   Begin VB.Label lbl_2fc
   End
   Begin VB.TextBox txt_op_dbcr
   End
End
Attribute VB_Name = "frmPpi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPpi (Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 9)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00806e40()
    If Not ("" = Trim(ctl_32c)) Then
        mRsAux.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
    End If
End Sub

Private Sub QueryData_807620()
    mField_4c = "select vchdate,vchno,refno,goodamt,addamt,lessamt,netamt,tran_type " & "from pth " & _
        "where acc_code = '" & ctl_32c.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_328.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchdate"
    Call OpenRecordset(mRsCheck, "select vchdate,vchno,refno,goodamt,addamt,lessamt,netamt,tran_type " & _
        "from pth " & "where acc_code = '" & ctl_32c.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
        Format(ctl_328.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchdate")
    If Not (mRsCheck.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub PrintReport_809500()
    mField_4c = "select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & "'"
    Call OpenRecordset(mField_48, "select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & "'")
    mRsAux.Requery
    mRsAux.MoveFirst
    mRsAux.Find "name = '" & ctl_32c.Value & "'"
    If mRsAux.EOF = -1 Then
        MsgBox "Party Not Found", 64, "Message"
    End If
    ctl_32c.ReportFileName = "acc_code"
    txt_op_dbcr.Text = Format(mRsAux!op_bal, "#####0.000") & " " & mRsAux!op_dbcr
End Sub

Private Sub PrintReport_80af50()
    Call Proc_00703b80()
    mField_4c = "Select * from accmst " & "where acc_type in ('" & IIf(0, "02','52", "01','51") & " " & _
        "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where acc_type in ('" & _
        IIf(0, "02','52", "01','51") & " " & "order by name")
    ctl_32c.ReportFileName = "acc_code"
    mField_4c = "select * from item order by name"
    Call OpenRecordset(mRs, "select * from item order by name")
End Sub

Private Sub QueryData_80b420()
    mField_4c = "select a.type,b.name,a.per,a.amount " & "from pthl a, addons b " & _
        "where a.addons = b.addons " & "  and a.vchno = '" & "' " & "  and a.tran_type = '" & "' " & _
        "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name"
    Call OpenRecordset(mRsTemp, "select a.type,b.name,a.per,a.amount " & "from pthl a, addons b " & _
        "where a.addons = b.addons " & "  and a.vchno = '" & "' " & "  and a.tran_type = '" & "' " & _
        "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name")
    mField_4c = "select b.name,a.unit,a.tran_qty,a.unit_rate,a.value " & "from ptl a, item b " & _
        "where a.itemcode = b.itemcode " & "  and a.vchno = '" & "' " & "  and a.tran_type = '" & "' " & _
        "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name"
    Call OpenRecordset(mField_44, "select b.name,a.unit,a.tran_qty,a.unit_rate,a.value " & _
        "from ptl a, item b " & "where a.itemcode = b.itemcode " & "  and a.vchno = '" & "' " & _
        "  and a.tran_type = '" & "' " & "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name")
End Sub
