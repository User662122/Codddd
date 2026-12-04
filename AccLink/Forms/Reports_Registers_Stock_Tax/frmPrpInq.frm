VERSION 5.00
Begin VB.Form frmPrpInq
   Caption         =   "frmPrpInq"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin VB.Label lbl_300
   End
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_op_dbcr
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmPrpInq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPrpInq (Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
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

Private Sub Proc_0080dbf0()
    If Not ("" = Trim(CrystalReport1)) Then
        mRsAux.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
    End If
End Sub

Private Sub QueryData_80e3d0()
    If Not ("" = Trim(CrystalReport1.Value)) Then
        mField_4c = "select vchdate,vchno,naration,tran_amt,tran_type " & "from eff " & "where acc_code = '" & _
            CrystalReport1.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_324.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf("RE", "RE", "PA") & "' " & _
            "order by vchdate,vchno"
        Call OpenRecordset(mRsCheck, "select vchdate,vchno,naration,tran_amt,tran_type " & "from eff " & _
            "where acc_code = '" & CrystalReport1.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & _
            Format(ctl_324.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf("RE", "RE", "PA") & "' " & _
            "order by vchdate,vchno")
        If Not (mRsCheck.RecordCount) Then
            MsgBox "No Data For Inquiry", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub PrintReport_80f920()
    Dim vVar_48 As Variant
    Dim vVar_e8 As Variant
    mField_4c = "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & _
        "  and tran_type = '" & "'"
    Call OpenRecordset(mField_48, "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & _
        "  and tran_type = '" & "'")
    mRsAux.Find "name = '" & CrystalReport1.Value & "'"
    If mRsAux.EOF = -1 Then
        MsgBox "Party Not Found", 64, "Message"
    End If
    CrystalReport1.Value = vVar_e8
    CrystalReport1.ReportFileName = "acc_code"
    CrystalReport1.Value = vVar_48
    txt_op_dbcr.Text = Format(mRsAux!op_bal, "#####0.000") & " " & mRsAux!op_dbcr
End Sub

Private Sub PrintReport_8111f0()
    Dim vVar_58 As Variant
    Call Proc_00703b80()
    mField_4c = "Select * from accmst " & "where acc_type = '02' or acc_type  = '01' " & _
        "   or acc_type = '51' or acc_type = '52' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where acc_type = '02' or acc_type  = '01' " & _
        "   or acc_type = '51' or acc_type = '52' " & "order by name")
    CrystalReport1.Value = vVar_58
    CrystalReport1.ReportFileName = "acc_code"
    mField_4c = "select * from item order by name"
    Call OpenRecordset(mRs, "select * from item order by name")
End Sub

Private Sub QueryData_811530()
    mField_4c = "select sum(adj_amt) " & "from payhist " & "where our_vchno = '" & "' " & "  and bt = '" & _
        IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' "
    Call OpenRecordset(mField_44, "select sum(adj_amt) " & "from payhist " & "where our_vchno = '" & "' " & _
        "  and bt = '" & IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' ")
    txt_314.Text = CStr(Val(mField_44.Fields(0)))
    mField_4c = "select refno,refdate,vchno,vchdate,bill_amt,adj_amt,tran_type " & "from payhist " & _
        "where our_vchno = '" & CStr(Val(mField_44.Fields(0))) & "' " & "  and bt = '" & _
        IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' " & "order by refno"
    Call OpenRecordset(mField_44, "select refno,refdate,vchno,vchdate,bill_amt,adj_amt,tran_type " & _
        "from payhist " & "where our_vchno = '" & CStr(Val(mField_44.Fields(0))) & "' " & "  and bt = '" & _
        IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' " & "order by refno")
End Sub
