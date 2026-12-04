VERSION 5.00
Begin VB.Form frmVoucharJV
   Caption         =   "frmVoucharJV"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_318
   End
End
Attribute VB_Name = "frmVoucharJV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmVoucharJV (Forms/Transactions_Banking_JV_Cash/frmVoucharJV.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 2)
' =============================================================================

Private mField_80 As Variant
Private mField_a0 As Variant
Private mField_dc As Variant
Private mField_f0 As Variant
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_120d620(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    If pArg1 = 3 Then
    Else
        CrystalReport_318.DataFiles(0) = CrystalReport_318
        CrystalReport_318.ReportFileName = App
        CrystalReport_318.Value = gConStr
        CrystalReport_318.UserName = "admin"
        CrystalReport_318.Password = App & gDbPassword
        CrystalReport_318.Value = App & gDbPassword
        CrystalReport_318.Value = gCompAdr2
        CrystalReport_318.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", Trim(gCompAdr3)) & _
            gCompCity & "'"
        CrystalReport_318.SelectionFormula = CrystalReport1.Value
        sVar_28 = 0x5593c8
        Call Proc_007171b0()
        CrystalReport_318.Action = 1
    End If
End Sub

Private Sub PrintReport_120e180()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mRsCheck = "Select * from TranType " & "where bt = 'JV' " & "order by Tran_type"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from TranType " & "where bt = 'JV' " & _
        "order by Tran_type", gCon, adOpenDynamic, adLockOptimistic
    If rs_20.State = 1 Then
        rs_20.Close
    End If
    rs_20.Open "Select * from TranType " & "where bt = 'JV' " & _
        "order by Tran_type", gCon, adOpenDynamic, adLockOptimistic
    ctl_314.ReportFileName = "Tran_type"
End Sub
