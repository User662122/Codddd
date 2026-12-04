VERSION 5.00
Begin VB.Form frmTpi
   Caption         =   "frmTpi"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_304
   End
End
Attribute VB_Name = "frmTpi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTpi (Forms/Transactions_Textile_Mill_JobWork/frmTpi.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub QueryData_a2deb0()
    Dim vVar_dc As Variant
    mRsCheck = "TRANSFORM sum(PTHL.Amount) AS [The Value] " & _
        "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & _
        "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & _
        "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & _
        "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns " & _
        "PIVOT PTHL.Per "
    Call OpenRecordset(mRs, "TRANSFORM sum(PTHL.Amount) AS [The Value] " & _
        "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & _
        "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & _
        "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & _
        "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns " & _
        "PIVOT PTHL.Per ")
    If mRs.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
        CrystalReport1.Value = vVar_dc
        mRsCheck = "TRANSFORM sum(PTHL.Amount) AS [The Value] " & _
            "SELECT '999999',' TOTAL ',PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & _
            "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & _
            "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & _
            "GROUP BY '999999',' TOTAL ',PTHL.AddOns " & "PIVOT PTHL.Per "
        Call OpenRecordset(mRsAux, "TRANSFORM sum(PTHL.Amount) AS [The Value] " & _
            "SELECT '999999',' TOTAL ',PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & _
            "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & _
            "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & _
            "GROUP BY '999999',' TOTAL ',PTHL.AddOns " & "PIVOT PTHL.Per ")
        CrystalReport_304.Value = vVar_dc
        CrystalReport1.Value = vVar_dc
        CrystalReport_304.Value = vVar_dc
    End If
End Sub

Private Sub Proc_00a2f5c0()
    Call Proc_00703b80()
End Sub

Private Sub PrintReport_a2f6c0()
    Dim vVar_30 As Variant
    CrystalReport_304.Value = vVar_30
    CrystalReport_304.SelectionFormula = CrystalReport_304
End Sub

Private Sub PrintReport_a2f820()
    Dim vVar_30 As Variant
    CrystalReport1.Value = vVar_30
    CrystalReport1.SelectionFormula = CrystalReport1
End Sub
