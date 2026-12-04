VERSION 5.00
Begin VB.Form frmYspInq
   Caption         =   "frmYspInq"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_308
   End
   Begin Crystal.CrystalReport CrystalReport_30c
   End
End
Attribute VB_Name = "frmYspInq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmYspInq (Forms/Reports_Registers_Stock_Tax/frmYspInq.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_76d3a0()
    Dim vVar_84 As Variant
    On Error GoTo ErrHandler
    Me = "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'), Sum(PTH.NetAmt) AS [Total Of NetAmt] " & _
        "From PTH " & "where PTH.bt = 'SL' or PTH.bt = 'PU' " & _
        "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY') " & "PIVOT PTH.BT "
    Call OpenRecordset("TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'), Sum(PTH.NetAmt) AS [Total Of NetAmt] " & _
        "From PTH " & "where PTH.bt = 'SL' or PTH.bt = 'PU' " & _
        "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY') " & _
        "PIVOT PTH.BT ", "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'), Sum(PTH.NetAmt) AS [Total Of NetAmt] " & _
        "From PTH " & "where PTH.bt = 'SL' or PTH.bt = 'PU' " & _
        "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY') " & "PIVOT PTH.BT ")
    If mRs.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    End If
    CrystalReport1.Value = vVar_84
    Me = "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH " & _
        "where PTH.bt = 'SL' or PTH.bt = 'PU' " & "GROUP BY '999999',' TOTAL ' " & "PIVOT PTH.BT "
    Call OpenRecordset("TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH " & _
        "where PTH.bt = 'SL' or PTH.bt = 'PU' " & "GROUP BY '999999',' TOTAL ' " & _
        "PIVOT PTH.BT ", "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
        "SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH " & _
        "where PTH.bt = 'SL' or PTH.bt = 'PU' " & "GROUP BY '999999',' TOTAL ' " & "PIVOT PTH.BT ")
    CrystalReport_308.Value = vVar_84
    CrystalReport1.Value = vVar_84
    CrystalReport_308.Value = vVar_84
    CrystalReport1.Value = vVar_84
    CrystalReport_308.Value = vVar_84
    If mRs.RecordCount <> 9 Then
    Else
        MsgBox CStr(mRs.RecordCount) & " :- " & "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & _
            "SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH ", 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmYspInq", "QueryData_76d3a0", Err.Number, Err.Description)
End Sub

Private Sub DeleteRecord_770000()
    Dim vVar_30 As Variant
    Dim vVar_d0 As Variant
    mRsTemp = "delete from tmpgraph"
    gCon.Execute "delete from tmpgraph"
    mRsTemp = "select * from tmpgraph"
    Call OpenRecordset(mRsCheck, "select * from tmpgraph")
    mRs.MoveFirst
    Do
        Do
            If -460 <> 0 Then
                mRsCheck.AddNew
                mRsCheck!field_1 = Format("TOTAL" <> Trim(0.Fields(1)), &H4FB094) & mRs.Fields(1)
                mRsCheck!field_2 = mRs.Fields(3)
                mRsCheck!field_3 = mRs.Fields(4)
                mRsCheck.Update
            End If
        Loop
    Loop
    CrystalReport_30c.Value = gConStr
    CrystalReport_30c.UserName = "admin"
    CrystalReport_30c.Password = mRs.Fields(4) & gDbPassword
    CrystalReport_30c.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_30c.ReportFileName = App.Path & "\Reports\salPurComGrapth.rpt"
    CrystalReport_30c.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_30c.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_30c.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_30c.Value = "mChrttitle =  'Monthly Sales/Purchase Report'"
    CrystalReport_30c.WindowState = 2
    CrystalReport_30c.Value = vVar_d0
    CrystalReport_30c.Value = vVar_30
    CrystalReport_30c.Value = vVar_d0
    CrystalReport_30c.Action = 1
End Sub

Private Sub Proc_007714e0()
    Call Proc_00703b80()
End Sub

Private Sub PrintReport_771590()
    Dim vVar_30 As Variant
    CrystalReport_308.Value = vVar_30
    CrystalReport_308.SelectionFormula = CrystalReport_308
End Sub

Private Sub PrintReport_7716f0()
    Dim vVar_30 As Variant
    CrystalReport1.Value = vVar_30
    CrystalReport1.SelectionFormula = CrystalReport1
End Sub
