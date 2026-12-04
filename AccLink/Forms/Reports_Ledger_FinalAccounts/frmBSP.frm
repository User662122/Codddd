VERSION 5.00
Begin VB.Form frmBSP
   Caption         =   "frmBSP"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_314
   End
End
Attribute VB_Name = "frmBSP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBSP (Forms/Reports_Ledger_FinalAccounts/frmBSP.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_ef15e0(ByRef pArg1 As Variant)
    Dim sVar_24 As String
    If pArg1 = 3 Then
    Else
        CrystalReport_314.DataFiles(0) = CrystalReport_314
        CrystalReport_314.ReportFileName = App.Path
        CrystalReport_314.Value = gConStr
        CrystalReport_314.UserName = "admin"
        CrystalReport_314.Password = App.Path & gDbPassword
        CrystalReport_314.SelectionFormula = CrystalReport1.Value
        sVar_24 = 0x541fcc
        Call Proc_007171b0()
        CrystalReport_314.Action = 1
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_ef1f90()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_34 As Variant
    Call Proc_00703b80()
    mField_48 = "select acc_code,name from accmst"
    Call OpenRecordset(mRsAux, "select acc_code,name from accmst")
    mField_48 = "select * from addr"
    Call OpenRecordset(mRsCheck, "select * from addr")
    mField_48 = "Select distinct refno from inf " & "where bt = 'RE' and refno is not null " & "order by refno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select distinct refno from inf " & "where bt = 'RE' and refno is not null " & _
        "order by refno", gCon, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_34
End Sub

Private Sub QueryData_ef22d0()
    Dim sVar_24 As String
    Dim vVar_104 As Variant
    Dim vVar_144 As Variant
    Dim vVar_c4 As Variant
    mField_48 = "select * from inf " & "where bt = 'RE' " & "  and refno between '" & ctl_30c.Value & _
        "' and '" & CrystalReport1.Value & "' " & "order by refno"
    Call OpenRecordset(mRs, "select * from inf " & "where bt = 'RE' " & "  and refno between '" & _
        ctl_30c.Value & "' and '" & CrystalReport1.Value & "' " & "order by refno")
    MsgBox "No Data For Listing", 0
    sVar_24 = 0x541fcc
    Call GetPrintSetup()
    mField_4c = 0x541fcc
    Do
        Do
            If "No Data For Listing" = "No Data For Listing" Then
                mField_48 = "select * from eff " & "where bt = '" & "No Data For Listing" & "' " & _
                    "  and id_no = '" & vVar_c4 & "' " & "  and acc_code <> '" & vVar_104 & "'"
                Call OpenRecordset(mRsTemp, "select * from eff " & "where bt = '" & "No Data For Listing" & _
                    "' " & "  and id_no = '" & vVar_c4 & "' " & "  and acc_code <> '" & vVar_104 & "'")
                Do
                    mField_48 = "select * from effline " & "where bt = '" & "JV" & "' " & "  and id_no = '" & _
                        vVar_c4 & "' " & "  and acc_code = '" & vVar_104 & "' " & "  and line_no = " & _
                        vVar_144
                    Call OpenRecordset(mField_44, "select * from effline " & "where bt = '" & "JV" & "' " & _
                        "  and id_no = '" & vVar_c4 & "' " & "  and acc_code = '" & vVar_104 & "' " & _
                        "  and line_no = " & vVar_144)
                Loop
                sVar_24 = "########0.00"
                Call Proc_00705fd0()
            End If
            mRsTemp.MoveNext
        Loop
    Loop
    sVar_24 = "########0.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_00ef4340()
    mField_60 = gCompAdr1
    mField_60 = gCompAdr2
    mField_60 = gCompAdr3
    If mRsCheck.RecordCount > 0 Then
        mRsCheck.MoveFirst
    End If
End Sub

Private Sub Proc_00ef5280()
    Dim vVar_64 As Variant
    Call Proc_00711b20()
    mSql = vVar_64 & "-" & " ONLY"
End Sub
