VERSION 5.00
Begin VB.Form frmLdrPrnSumTree
   Caption         =   "frmLdrPrnSumTree"
   Begin MSComctlLib.ProgressBar prg_30c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin Crystal.CrystalReport CrystalReport_330
   End
   Begin VB.CheckBox chk_338
   End
   Begin Crystal.CrystalReport CrystalReport_33c
   End
End
Attribute VB_Name = "frmLdrPrnSumTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLdrPrnSumTree (Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 9)
' =============================================================================

Private mField_100 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_94 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_c7c1e0(ByRef pArg1 As Variant)
    Dim sSqlQuery As String
    Dim sVar_2c As String
    Dim vVar_e8 As Variant
    Do
        mRsCheck.AddNew
    Loop
    Do
        mRsCheck.AddNew
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    If pArg1 = 2 Then
    Else
        CrystalReport_33c.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport_33c.ReportFileName = "\Reports\LDRSUM_MonCross.rpt"
        CrystalReport_33c.Value = gConStr
        CrystalReport_33c.UserName = "admin"
        CrystalReport_33c.Password = "\Reports\LDRSUM_MonCross.rpt" & gDbPassword
        CrystalReport_33c.Value = vVar_e8
        CrystalReport_33c.SelectionFormula = "{EffLgrSumView.YYYYMM} >= '" & Format(ctl_334.Text, "yyyymm") & _
            "' and " & "{EffLgrSumView.YYYYMM} <= '" & Format(CrystalReport_330.Text, "yyyymm") & "'"
        CrystalReport_33c.Value = "CompName =  '" & gCompName & "'"
        CrystalReport_33c.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
        CrystalReport_33c.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & _
            gCompCity & "'"
        CrystalReport_33c.Value = "mbaldisp = " & CStr(0)
        CrystalReport_33c.Value = "macpagebrk = " & CStr(0)
        CrystalReport_33c.Value = "mrundate = " & CStr(0)
        CrystalReport_33c.Value = "mwithop = " & CStr(0)
        sVar_2c = &H4FB0A0
        Call Proc_007171b0()
        CrystalReport_33c.Action = 1
    End If
    sSqlQuery = "delete from ldr1"
End Sub

Private Sub AddRecord_c7e8a0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim vVar_54 As Variant
    Dim vVar_5c As Variant
    Call Proc_00703b80()
    mField_74 = 65535
    mField_5c = "select * from Control " & "where prog_name = 'LDRPRN'"
    Call OpenRecordset(mField_48, "select * from Control " & "where prog_name = 'LDRPRN'")
    If mField_48.RecordCount <= 0 Then
        mField_48.AddNew
        mField_48!prog_name = "LDRPRN"
        mField_48!no_1 = 1
        mField_48.Update
    Else
        mField_48!no_1 = vVar_5c
        mField_48.Update
        If 1 = mField_48!no_1 Then
            mField_6c = 65535
        Else
            mField_48!no_1 = 1
            mField_48.Update
        End If
    End If
    mField_5c = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsCheck, "select * from ldr1 order by acc_code")
    mField_5c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_5c = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    CrystalReport_330.Text = vVar_54
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
End Sub

Private Sub SaveRecord_c7f1e0(ByRef pArg1 As Variant)
    If mField_6c = 0 Then
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub
