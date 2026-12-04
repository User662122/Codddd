VERSION 5.00
Begin VB.Form frmPndSaudaReg
   Caption         =   "frmPndSaudaReg"
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_324
   End
   Begin Crystal.CrystalReport CrystalReport_334
   End
End
Attribute VB_Name = "frmPndSaudaReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPndSaudaReg (Forms/Reports_Registers_Stock_Tax/frmPndSaudaReg.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_42 As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_b0e1a0()
    Dim sVar_24 As String
    Dim vVar_c8 As Variant
    Do
        If VBGlobal <= VBGlobal Then
            mField_42 = gVar_18935b4 & ctl_330.Value & " "
        End If
    Loop
    Do
        If Me <= Me Then
            mField_42 = ctl_32c.Value & "'"
        End If
    Loop
    CrystalReport_334.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_334.Value = gConStr
    CrystalReport_334.UserName = "admin"
    CrystalReport_334.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Datewisesaudapendingregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Agentwisesaudapendingregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Supplierwisesaudapendingregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Itemwisesaudapendingregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_334.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_334.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_334.SelectionFormula = "{accmst.acc_code} in '" & gVar_18935b4 & "' " & _
        "  and {agentmst.agentcode} in [" & ctl_32c.Value & "'" & "N" & &H523E38 & _
        " and {sauda.saudadocDate} in date(" & Format(ctl_328.Text, "yyyy,m,d") & ") to date(" & _
        Format(CrystalReport_324.Text, "yyyy,m,d") & &H523E90 & "and {Sauda.NoOfLot}-{Sauda.PurLot} > 0"
    CrystalReport_334.Value = "mdispdate = '" & IIf(0, &H4F2078, "N") & "'"
    CrystalReport_334.Value = "mpagebrk = '" & IIf(0, &H4F2078, "N") & "'"
    sVar_24 = &H50F640
    Call Proc_007171b0()
    CrystalReport_334.Action = 1
End Sub

Private Sub QueryData_b102c0()
    Dim vVar_40 As Variant
    Call Proc_00703b80()
    CrystalReport_324.Text = vVar_40
    mRsCheck = "select * from agentmst order by name"
    Call OpenRecordset(mRs, "select * from agentmst order by name")
    mRsCheck = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsAux, "Select * from accmst " & _
        "where acc_code not in (select parent_code from accbom) " & _
        "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
End Sub

Private Sub Proc_00b115c0()
    ctl_330.WindowTitle = 0
    ctl_330.Value = 0
    ctl_330.Value = 3200
    ctl_330.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_330.WindowTitle = ctl_330.WindowTitle
            ctl_330.Value = mRsAux!acc_code
            ctl_330.Value = mRsAux!Name
            ctl_330.Value = ""
            mRsAux.MoveNext
        End If
    Loop
    ctl_32c.WindowTitle = 0
    ctl_32c.Value = 0
    ctl_32c.Value = 3200
    ctl_32c.Value = 0
    Do
        If Not mRs.EOF Then
            ctl_32c.WindowTitle = ctl_32c.WindowTitle
            ctl_32c.Value = mRs!agentcode
            ctl_32c.Value = mRs!Name
            ctl_32c.Value = ""
            mRs.MoveNext
        End If
    Loop
End Sub
