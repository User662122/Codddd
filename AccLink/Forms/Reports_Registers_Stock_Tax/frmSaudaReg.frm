VERSION 5.00
Begin VB.Form frmSaudaReg
   Caption         =   "frmSaudaReg"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin Crystal.CrystalReport CrystalReport_32c
   End
   Begin Crystal.CrystalReport CrystalReport_334
   End
End
Attribute VB_Name = "frmSaudaReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSaudaReg (Forms/Reports_Registers_Stock_Tax/frmSaudaReg.frm)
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

Private Sub PrintReport_b73e20()
    Dim sVar_24 As String
    Dim vVar_c8 As Variant
    Do
        If VBGlobal <= VBGlobal Then
            mField_42 = gVar_18935b4 & ctl_328.Value & " "
        End If
    Loop
    Do
        If Me <= Me Then
            mField_42 = ctl_324.Value & "'"
        End If
    Loop
    CrystalReport_334.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_334.Value = gConStr
    CrystalReport_334.UserName = "admin"
    CrystalReport_334.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Datewisesaudaregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Agentwisesaudaregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Supplierwisesaudaregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.ReportFileName = App.Path & "\Reports\Itemwisesaudaregister.rpt"
    CrystalReport_334.Value = vVar_c8
    CrystalReport_334.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_334.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_334.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_334.SelectionFormula = "{accmst.acc_code} in '" & gVar_18935b4 & "' " & _
        "  and {agentmst.agentcode} in [" & ctl_324.Value & "'" & "N" & 0x523e38 & _
        " and {sauda.saudadocDate} in date(" & Format(ctl_330.Text, "yyyy,m,d") & ") to date(" & _
        Format(CrystalReport_32c.Text, "yyyy,m,d") & 0x523e90
    CrystalReport_334.Value = "mdispdate = '" & IIf(0, 0x4f2078, "N") & "'"
    CrystalReport_334.Value = "mpagebrk = '" & IIf(0, 0x4f2078, "N") & "'"
    sVar_24 = "'"
    Call Proc_007171b0()
    CrystalReport_334.Action = 1
End Sub

Private Sub QueryData_b75f10()
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Dim vVar_40 As Variant
    Call Proc_00703b80()
    CrystalReport_32c.Text = vVar_40
    mRsCheck = "select * from agentmst order by name"
    Call OpenRecordset(mRs, "select * from agentmst order by name")
    If gVar_18931cc = 0 Then
        mRsCheck = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
    Else
        mRsCheck = vVar_20 & vVar_1c & "  and (acc_type = '02') " & "  and sys_flag <> 'Y' " & "order by name"
    End If
    Call OpenRecordset(mRsAux, vVar_20 & vVar_1c & "  and (acc_type = '02') " & "  and sys_flag <> 'Y' " & _
        "order by name")
End Sub

Private Sub Proc_00b772c0()
    ctl_328.WindowTitle = 0
    ctl_328.Value = 0
    ctl_328.Value = 3200
    ctl_328.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = mRsAux!acc_code
            ctl_328.Value = mRsAux!Name
            ctl_328.Value = ""
            mRsAux.MoveNext
        End If
    Loop
    ctl_324.WindowTitle = 0
    ctl_324.Value = 0
    ctl_324.Value = 3200
    ctl_324.Value = 0
    Do
        If Not mRs.EOF Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRs!agentcode
            ctl_324.Value = mRs!Name
            ctl_324.Value = ""
            mRs.MoveNext
        End If
    Loop
End Sub
