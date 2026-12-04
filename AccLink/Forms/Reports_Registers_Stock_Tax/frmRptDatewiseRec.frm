VERSION 5.00
Begin VB.Form frmRptDatewiseRec
   Caption         =   "frmRptDatewiseRec"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmRptDatewiseRec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRptDatewiseRec (Forms/Reports_Registers_Stock_Tax/frmRptDatewiseRec.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mSql As String

Private Sub PrintReport_bae840()
    Dim vVar_2c As Variant
    Dim vVar_78 As Variant
    Dim vVar_cc As Variant
    Dim vVar_dc As Variant
    If 0 < vVar_78 Then
        MsgBox "Invalid date range specified", 64, "Report Message"
    Else
        CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport1.ReportFileName = App.Path & "\Reports\DatewiseRec.rpt"
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App.Path & "\Reports\DatewiseRec.rpt" & gDbPassword
        CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
        CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
        CrystalReport1.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
        CrystalReport1.Value = vVar_cc
        CrystalReport1.SelectionFormula = "{RecMst.RecDocDate} in date(" & Format(ctl_314, "yyyy,m,d") & _
            ") to date (" & Format(ctl_310, "yyyy,m,d") & ")"
        CrystalReport1.WindowState = 2
        CrystalReport1.Value = vVar_dc
        CrystalReport1.Value = vVar_2c
        CrystalReport1.Value = vVar_dc
        CrystalReport1.Destination = 0
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub Proc_00baf8f0()
    Call Proc_00703b80()
End Sub
