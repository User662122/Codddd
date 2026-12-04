VERSION 5.00
Begin VB.Form frmRptStock
   Caption         =   "frmRptStock"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmRptStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRptStock (Forms/Reports_Registers_Stock_Tax/frmRptStock.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_e0 As Variant
Private mSql As String

Private Sub PrintReport_bbc160()
    Dim vVar_28 As Variant
    Dim vVar_58 As Variant
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport1.Value = vVar_58
    CrystalReport1.ReportFileName = App.Path & "\Reports\StockYarn.rpt"
    CrystalReport1.Value = vVar_58
    CrystalReport1.ReportFileName = App.Path & "\Reports\ColorWiseStockYarn.rpt"
    CrystalReport1.Value = vVar_58
    CrystalReport1.ReportFileName = App.Path & "\Reports\LotNoWiseStockYarn.rpt"
    CrystalReport1.Value = vVar_58
    CrystalReport1.ReportFileName = App.Path & "\Reports\ItemWiseStockYarn.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\ItemWiseStockYarn.rpt" & gDbPassword
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_58
    CrystalReport1.Value = vVar_28
    CrystalReport1.Value = vVar_58
    CrystalReport1.Destination = 0
    CrystalReport1.Action = 1
End Sub

Private Sub Proc_00bbcfe0()
    Call Proc_00703b80()
End Sub
