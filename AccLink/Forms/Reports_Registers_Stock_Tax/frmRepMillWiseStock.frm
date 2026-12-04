VERSION 5.00
Begin VB.Form frmRepMillWiseStock
   Caption         =   "frmRepMillWiseStock"
   Begin MSFlexGridLib.MSFlexGrid msf_30c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmRepMillWiseStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRepMillWiseStock (Forms/Reports_Registers_Stock_Tax/frmRepMillWiseStock.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_138 As Variant
Private mField_150 As Variant
Private mField_1ec As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_d8 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_bb1250()
    Dim vVar_40 As Variant
    Dim vVar_70 As Variant
    mRsAux = "{AccMst.Name} "
    mRsCheck = 65535
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\MillwiseStockInShop.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\MillwiseStockInShop.rpt" & gDbPassword
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport1.SelectionFormula = "{AccMst.Name} " & " = '" & "' " & " or " & "{AccMst.Name} " & " = '" & _
        "{AccMst.Name} " & " = '" & "' "
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_70
    CrystalReport1.Value = vVar_40
    CrystalReport1.Value = vVar_70
    CrystalReport1.Destination = 0
    CrystalReport1.Action = 1
End Sub

Private Sub Proc_00bb1ef0()
    Dim rs_1c As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_1c = New ADODB.Recordset
    sSqlQuery = "Select * from AccMst Order by Acc_Code"
End Sub
