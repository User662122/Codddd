VERSION 5.00
Begin VB.Form frmLRP
   Caption         =   "frmLRP"
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmLRP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLRP (Forms/Transactions_Textile_Mill_JobWork/frmLRP.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 2)
' =============================================================================

Private mField_e0 As Variant
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_13032c0(ByRef pArg1 As Variant)
    Dim sVar_24 As String
    Dim vVar_80 As Variant
    If pArg1 = 3 Then
    Else
        CrystalReport1.DataFiles(0) = CrystalReport1
        CrystalReport1.ReportFileName = App.Path
        mRsAux = "Transport Wise "
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App.Path & gDbPassword
        CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
        CrystalReport1.SelectionFormula = "{LRH.BT} = 'PU' and {LRH.Close_flag} = 'O'"
        mRsAux = "Transport Wise " & " OPEN LR Report As On Date : " & Format(Date, "dd/mm/yy")
        CrystalReport1.SelectionFormula = "{LRH.BT} = 'PU' and {LRH.Close_flag} = 'C'"
        mRsAux = "Transport Wise " & " OPEN LR Report As On Date : " & Format(Date, "dd/mm/yy") & _
            " Close LR Report As On Date : " & Format(Date, "dd/mm/yy")
        CrystalReport1.SelectionFormula = "{LRH.BT} = 'PU' "
        mRsAux = "Transport Wise " & " OPEN LR Report As On Date : " & Format(Date, "dd/mm/yy") & _
            " Close LR Report As On Date : " & Format(Date, "dd/mm/yy") & _
            " OPEN/Close LR Report As On Date : " & Format(Date, "dd/mm/yy")
        CrystalReport1.Value = vVar_80
        sVar_24 = &H4FB0A0
        Call Proc_007171b0()
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub Proc_01303f30()
    Call Proc_00703b80()
End Sub
