VERSION 5.00
Begin VB.Form frmMstLst
   Caption         =   "frmMstLst"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmMstLst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMstLst (Forms/Masters/frmMstLst.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_e0 As Variant
Private mSql As String

Private Sub PrintReport_82fba0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_24 As Variant
    Dim vVar_94 As Variant
    If pArg1 = 3 Then
    Else
        CrystalReport1.DataFiles(0) = CrystalReport1
        CrystalReport1.ReportFileName = App
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App & gDbPassword
        CrystalReport1.Value = App & gDbPassword
        CrystalReport1.Value = gCompAdr2
        CrystalReport1.Value = gCompCity
        CrystalReport1.Value = vVar_24
        CrystalReport1.Value = "maddr = '" & Format("N", "N") & "'"
        CrystalReport1.Value = "mlinespac = '" & Format(8, "N") & "'"
        CrystalReport1.Value = vVar_94
        sVar_28 = &H4FB0A0
        Call Proc_007171b0()
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub Proc_008308f0()
    Call Proc_00703b80()
End Sub

Private Sub Proc_008309a0()
    MsgBox "Under Devlopment", 64, "Message"
End Sub
