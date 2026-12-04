VERSION 5.00
Begin VB.Form FrmUpdLvl
   Caption         =   "FrmUpdLvl"
End
Attribute VB_Name = "FrmUpdLvl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmUpdLvl (Forms/System_Admin_And_Company/FrmUpdLvl.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 3)
' =============================================================================

Private Sub Proc_0112cb50()
    Call UpdateBOMLevel_Tree()
    MsgBox "Process Over", 64, "Message"
End Sub

Private Sub Proc_0112cca0()
    Call Proc_00703b80()
End Sub
