VERSION 5.00
Begin VB.Form frmPassMenu
   Caption         =   "frmPassMenu"
End
Attribute VB_Name = "frmPassMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPassMenu (Forms/System_Admin_And_Company/frmPassMenu.frm)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_2b0 As Variant

Private Sub Proc_00b83d90()
    MsgBox gUserName, 0
End Sub

Private Sub Proc_00b83e80()
    Call Proc_00703b80()
End Sub
