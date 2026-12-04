VERSION 5.00
Begin VB.Form FrmViewNew
   Caption         =   "FrmViewNew"
End
Attribute VB_Name = "FrmViewNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmViewNew (Forms/System_Admin_And_Company/FrmViewNew.frm)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_60 As Variant
Private mField_64 As Variant
Private mField_7c As Variant
Private mField_90 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub Proc_012a3bb0()
    Call Proc_01034bf0()
End Sub

Private Sub Proc_012a4660()
    MsgBox "key press", 0
End Sub
