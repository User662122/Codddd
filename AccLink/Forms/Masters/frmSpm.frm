VERSION 5.00
Begin VB.Form frmSpm
   Caption         =   "frmSpm"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComCtl2.DTPicker dtp_320
   End
   Begin VB.Label lbl_324
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin VB.CommandButton cmd_334
   End
   Begin VB.ComboBox cbo_338
   End
   Begin VB.ComboBox cbo_33c
   End
End
Attribute VB_Name = "frmSpm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSpm (Forms/Masters/frmSpm.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_170 As Variant
Private mField_174 As Variant
Private mField_1a4 As Variant
Private mField_1dc As Variant
Private mField_1ec As Variant
Private mField_2b0 As Variant
Private mField_58 As Variant
Private mField_94 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mField_f8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0102c8c0()
    Dim vVar_34 As Variant
    If 0x5487e8 <> Left(gLocationCode, 3) Then
        MsgBox "You Cannot Delete Other User SPOOL", 64, "Do Not Try To Delete Other User SPOOL"
    Else
        MsgBox "Are You Sure To Delete Selected File ", 36, "Confirmation"
        vVar_34 = MsgBox "Are You Sure To Delete Selected File ", 36, "Confirmation"
    End If
End Sub
