VERSION 5.00
Begin VB.Form frmView
   Caption         =   "frmView"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.CommandButton cmd_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin VB.CommandButton cmd_31c
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_324
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.CommandButton cmd_338
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_340
   End
   Begin MSComctlLib.ProgressBar prg_350
   End
   Begin MSComCtl2.DTPicker dtp_35c
   End
   Begin VB.Label lbl_364
   End
   Begin VB.TextBox txt_368
   End
   Begin VB.TextBox txt_36c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmView (Forms/System_Admin_And_Company/frmView.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 19)
' =============================================================================

Private mField_1ec As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b8 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_01031b80()
    Dim vVar_5c As Variant
    CrystalReport1.DataFiles(2) = vVar_5c
    CrystalReport1.DataFiles(32) = vVar_5c
End Sub

Private Sub PrintReport_1032500(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    Dim sVar_88 As String
    Dim vVar_58 As Variant
    Do
        CrystalReport1.Value = vVar_58
        CrystalReport1.SelectionFormula = 0xffffff
        CrystalReport1.Value = vVar_58
        CrystalReport1.SelectionFormula = 0xffffff
        CrystalReport1.Value = vVar_58
        sVar_88 = pArg3
        If pArg3 = "Double" Then
            CrystalReport1.Value = vVar_58
        Else
            If pArg3 = "Bold" Then
            Else
                If pArg3 = "Cond" Then
                Else
                    If pArg3 = "Twel" Then
                    Else
                        If pArg3 = "Under" Then
                            CrystalReport1.Value = vVar_58
                        End If
                    End If
                End If
            End If
        End If
    Loop
End Sub
