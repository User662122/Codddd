VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AccTextAddOns"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccTextAddOns (Classes/AccTextAddOns.cls)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 11)
' =============================================================================

Private mField_204 As Variant
Private mField_8c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant

Private Sub Proc_010e7840()
    If 0x4f05d0 = Left(ctl_31c.Value, 1) Then
        ctl_320.Text = ""
    End If
    If "N" = Left(ctl_31c.Value, 1) Then
        ctl_320.Text = "######0.00"
        ctl_320.AddItem 0
    End If
    If "C" = Left(ctl_31c.Value, 1) Then
        ctl_320.Text = "dd/mm/yyyy"
    End If
End Sub

Private Sub Proc_010e7f90()
    If ctl_318 <> 0 Then
        MsgBox "Invalid Date  (DD-MMM-YYYY)", 64, "Message"
    Else
        ctl_318.Text = UCase(Format(0, "dd-MMM-yyyy"))
    End If
End Sub
