VERSION 5.00
Begin VB.Form frmAutoTran
   Caption         =   "frmAutoTran"
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
   End
End
Attribute VB_Name = "frmAutoTran"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAutoTran (Forms/System_Admin_And_Company/frmAutoTran.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_a0 As Variant
Private mField_a4 As Variant
Private mSql As String

Private Sub Proc_00976210()
    ctl_31c.WindowTitle = 12
    Do
        ctl_31c.Value = Format("O", "O")
        ctl_31c.Value = Format(Val(cbo_30c.Text), "######0.00")
        ctl_31c.Value = Format(Val(cbo_310.Text), "######0.00")
    Loop
    Do
        ctl_31c.Value = Format(Val(cbo_30c.Text), "######0.00")
        ctl_31c.Value = Format(Val(cbo_310.Text), "######0.00")
    Loop
End Sub

Private Sub Proc_00977400()
    If "" = Trim(cbo_30c) Then
        cbo_30c.Text = "0.00"
    End If
    If cbo_30c <> 0 Then
        MsgBox "In-Valid Input", 64, "Message"
    Else
        cbo_30c.Text = Format(Val(cbo_30c.Text), "#######0.00")
    End If
End Sub

Private Sub Proc_00977750()
    If "" = Trim(cbo_308) Then
        cbo_308.Text = "0.00"
    End If
    If cbo_308 <> 0 Then
        MsgBox "In-Valid Input", 64, "Message"
    Else
        cbo_308.Text = Format(Val(cbo_308.Text), "#######0.00")
    End If
End Sub

Private Sub Proc_00977aa0()
    If "" = Trim(cbo_310) Then
        cbo_310.Text = "0.00"
    End If
    If cbo_310 <> 0 Then
        MsgBox "In-Valid Input", 64, "Message"
    Else
        cbo_310.Text = Format(Val(cbo_310.Text), "#######0.00")
    End If
End Sub
