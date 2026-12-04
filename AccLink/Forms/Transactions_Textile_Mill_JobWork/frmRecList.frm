VERSION 5.00
Begin VB.Form frmRecList
   Caption         =   "frmRecList"
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_344
   End
End
Attribute VB_Name = "frmRecList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRecList (Forms/Transactions_Textile_Mill_JobWork/frmRecList.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_1b8 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_bbd340()
    Dim rs_18 As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Call Proc_00703b80()
    Set rs_38 = New ADODB.Recordset
    ctl_300.WindowTitle = 1
    Set rs_38 = New ADODB.Recordset
    mRsTemp = "Select * from RecDet where Pcs > Sal_Pcs and RecDocNo in (Select RecDocNo from RecMst where ColorNo = " & _
        ctl_38c.Value & " and ItemCode = " & ctl_394.Value & ")"
    rs_38.Open "Select * from RecDet where Pcs > Sal_Pcs and RecDocNo in (Select RecDocNo from RecMst where ColorNo = " & _
        ctl_38c.Value & " and ItemCode = " & ctl_394.Value & ")", gCon, adOpenKeyset, adLockOptimistic
    mRs = 1
    Do
        If 1 <= gVar_1893a9c Then
            If Format(ctl_388.Text, "yyyy/mm/dd") <= Format(rs_38!RecDocDate, "yyyy/mm/dd") Then
                ctl_300.WindowTitle = ctl_300.WindowTitle
                ctl_300.Value = rs_38!lotno
                ctl_300.Value = Format(Val(rs_38!GrsWgt), "######0.000")
                ctl_300.Value = Format(Val(rs_38!TareWgt), "######0.000")
                ctl_300.Value = Format(Val(rs_38!NetWgt), "######0.000")
                ctl_300.Value = CStr(Val(rs_38!qty))
                mRsTemp = "select * from recMst Where recdocno = " & rs_38!recdocno
                Call OpenRecordset(rs_18, "select * from recMst Where recdocno = " & rs_38!recdocno)
                ctl_300.Value = rs_38!recdocno
                ctl_300.Value = rs_38!RecDocDate
                ctl_300.Value = rs_38!SRNO
                ctl_300.Value = rs_18!serialno
                rs_18.Close
            Else
            End If
            rs_38.MoveNext
            mRs = rs_38
        End If
    Loop
    1.Close
End Sub

Private Sub Proc_00bbf070()
    If ctl_300.Value = "" Then
        If ctl_300.WindowTitle <> 1 Then
            cbo_328.Text = ctl_300.Value
            cbo_32c.Text = ctl_300.Value
            cbo_330.Text = ctl_300.Value
            cbo_310.Text = ctl_300.Value
            cbo_31c.Text = ctl_300.Value
            txt_344.Text = ctl_300.Value
            txt_340.Text = ctl_300.Value
            txt_33c.Text = ctl_300.Value
        End If
    End If
End Sub
