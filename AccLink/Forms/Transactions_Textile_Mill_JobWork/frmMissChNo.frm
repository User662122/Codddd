VERSION 5.00
Begin VB.Form frmMissChNo
   Caption         =   "frmMissChNo"
End
Attribute VB_Name = "frmMissChNo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMissChNo (Forms/Transactions_Textile_Mill_JobWork/frmMissChNo.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 3)
' =============================================================================

Private mField_68 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset

Private Sub QueryData_176e9d0()
    Dim vVar_1c As Variant
    Dim vVar_2c As Variant
    Dim vVar_40 As Variant
    ctl_310.WindowTitle = 1
    mRsCheck = 4
    Do
        If 4 <= vVar_2c Then
            mRsAux = "select * from lrh " & "where bt = 'SL' " & "  and val(lr_no) = " & CStr(vVar_1c) & " "
            Call OpenRecordset(mRs, "select * from lrh " & "where bt = 'SL' " & "  and val(lr_no) = " & _
                CStr(vVar_1c) & " ")
            If mRs.RecordCount <= 0 Then
                ctl_310.WindowTitle = ctl_310.WindowTitle
                ctl_310.Value = CStr(vVar_40)
            End If
            mRsCheck = 1
        End If
    Loop
    MsgBox "Over", 0
End Sub

Private Sub Proc_0176ef60()
    ctl_310.WindowTitle = 1
    ctl_310.Value = "Missing No"
    ctl_310.Value = 1500
End Sub
