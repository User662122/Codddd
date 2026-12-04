VERSION 5.00
Begin VB.Form frmTci
   Caption         =   "frmTci"
End
Attribute VB_Name = "frmTci"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTci (Forms/Transactions_Textile_Mill_JobWork/frmTci.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_68 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mSql As String

Private Sub QueryData_7ad960()
    Dim rs_20 As ADODB.Recordset
    mRsAux = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
        "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.Tran_Type in ('01','04','03') " & _
        "GROUP BY PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & _
        "PIVOT PTH.TaxCode"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
        "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.Tran_Type in ('01','04','03') " & _
        "GROUP BY PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & _
        "PIVOT PTH.TaxCode", gCon, adOpenDynamic, adLockOptimistic
    If rs_20.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub Proc_007ae400()
    Call Proc_00703b80()
End Sub
