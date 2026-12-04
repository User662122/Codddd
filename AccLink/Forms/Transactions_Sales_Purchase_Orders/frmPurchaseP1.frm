VERSION 5.00
Begin VB.Form frmPurchaseP1
   Caption         =   "frmPurchaseP1"
End
Attribute VB_Name = "frmPurchaseP1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseP1 (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseP1.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_44 As Variant
Private mField_54 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset

Private Sub QueryData_131f8a0()
    Dim rs_28 As ADODB.Recordset
    mField_54 = "select idesc from sizemst " & "where isize = '" & ctl_304.Value & "'"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select idesc from sizemst " & "where isize = '" & ctl_304.Value & _
        "'", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub QueryData_131fe00()
    Dim rs_18 As ADODB.Recordset
    mField_54 = "select distinct isize from sizemst"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select distinct isize from sizemst", gCon, adOpenDynamic, adLockOptimistic
End Sub
