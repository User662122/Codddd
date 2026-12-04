VERSION 5.00
Begin VB.UserControl AccLT
End
Attribute VB_Name = "AccLT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccLT (UserControls/AccLT.ctl)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 44)
' =============================================================================

Private mField_10 As Variant
Private mField_10c As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_8 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_b4 As Variant
Private mField_c As Variant
Private mField_dc As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Public Sub BackColor_Let(ByRef pArg1 As Variant)
    mRsCheck = pArg1
End Sub

Public Sub ForeColor_Let(ByRef pArg1 As Variant)
    mRsTemp = pArg1
End Sub

Public Sub BoundColumn_Let(ByRef pArg1 As Variant)
    mSql = pArg1
End Sub

Public Sub ColumnCount_Let(ByRef pArg1 As Variant)
    mField_64 = pArg1
End Sub

Public Sub ColumnWidths()
    Dim sVar_18 As String
    sVar_18 = mField_6c
End Sub

Public Sub ColumnWidths_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_6c = pArg1
End Sub

Private Sub DeleteRecord_12a0570()
    Dim vVar_34 As Variant
    gCon.Execute "Delete from Ldr1"
    Do
        gCon.Execute "Insert into Ldr1(Acc_code) values('" & vVar_34.Value & "')"
    Loop
End Sub

Private Sub DeleteRecord_12a0970()
    Dim vVar_34 As Variant
    gCon.Execute "Delete from Ldr1"
    gCon.Execute "Delete from TmpSelectionAcc"
    Do
        gCon.Execute "Insert into Ldr1(Acc_code) values('" & vVar_34.Value & "')"
        gCon.Execute "Insert into TmpSelectionAcc(Acc_code) values('" & vVar_34.Value & "')"
    Loop
End Sub

Private Sub Proc_012a11e0()
    Dim sVar_28 As String
    Dim sVar_2c As String
    sVar_2c = 0
    sVar_28 = 0
    Call RebuildAccountHierarchy()
End Sub

Private Sub Proc_012a13a0()
    mSql = 0
    mField_6c = ""
End Sub

Private Sub Proc_012a15e0()
    mSql = 0
    mField_6c = 0
End Sub

Public Sub AddSrNo()
    Dim rs_28 As ADODB.Recordset
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select Acc_Code,Name from AccMst", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_28.MoveFirst
        gCon.Execute "Insert into Ldr1(Acc_Code) values('" & ctl_3ac!acc_code & "')"
    Loop
    If ctl_3ac <> 0 Then
        rs_28.MoveFirst
        gCon.Execute "Insert into Ldr1(Acc_Code) values('" & ctl_3ac!acc_code & "')"
    End If
End Sub
