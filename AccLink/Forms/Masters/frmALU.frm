VERSION 5.00
Begin VB.Form frmALU
   Caption         =   "frmALU"
   Begin VB.ComboBox cbo_300
   End
End
Attribute VB_Name = "frmALU"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmALU (Forms/Masters/frmALU.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_d62bc0()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mRsTemp = "select * from AccMst " & "order by Acc_code"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from AccMst " & "order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    mRsTemp = "select * from AccBom " & "order by Parent_code,compon_code"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from AccBom " & "order by Parent_code,compon_code", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub SaveRecord_d62e00()
    Dim sVar_44 As String
    Dim vVar_114 As Variant
    Dim vVar_6c As Variant
    Dim vVar_8c As Variant
    On Error GoTo ErrHandler
    sVar_44 = "A000000000"
    vVar_6c = "A000000000"
    mRs.MoveFirst
    mRs.Find "parent_code = '" & "A000000000" & "'"
    Do
        Do
            If Not mRs.EOF Then
                If vVar_8c <> "A000000000" Then
                Else
                    mRsAux.MoveFirst
                    mRsAux.Find "acc_code = '" & vVar_8c & "'"
                    mRsAux!0x4f321c = 4
                    mRsAux.Update
                    mRs.MoveFirst
                    mRs.Find "parent_code = '" & vVar_8c & "'"
                    If mRs.EOF = -1 Then
                        mRs.MoveNext
                    End If
                End If
            End If
        Loop
        If Me <= 0 Then
        Else
            mRs.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_114) & "parent_code = '" & vVar_8c, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmALU", "SaveRecord_d62e00", Err.Number, Err.Description)
End Sub

Private Sub DeleteRecord_d642c0()
    Dim rs_8c As ADODB.Recordset
    Dim sVar_38 As String
    mRsTemp = "delete from tmpmst"
    gCon.Execute "delete from tmpmst"
    mRsTemp = "select * from AccMst " & "where LVL <= " & CStr(Me) & " " & "order by Acc_code"
    Set rs_8c = New ADODB.Recordset
    rs_8c.Open "select * from AccMst " & "where LVL <= " & CStr(Me) & " " & _
        "order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    mRsTemp = "select * from tmpMst " & "order by Acc_code"
    Set rs_8c = New ADODB.Recordset
    rs_8c.Open "select * from tmpMst " & "order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    mRsTemp = "select a.* from AccBom a, accmst b " & "where a.compon_code = b.acc_code " & _
        "  and b.LVL <= " & CStr(Me) & " " & "order by Parent_code,compon_code"
    Set rs_8c = New ADODB.Recordset
    sVar_38 = "A000000000"
    mField_4 = "A000000000"
End Sub

Private Sub Proc_00d65f00()
    cbo_300.Text = CStr(Val(cbo_300.Text))
End Sub
