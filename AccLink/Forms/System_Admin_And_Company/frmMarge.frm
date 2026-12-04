VERSION 5.00
Begin VB.Form frmMarge
   Caption         =   "frmMarge"
   Begin VB.TextBox txt_30c
   End
   Begin VB.TextBox txt_310
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_Name_318
   End
End
Attribute VB_Name = "frmMarge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMarge (Forms/System_Admin_And_Company/frmMarge.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c8 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00cd0ab0()
    mRsAux.MoveFirst
    txt_Name_318.Text = ctl_320!Name
End Sub

Private Sub QueryData_cd0ef0()
    gCon.BeginTrans
    mField_44 = "update addons " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update addons " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update addons " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update addons " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & _
        txt_30c.Text & "'"
    mField_44 = "update billhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update billhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update billhist1 " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update billhist1 " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update eff " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update eff " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update eff " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update eff " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    mField_44 = "update effline " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update effline " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update inf " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update inf " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update item " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update item " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update item " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update item " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & _
        txt_30c.Text & "'"
    mField_44 = "update itemtrn " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update itemtrn " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update issuemst " & "set millcode = '" & txt_310.Text & "' " & "where millcode = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update issuemst " & "set millcode = '" & txt_310.Text & "' " & "where millcode = '" & _
        txt_30c.Text & "'"
    mField_44 = "update issuemst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update issuemst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    mField_44 = "update jobissue " & "set party_cd = '" & txt_310.Text & "' " & "where party_cd = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update jobissue " & "set party_cd = '" & txt_310.Text & "' " & "where party_cd = '" & _
        txt_30c.Text & "'"
    mField_44 = "update opbank " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update opbank " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update opbank " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update opbank " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    mField_44 = "update opbill " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update opbill " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update opbill " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update opbill " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & _
        txt_30c.Text & "'"
    mField_44 = "update oppayhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update oppayhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update payhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update payhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update pth " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update pth " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update pthl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update pthl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update ptl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update ptl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update ptll " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update ptll " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update ptlr " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update ptlr " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update receiptmst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update receiptmst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    mField_44 = "update salmst " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update salmst " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "update sauda " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update sauda " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & _
        txt_30c.Text & "'"
    mField_44 = "update tds " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    gCon.Execute "update tds " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & _
        txt_30c.Text & "'"
    mField_44 = "SELECT * FROM accmst " & "where acc_code = '" & txt_30c.Text & "'"
    Call OpenRecordset(mRsCheck, "SELECT * FROM accmst " & "where acc_code = '" & txt_30c.Text & "'")
    mField_44 = "SELECT * FROM accmst " & "where acc_code = '" & txt_310.Text & "'"
    Call OpenRecordset(mRsTemp, "SELECT * FROM accmst " & "where acc_code = '" & txt_310.Text & "'")
    Call Proc_00707660()
    MsgBox "Over", 0
End Sub

Private Sub Proc_00cd4f00()
    mRsAux.MoveFirst
    txt_Name.Text = ctl_320!Name
End Sub

Private Sub QueryData_cd5340()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    mField_44 = "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & _
        "order by parent_code,compon_code"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "order by parent_code,compon_code")
    mField_44 = "select * from accmst order by name"
    Call OpenRecordset(mRsAux, "select * from accmst order by name")
    sVar_1c = 0
    sVar_18 = 0
    Call RebuildAccountHierarchy()
End Sub

Private Sub Proc_00cd5540()
    Dim sVar_28 As String
    Dim vVar_70 As Variant
    sVar_28 = 0x508f6c
    mRs.MoveFirst
    mRs.Find "parent_code = 'A000000000'"
    If mRs.EOF <> -1 Then
        vVar_70 = "A000000000"
        Do
            If Not mRs.EOF Then
                If Not (1 <> "A000000000") Then
                    vVar_70 = ctl_320!compon_code
                    mRs.MoveFirst
                    mRs.Find "parent_code = '" & ctl_320!compon_code & "'"
                End If
            End If
        Loop
        mRs.MoveNext
    End If
End Sub

Private Sub Proc_00cd6810()
    On Error Resume Next
End Sub
