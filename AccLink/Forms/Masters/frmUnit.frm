VERSION 5.00
Begin VB.Form frmUnit
   Caption         =   "frmUnit"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.CheckBox chk_30c
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_UNIT
   End
End
Attribute VB_Name = "frmUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmUnit (Forms/Masters/frmUnit.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 31)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00c94040()
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_310.Value & "'"
    If mRs.EOF Then
        MsgBox "Please Select Init Name From List", 64, "Message"
    Else
    End If
End Sub

Private Sub QueryData_c94970()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_10c As Variant
    mSql = "update comploc set mst_flag = '0'"
    Do
        mSql = "select * from comploc " & "where companyno = " & chk_30c.Value & " " & "  and location = '" & "'"
        Set rs_28 = New ADODB.Recordset
        Do
            If Format(vVar_10c, "yyyymmdd") = Format(0, "yyyymmdd") Then
                Call OpenConnection()
                mSql = "select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit"
                Call OpenRecordsetCon(rs_28, "select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit", gConTarget)
            End If
        Loop
    Loop
    Call Proc_0070dd40(ctl_314, 0)
End Sub

Private Sub QueryData_c96840()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mSql = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_38.EOF Then
            If 0x4f2078 = rs_38!mst_flag Then
            Else
                vVar_6c.Value = 0
            End If
            rs_38.MoveNext
        End If
    Loop
    mSql = "select * from unitmst " & "order by name"
    Call OpenRecordsetCon(mRs, "select * from unitmst " & "order by name", gCon)
    mField_5c = "INQ."
    If Not (mRs.RecordCount) Then
        mRs.MoveLast
    End If
    Call Proc_00705630()
    If Not mRs.EOF Then
        sVar_20 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "QueryData_c96840", Err.Number, Err.Description)
End Sub

Private Sub QueryData_c979d0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_UNIT.Text)) Then
        If mField_5c = 0x4f52a8 Then
            mSql = "select * from unitmst " & "where ucase(unit) = '" & UCase(txt_UNIT.Text) & "'"
            Call OpenRecordsetCon(0, "select * from unitmst " & "where ucase(unit) = '" & _
                UCase(txt_UNIT.Text) & "'", gCon)
            If rsTemp.EOF Then
                MsgBox "Duplicate Short Name Found In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "QueryData_c979d0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_c981c0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_Name.Text)) Then
        If mField_5c = 0x4f52a8 Then
            mSql = "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
            Call OpenRecordsetCon(mRsAux, "select * from unitmst " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "'", gCon)
            If mRsAux.EOF Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Do
                If mField_5c = "Edit" Then
                    mSql = "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                        "  and unit <> '" & mRs!UNIT & "'"
                    Call OpenRecordsetCon(0, "select * from unitmst " & "where ucase(name) = '" & _
                        UCase(txt_Name.Text) & "' " & "  and unit <> '" & mRs!UNIT & "'", gCon)
                    If rsTemp.EOF Then
                        MsgBox "Unit Name Already Exist In Master", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "QueryData_c981c0", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_c98c10()
    On Error GoTo ErrHandler
    mRs!Name = txt_Name.Text
    mRs!UNIT = txt_UNIT.Text
    mRs.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "SaveRecord_c98c10", Err.Number, Err.Description)
End Sub

Public Sub Find_Validate()
    Dim sVar_28 As String
    Dim sVar_34 As String
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRs.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        If mRs.RecordCount <> 94 Then
        Else
            sVar_34 = "Find Validate"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_c99c40()
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    mSql = "select * from item " & "where unit_code = '" & txt_UNIT.Text & "'"
    Call OpenRecordsetCon(mRsCheck, "select * from item " & "where unit_code = '" & txt_UNIT.Text & "'", gCon)
    MsgBox "Unit Relation Found In Item Master : " & txt_UNIT.Text & vVar_6c & _
        "Please Remove Item Relation", 64, "Message"
    If "Y" = txt_UNIT.Text Then
        MsgBox "System Define Code " & txt_UNIT.Text & "You Can't Delete This Code", 64, "message"
    Else
        MsgBox "Do You Want To Delete Current Record " & txt_UNIT.Text & "System Define Code " & _
            txt_UNIT.Text & "You Can't Delete This Code" & "Addons Name  :  ", 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & txt_UNIT.Text & "System Define Code " & txt_UNIT.Text & "You Can't Delete This Code" & "Addons Name  :  ", 36, "Confirmation" = 7 Then
            Call Proc_00705d30()
            mField_5c = "INQ."
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "QueryData_c99c40", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_c9a770()
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            Do
                If "" = Trim(txt_UNIT.Text) Then
                    MsgBox "Short Name Require", 64, "Message"
                Else
                    If mField_5c = 0x4f52a8 Then
                        mSql = "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
                        Call OpenRecordsetCon(mRsAux, "select * from unitmst " & "where ucase(name) = '" & _
                            UCase(txt_Name.Text) & "'", gCon)
                        If Not mRsAux.EOF Then
                            gCon.BeginTrans
                            mRs.AddNew
                            mField_58 = mField_5c
                            mField_5c = "INQ."
                        Else
                            Do
                                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                            Loop
                        End If
                    End If
                    If "INQ." = "Edit" Then
                        mSql = "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & _
                            "' " & "  and Unit <> '" & mRs!UNIT & "'"
                        Call OpenRecordsetCon(mRsAux, "select * from unitmst " & "where ucase(name) = '" & _
                            UCase(txt_Name.Text) & "' " & "  and Unit <> '" & mRs!UNIT & "'", gCon)
                        If mRsAux.EOF = mRsAux Then
                            gCon.BeginTrans
                            Call Proc_00705630()
                            mField_5c = "INQ."
                            gCon.CommitTrans
                            If -1 <> 0 Then
                                Call Proc_00717960()
                            End If
                        End If
                    End If
                End If
            Loop
        End If
        Call Proc_0070dd40(0, 0)
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmUnit", "AddRecord_c9a770", Err.Number, Err.Description)
End Sub
