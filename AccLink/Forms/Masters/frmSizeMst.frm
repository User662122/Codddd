VERSION 5.00
Begin VB.Form frmSizeMst
   Caption         =   "frmSizeMst"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.TextBox txt_isize
   End
   Begin VB.TextBox txt_idesc
   End
   Begin VB.CheckBox chk_mst_flag
   End
End
Attribute VB_Name = "frmSizeMst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSizeMst (Forms/Masters/frmSizeMst.frm)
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
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_012a4f50()
    mRs.MoveFirst
    mRs.Find "iSize = '" & ctl_31c.Value & "'"
    If mRs.EOF Then
        MsgBox "please Select TAX From List", 64, "Message"
    Else
    End If
End Sub

Private Sub AddRecord_12a5880()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_10c As Variant
    mSql = "update comploc set mst_flag = '0'"
    gConMain.Execute "update comploc set mst_flag = '0'"
    Do
        mRsTemp.MoveFirst
        mRsTemp.Find "comp_name = '" & "'"
        If Not mRsTemp.EOF Then
            mSql = "select * from comploc " & "where companyno = " & chk_mst_flag.Value & " " & _
                "  and location = '" & "'"
            Set rs_28 = New ADODB.Recordset
            rs_28.Open "select * from comploc " & "where companyno = " & chk_mst_flag.Value & " " & _
                "  and location = '" & "'", gConMain, adOpenDynamic, adLockOptimistic
            Do
                If Not rs_28.EOF Then
                    rs_28!mst_flag = 1
                    rs_28.Update
                    If Format(vVar_10c, "yyyymmdd") = Format(rs_28!lastdate, "yyyymmdd") Then
                        Call OpenConnection()
                        mSql = "select a.*,ucase(isize) AS UNAME from sizemst a order by sizemst"
                        Call OpenRecordsetCon(mField_48, "select a.*,ucase(isize) AS UNAME from sizemst a order by sizemst", gConTarget)
                        mField_48.Find "UNAME = '" & UCase(mRsTemp!isize) & "'"
                        If mField_48.EOF Then
                            mField_48.AddNew
                            mField_48!idesc = mRs!idesc
                            mField_48!isize = mRs!isize
                            mField_48.Update
                        End If
                    End If
                    rs_28.MoveNext
                End If
            Loop
        End If
    Loop
    Call Proc_0070dd40(ctl_308, 0)
End Sub

Private Sub QueryData_12a7650()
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
    mSql = "select * from sizemst " & "order by isize,idesc"
    Call OpenRecordsetCon(mRs, "select * from sizemst " & "order by isize,idesc", gCon)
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
    Call Error_Log("frmSizeMst", "QueryData_12a7650", Err.Number, Err.Description)
End Sub

Private Sub QueryData_12a87e0()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_idesc.Text)) Then
        If mField_5c = 0x4f52a8 Then
            mSql = "select * from sizemst " & "where UCASE(isize) = '" & UCase(txt_isize.Text) & _
                "' and  ucase(idesc) = '" & UCase(txt_idesc.Text) & "'"
            Call OpenRecordsetCon(0, "select * from sizemst " & "where UCASE(isize) = '" & _
                UCase(txt_isize.Text) & "' and  ucase(idesc) = '" & UCase(txt_idesc.Text) & "'", gCon)
            If rsTemp.EOF <> Me Then
                MsgBox "Duplicate Description  Found In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmSizeMst", "QueryData_12a87e0", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_12a9500()
    mRs!isize = txt_isize.Text
    mRs!idesc = txt_idesc.Text
    mRs.Update
End Sub

Public Sub Data_Assign()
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
            sVar_34 = "Data Assign"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_12aa380()
    Dim vVar_8c As Variant
    Dim vVar_ac As Variant
    On Error GoTo ErrHandler
    mSql = "select * from ptl " & "where remark1 = '" & txt_isize.Text & "' " & "  and remark2 = '" & _
        txt_idesc.Text & "'"
    Call OpenRecordsetCon(mRsCheck, "select * from ptl " & "where remark1 = '" & txt_isize.Text & "' " & _
        "  and remark2 = '" & txt_idesc.Text & "'", gCon)
    MsgBox "DESCRIPTION Relation Found In Ledger Master : " & txt_isize.Text & "-" & vVar_8c & vVar_ac & _
        "Please Remove Ledger Relation", 64, "Message"
    MsgBox "Do You Want To Delete Current Record " & txt_isize.Text & _
        "DESCRIPTION Relation Found In Ledger Master : " & txt_isize.Text & "-" & "Name  :  " & _
        vVar_ac, 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & txt_isize.Text & "DESCRIPTION Relation Found In Ledger Master : " & txt_isize.Text & "-" & "Name  :  " & vVar_ac, 36, "Confirmation" = 7 Then
        Call Proc_00705d30()
        mField_5c = "INQ."
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmSizeMst", "QueryData_12aa380", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_12aae90()
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(txt_idesc.Text) Then
                MsgBox "Description  Require", 64, "Message"
            Else
                If mField_5c = 0x4f52a8 Then
                    gCon.BeginTrans
                    mRs.AddNew
                    mField_58 = mField_5c
                    mField_5c = "INQ."
                End If
                If "INQ." = "Edit" Then
                    gCon.BeginTrans
                    mField_58 = "INQ."
                End If
                Call Proc_00705630()
                mField_5c = "INQ."
                gCon.CommitTrans
                Call Proc_0070dd40(ctl_308, 0)
                If -1 <> 0 Then
                    If gVar_1893278 <> 0 Then
                        Call Proc_00717960()
                    Else
                        Call Proc_0070dd40(ctl_308, 0)
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmSizeMst", "AddRecord_12aae90", Err.Number, Err.Description)
End Sub

Private Sub Proc_012ab690()
    On Error GoTo ErrHandler
    mField_5c = "INQ."
    mRs.MoveLast
    Exit Sub
ErrHandler:
    Call Error_Log("frmSizeMst", "Proc_012ab690", Err.Number, Err.Description)
End Sub
