VERSION 5.00
Begin VB.Form frmCatMst
   Caption         =   "frmCatMst"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.CheckBox chk_no_1
   End
   Begin VB.ComboBox cbo_324
   End
   Begin VB.ComboBox cbo_32c
   End
End
Attribute VB_Name = "frmCatMst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCatMst (Forms/Masters/frmCatMst.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 29)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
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

Private Sub Proc_008cced0()
    mRs.MoveFirst
    mRs.Find "cat_desc = '" & cbo_324.Value & "'"
    If mRs.EOF Then
        MsgBox "Please Select Category From List", 64, "message"
    Else
        cbo_318.Text = cbo_324.Value
    End If
End Sub

Private Sub AddRecord_8cd860()
    Dim rs_30 As ADODB.Recordset
    mField_58 = "update comploc set mst_flag = '0'"
    gConMain.Execute "update comploc set mst_flag = '0'"
    Do
        mField_44.MoveFirst
        mField_44.Find "comp_name = '" & "'"
        mField_58 = "select * from comploc " & "where companyno = " & mField_44!companyno & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        rs_30.Open "select * from comploc " & "where companyno = " & mField_44!companyno & " " & _
            "  and location = '" & "'", gConMain, adOpenDynamic, adLockOptimistic
        Do
            Do
                rs_30!mst_flag = 1
                rs_30.Update
                Call OpenConnection()
                mField_58 = "select * from control"
                Call OpenRecordsetCon(mSql, "select * from control", gConTarget)
                mField_58 = "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", gConTarget)
                If Not (rs_30.RecordCount) Then
                    rs_30.MoveFirst
                End If
                If rs_30.EOF Then
                    If rs_30.EOF Then
                        rs_30.AddNew
                        rs_30!catno = mRs!catno
                        mSql.MoveFirst
                        mSql.Find "prog_name = 'CATCODE'"
                        If mSql.EOF Then
                            mSql.AddNew
                            mSql!prog_name = "CATCODE"
                            mSql!no_1 = 0
                        End If
                        If mSql!no_1 > rs_30!catno Then
                            mSql!no_1 = rs_30!catno
                            mSql.Find "prog_name = 'CATCODE'"
                            If mSql.EOF Then
                                mSql.AddNew
                                mSql!prog_name = "CATCODE"
                                mSql!no_1 = 0
                            End If
                            rs_30.AddNew
                            rs_30!catno = -1040
                            mSql!no_1 = -1040
                            mSql.Update
                        End If
                    End If
                    rs_30!cat_desc = mRs!cat_desc
                    rs_30!0x50b248 = mRs.Fields(0x50b248)
                    rs_30!0x50b254 = mRs.Fields(0x50b254)
                    rs_30!0x50b260 = mRs.Fields(0x50b260)
                    rs_30!sys_flag = "N"
                    rs_30!exc_chapter = mRs!exc_chapter
                    rs_30!cat_type = mRs!cat_type
                    rs_30.Update
                End If
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_328, 0)
End Sub

Private Sub AddRecord_8d08f0()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mField_58 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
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
    mField_58 = "select * from control " & "where prog_name = 'CATCODE'"
    Call OpenRecordsetCon(mRsTemp, "select * from control " & "where prog_name = 'CATCODE'", gCon)
    If Not (mRsTemp.RecordCount) Then
        mField_58 = "select * from catmast " & "order by catno"
        Call OpenRecordsetCon(mRs, "select * from catmast " & "order by catno", gCon)
        If Not (mRs.RecordCount) Then
            mRs.MoveLast
            mField_60 = mRs!catno
        End If
        mRsTemp.AddNew
        mRsTemp!prog_name = "CATCODE"
        mRsTemp!no_1 = mRsTemp
        mRsTemp.Update
        mRsTemp.Requery
    End If
    mField_58 = "select * from catmast " & "order by cat_desc"
    Call OpenRecordsetCon(mRs, "select * from catmast " & "order by cat_desc", gCon)
    mField_68 = "INQ."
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
    Call Error_Log("frmCatMst", "AddRecord_8d08f0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_8d2050()
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_318)) Then
        If mField_68 = 0x4f52a8 Then
            mField_58 = "select * from catmast " & "where ucase(cat_desc) = '" & UCase(cbo_318) & "'"
            Call OpenRecordsetCon(mRsAux, "select * from catmast " & "where ucase(cat_desc) = '" & _
                UCase(cbo_318) & "'", gCon)
            If mRsAux.EOF <> mRsAux Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Do
                If mField_68 = "Edit" Then
                    mField_58 = "select * from catmast " & "where ucase(cat_desc) = '" & UCase(cbo_318) & _
                        "' " & "  and catno <> " & mRs!catno
                    Call OpenRecordsetCon(0, "select * from catmast " & "where ucase(cat_desc) = '" & _
                        UCase(cbo_318) & "' " & "  and catno <> " & mRs!catno, gCon)
                    If rsTemp.EOF <> Me Then
                        MsgBox " Name Already Exist In Master", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmCatMst", "QueryData_8d2050", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_8d29c0()
    On Error GoTo ErrHandler
    mRs!catno = 0
    mRs!cat_desc = cbo_318.Text
    mRs!0x50b248 = Val(cbo_314.Text)
    mRs!0x50b254 = Val(cbo_310.Text)
    mRs!0x50b260 = Val(cbo_30c.Text)
    If "" = Trim(cbo_308) Then
        mRs!exc_chapter = "N"
    Else
        mRs!exc_chapter = cbo_308.Text
    End If
    mRs.Update
    Exit Sub
ErrHandler:
    Call Error_Log("frmCatMst", "SaveRecord_8d29c0", Err.Number, Err.Description)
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
        cbo_318.Text = 0
        cbo_314.Text = Format(0, "#0.00")
        cbo_310.Text = Format(0, "#0.00")
        cbo_30c.Text = Format(0, "#0.00")
        cbo_308.Text = 0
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

Private Sub QueryData_8d4610()
    Dim vVar_4c As Variant
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    mField_58 = "select * from item " & "where catno = " & CStr("select * from item " & "where catno = ")
    Call OpenRecordsetCon(mRsCheck, "select * from item " & "where catno = " & CStr("select * from item " & _
        "where catno = "), gCon)
    MsgBox "Category Relation Found In Item Master : " & vVar_4c & vVar_6c & _
        "Please Remove Item Relation", 64, "Message"
    If "Y" = vVar_4c Then
        MsgBox "System Define Code " & vVar_4c & "You Can't Delete This Code", 64, "message"
    Else
        MsgBox "Do You Want To Delete Current Record " & vVar_4c & "System Define Code " & vVar_4c & _
            "You Can't Delete This Code" & "Cat. Name  :  ", 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & vVar_4c & "System Define Code " & vVar_4c & "You Can't Delete This Code" & "Cat. Name  :  ", 36, "Confirmation" = 7 Then
            Call Proc_00705d30()
            mField_68 = "INQ."
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmCatMst", "QueryData_8d4610", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_8d50f0()
    Dim vVar_104 As Variant
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_318) Then
                MsgBox "Name Require", 64, "Message"
                cbo_318.AddItem vVar_104
                Do
                    Do
                        If mField_68 = 0x4f52a8 Then
                            mField_58 = "select * from catmast " & "where ucase(cat_desc) = '" & _
                                UCase(cbo_318) & "'"
                            Call OpenRecordsetCon(mRsAux, "select * from catmast " & _
                                "where ucase(cat_desc) = '" & UCase(cbo_318) & "'", gCon)
                            mRs.AddNew
                            mRsTemp!no_1 = (mRsTemp!no_1 + 1)
                            mRsTemp.Update
                            mField_64 = mField_68
                            mField_68 = "INQ."
                        End If
                        If "INQ." = "Edit" Then
                            mField_58 = "select * from catmast " & "where ucase(cat_desc) = '" & _
                                UCase(cbo_318) & "' " & "  and catno <> " & mRs!catno
                            Call OpenRecordsetCon(mRsAux, "select * from catmast " & _
                                "where ucase(cat_desc) = '" & UCase(cbo_318) & "' " & "  and catno <> " & _
                                mRs!catno, gCon)
                            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                        End If
                    Loop
                Loop
            End If
            Call Proc_00705630()
            mField_68 = "INQ."
            gCon.CommitTrans
            If -1 <> 0 Then
                If gVar_1893278 <> 0 Then
                    Call Proc_00717960()
                    MsgBox "Name Already Exist In Master", 64, "Duplicate Entry"
                End If
            End If
            Call Proc_0070dd40(cbo_318, 0)
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmCatMst", "AddRecord_8d50f0", Err.Number, Err.Description)
End Sub

Private Sub Proc_008d6000()
    mField_68 = "INQ."
    mRs.MoveFirst
    mField_68 = "INQ."
    mRs.MoveLast
End Sub
