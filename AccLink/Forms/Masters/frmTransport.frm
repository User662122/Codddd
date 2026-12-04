VERSION 5.00
Begin VB.Form frmTransport
   Caption         =   "frmTransport"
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
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_324
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_prog_name
   End
   Begin VB.ComboBox cbo_334
   End
   Begin VB.CheckBox chk_mst_flag
   End
   Begin VB.ComboBox cbo_344
   End
End
Attribute VB_Name = "frmTransport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTransport (Forms/Masters/frmTransport.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 26)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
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

Private Sub Proc_00bb2720()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    mRs.Find "Name = '" & cbo_344.Value & "'"
    If mRs.EOF Then
        MsgBox "Please Select Transport Name From List", 64, "Message"
    Else
        cbo_32c.Text = cbo_344.Value
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTransport", "Proc_00bb2720", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_bb2d30()
    Dim rs_30 As ADODB.Recordset
    mField_58 = "update comploc set mst_flag = '0'"
    gConMain.Execute "update comploc set mst_flag = '0'"
    Do
        mField_44.MoveFirst
        mField_58 = "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        rs_30.Open "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & _
            "  and location = '" & "'", gConMain, adOpenDynamic, adLockOptimistic
        Do
            Do
                rs_30!mst_flag = 1
                rs_30.Update
                Call OpenConnection()
                mField_58 = "select * from control"
                Call OpenRecordsetCon(mSql, "select * from control", gConTarget)
                mField_58 = "select a.*,ucase(name) AS UNAME from Transport a order by Transportcode"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from Transport a order by Transportcode", gConTarget)
                If Not (rs_30.RecordCount) Then
                    rs_30.MoveFirst
                End If
                rs_30.Find "uname = '" & UCase(mRs!Name) & "'"
                mSql.MoveFirst
                If rs_30.EOF Then
                    mSql.AddNew
                    mSql!prog_name = "TRANSPORT"
                End If
                If rs_30.EOF Then
                    rs_30.AddNew
                    rs_30!TransportCode = mRs!TransportCode
                    If mSql!no_1 > rs_30!TransportCode Then
                        mSql!no_1 = rs_30!TransportCode
                        mSql.Find "prog_name = 'TRANSPORT'"
                        rs_30.AddNew
                        rs_30!TransportCode = (mSql!no_1 + 1)
                        mSql!no_1 = (mSql!no_1 + 1)
                    End If
                End If
                mSql.Update
                rs_30!Name = mRs!Name
                rs_30!address_1 = mRs!address_1
                rs_30!address_2 = mRs!address_2
                rs_30!address_3 = mRs!address_3
                rs_30!City = mRs!City
                rs_30!State = mRs!State
                rs_30!Pin = mRs!Pin
                rs_30!phone_1 = mRs!phone_1
                rs_30!phone_2 = mRs!phone_2
                rs_30!mobile_no = mRs!mobile_no
                rs_30!0x4fecf4 = mRs.Fields(0x4fecf4)
                rs_30!Email = mRs!Email
                rs_30!ContectPerson = mRs!ContectPerson
                rs_30.Update
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_348, 0)
End Sub

Private Sub QueryData_bb6300()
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
    mField_58 = "select * from Control"
    Call OpenRecordsetCon(mRsCheck, "select * from Control", gCon)
    mField_58 = "select * from Transport order by TransportCode"
    Call OpenRecordsetCon(mRs, "select * from Transport order by TransportCode", gCon)
    mField_60 = "INQ."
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
    mRsCheck.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmTransport", "QueryData_bb6300", Err.Number, Err.Description)
End Sub

Private Sub QueryData_bb7510()
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_32c)) Then
        cbo_32c.Text = Trim(cbo_32c)
        If mField_60 = 0x4f52a8 Then
            mField_58 = "select * from Transport " & "where Name = '" & Trim(cbo_32c) & "' "
            Call OpenRecordsetCon(mRsAux, "select * from Transport " & "where Name = '" & Trim(cbo_32c) & _
                "' ", gCon)
            If mRsAux.EOF <> mRsAux Then
                MsgBox "Duplicate Agent Name Found In Master", 64, "Duplicate Entry"
            Else
            End If
            If mField_60 = "Edit" Then
                mField_58 = "select * from Transport " & "where Name = '" & Trim(cbo_32c) & "' " & _
                    "  and TransportCode <> " & mRs!TransportCode
                Call OpenRecordsetCon(__vbaVarDup, "select * from Transport " & "where Name = '" & _
                    Trim(cbo_32c) & "' " & "  and TransportCode <> " & mRs!TransportCode, gCon)
                If ('IAT', '__vbaVarDup').EOF Then
                    MsgBox "Agent Name Already Exist In Master", 64, "Duplicate Entry"
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTransport", "QueryData_bb7510", Err.Number, Err.Description)
End Sub

Private Sub QueryData_bb7f60()
    On Error GoTo ErrHandler
    gCon.BeginTrans
    mField_58 = "Insert into Transport(TransportCode,Name,address_1,"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State,"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "',"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "',"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & _
        "',"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & _
        "'," & "'" & cbo_318.Text & "','" & cbo_314.Text & "',"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & _
        "'," & "'" & cbo_318.Text & "','" & cbo_314.Text & "'," & "'" & cbo_310.Text & "','" & cbo_334.Text & _
        "',"
    mField_58 = "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & _
        "'," & "'" & cbo_318.Text & "','" & cbo_314.Text & "'," & "'" & cbo_310.Text & "','" & cbo_334.Text & _
        "'," & "'" & cbo_30c.Text & "','" & cbo_308.Text & "')"
    gCon.Execute "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & _
        "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & _
        "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & _
        "'," & "'" & cbo_318.Text & "','" & cbo_314.Text & "'," & "'" & cbo_310.Text & "','" & cbo_334.Text & _
        "'," & "'" & cbo_30c.Text & "','" & cbo_308.Text & "')"
    gCon.CommitTrans
    Exit Sub
ErrHandler:
    Call Error_Log("frmTransport", "QueryData_bb7f60", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_bb9aa0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_60 = 0x4f52a8
    Call Proc_00705630()
    mRsCheck.MoveFirst
    mRsCheck.Find "Prog_Name = '" & "TRANSPORT" & "'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = "TRANSPORT"
        mRsCheck!no_1 = 0
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "Prog_Name = '" & "TRANSPORT" & "'"
    End If
    cbo_prog_name.Text = (mRsCheck!No_1 + 1)
    cbo_32c.AddItem 0
End Sub

Private Sub Proc_00bba2d0()
    Dim rs_2c As ADODB.Recordset
    mField_58 = "select id_no from pth " & "where TransportCode = " & mRs!TransportCode
    Set rs_2c = New ADODB.Recordset
    MsgBox "Transaction Exist Can't Delete Agent", 64, "Data Found"
    MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
    If MsgBox "Do You Want To Delete Current Record", 36, "Delete Message" = 7 Then
        Call Proc_00705d30()
        mField_60 = "INQ."
    End If
End Sub

Private Sub SaveRecord_bba8f0()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim vVar_4c As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_prog_name) Then
                MsgBox "Transport Code cannot be blank", 64, "Save Message"
            Else
                If "" = Trim(cbo_32c) Then
                    MsgBox cbo_32c, 64, Trim(cbo_32c)
                Else
                    If mField_60 = 0x4f52a8 Then
                        sVar_1c = "TransportCode"
                        sVar_18 = "Transport"
                        If IsRecordExist() Then
                            MsgBox cbo_prog_name, 64, Trim(cbo_32c)
                        Else
                            sVar_1c = "Name"
                            sVar_18 = "Transport"
                            MsgBox cbo_32c, 64, Trim(cbo_32c)
                            cbo_prog_name.AddItem vVar_4c
                        End If
                        mRsCheck!No_1 = (mRsCheck!No_1 + 1)
                        mRsCheck.Update
                        mRs.Requery
                        mField_5c = mField_60
                        mField_60 = "INQ."
                    Else
                    End If
                End If
            End If
            If "INQ." = "Edit" Then
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'" & _
                    "Fax ='" & cbo_30c.Text & "'"
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'" & _
                    "Fax ='" & cbo_30c.Text & "'" & "ContectPerson ='" & cbo_308.Text & "' "
                mField_58 = "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'" & _
                    "Fax ='" & cbo_30c.Text & "'" & "ContectPerson ='" & cbo_308.Text & "' " & _
                    "Where TransportCode = '" & cbo_prog_name.Text & "'"
                gCon.Execute "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & _
                    cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & _
                    "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & _
                    cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'" & _
                    "Fax ='" & cbo_30c.Text & "'" & "ContectPerson ='" & cbo_308.Text & "' " & _
                    "Where TransportCode = '" & cbo_prog_name.Text & "'"
            End If
            Call Proc_00705630()
            mField_60 = "INQ."
            mRs.MoveLast
            Call Proc_0070dd40(ctl_348, 0)
            If -1 <> 0 Then
                If gVar_1893278 <> 0 Then
                    Call Proc_00717960()
                Else
                    Call Proc_0070dd40(ctl_348, 0)
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00bbbcf0()
    mField_60 = "INQ."
    mRs.MoveFirst
    mField_60 = "INQ."
    mRs.MoveLast
End Sub
