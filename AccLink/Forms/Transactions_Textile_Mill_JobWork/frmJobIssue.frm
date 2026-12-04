VERSION 5.00
Begin VB.Form frmJobIssue
   Caption         =   "frmJobIssue"
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_no_2
   End
End
Attribute VB_Name = "frmJobIssue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJobIssue (Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm)
' SQL/ADO Procs : 20 (Total Procedures in Binary: 29)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub AddRecord_c7fb40()
    Dim sSqlQuery As String
    Dim vVar_88 As Variant
    mRsCheck!uid = mField_60
    mRsCheck!billno = cbo_no_2.Text
    mRsCheck!BILLDT = ctl_31c
    mRsCheck!party_cd = ctl_320.Value
    If gVar_189324c = 0 Then
        mField_54 = "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & cbo_no_2.Text & "'" & _
            " " & "where itemcode = " & vVar_88
        mRs.Execute "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & cbo_no_2.Text & "'" & _
            " " & "where itemcode = " & vVar_88
        mField_48.Requery
        ctl_324.ReportFileName = "Itemcode"
        mField_48.Find "itemcode=" & ctl_324.Value
        mField_4c.AddNew
        mField_4c!uid = mField_60
        mField_4c!id_no = cbo_no_2.Text
    Else
    End If
    sSqlQuery = "Delete * from ItemTrn where bt='JI' and doc_no='"
End Sub

Private Sub Proc_00c81a00()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    Call Proc_00705d30()
    If mRsCheck.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        mField_44.MoveFirst
        mField_48.MoveFirst
        cbo_no_2.Text = 0
        mField_44.Find "ACC_CODE='" & "'"
        mField_48.Find "ITEMCODE="
        cbo_308.Text = 0
        cbo_304.Text = 0
        Call Proc_00707b50()
        If mRsCheck.RecordCount <> 94 Then
        Else
            MsgBox CStr(mRsCheck.RecordCount) & " :  " & vVar_2c, 48, "Error.."
        End If
    End If
End Sub

Private Sub Proc_00c833e0()
    Dim sVar_18 As String
    Dim vVar_18 As Variant
    If mField_5c = "INQ." Then
        sVar_18 = 0x52e888
        Call GetPrintSetup()
        mRsAux = vVar_18
        Call Proc_009a1fe0()
    Else
        MsgBox "First Save The Record", 64
    End If
End Sub

Private Sub Proc_00c836c0()
    mRsCheck.MoveFirst
    mRsCheck.Find "billno='" & ctl_328.Value & "'"
End Sub

Private Sub Proc_00c83930()
    If "" = Trim(ctl_324.Value) Then
    Else
        mField_48.MoveFirst
        MsgBox "Item Name Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00c83e90()
    If "" = Trim(ctl_320.Value) Then
    Else
        mField_44.MoveFirst
        MsgBox "Worker Name Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub AddRecord_c843f0()
    Dim rs_18 As ADODB.Recordset
    If mField_5c = 0x4f52a8 Then
        mField_54 = "select * from control where prog_name='JOBISSUE'"
        Set rs_18 = New ADODB.Recordset
        Call OpenRecordsetCon(rs_18, "select * from control where prog_name='JOBISSUE'", mRs)
        Set rs_18 = New ADODB.Recordset
        If Not (rs_18.RecordCount) Then
            Set rs_18 = New ADODB.Recordset
            rs_18.AddNew
            Set rs_18 = New ADODB.Recordset
            rs_18!prog_name = "JOBISSUE"
            Set rs_18 = New ADODB.Recordset
            rs_18!no_1 = 0
            Set rs_18 = New ADODB.Recordset
            rs_18!no_2 = 0xdbba0
            Set rs_18 = New ADODB.Recordset
            rs_18.Update
        Else
        End If
        If gVar_189324c = 0 Then
            Set rs_18 = New ADODB.Recordset
            cbo_no_2.Text = Trim(Format((rs_18!no_1 + 1), "#########0"))
        Else
            Set rs_18 = New ADODB.Recordset
            If 0 = rs_18!no_2 Then
                Set rs_18 = New ADODB.Recordset
                rs_18!no_2 = 0xdbba0
                Set rs_18 = New ADODB.Recordset
                rs_18.Update
            End If
            Set rs_18 = New ADODB.Recordset
            cbo_no_2.Text = Trim(Format((rs_18!no_2 + 1), "#########0"))
        End If
        cbo_no_2.Text = Trim(cbo_no_2)
        If Len(cbo_no_2.Text) <> 9 Then
            cbo_no_2.Text = cbo_no_2 & Trim(cbo_no_2)
        End If
        Set rs_18 = New ADODB.Recordset
        rs_18.Close
    End If
End Sub

Private Sub Proc_00c85090()
    Dim sVar_14 As String
    MsgBox "There is no item in the list. First add the item in master.", 0
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_5c = 0x4f52a8
    If gVar_18930f6 <> 0 Then
        mRs.BeginTrans
    End If
End Sub

Private Sub Proc_00c85780()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_5c = "Edit"
    If gVar_18930f6 <> 0 Then
        mRs.BeginTrans
    End If
End Sub

Private Sub PrintReport_c85910()
    Dim rs_14 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_84 As Variant
    MsgBox "Are you sure want to delete this record ?", 4
    If Me <> 0 Then
        Set rs_14 = New ADODB.Recordset
        Call OpenRecordsetCon(rs_14, "select * from jobreceipt where billno='" & "'", mRs)
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        MsgBox "The Gray material has been receieved from this yarn, so can not delete this entry", 16
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        If rs_14 < 0 Then
            mField_54 = "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & "'" & " " & _
                "where itemcode = " & vVar_84
            mRs.Execute "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & "'" & " " & _
                "where itemcode = " & vVar_84
            mField_48.Requery
            ctl_324.ReportFileName = "Itemcode"
            mField_48.Find "itemcode=" & ctl_324.Value
            Set rs_14 = New ADODB.Recordset
        End If
    End If
    sSqlQuery = "Delete * from ItemTrn where bt='JI' and doc_no='"
End Sub

Private Sub Proc_00c86640()
    mField_5c = "INQ."
    If gVar_18930f6 <> 0 Then
        mRs.RollbackTrans
    End If
    Call Proc_0070dd40(ctl_318, 0)
End Sub

Private Sub QueryData_c86760()
    Dim sVar_14 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If mField_5c = 0x4f52a8 Then
                If gVar_189324c = 0 Then
                    mField_54 = "update  control " & "set no_1=" & CStr(Val(0)) & " " & _
                        "where prog_name='JOBISSUE'"
                Else
                    mField_54 = "update  control " & "set no_2=" & CStr(Val(0)) & " " & _
                        "where prog_name='JOBISSUE'"
                    mRs.Execute "update  control " & "set no_2=" & CStr(Val(0)) & " " & _
                        "where prog_name='JOBISSUE'"
                End If
                sVar_14 = mField_5c
                mField_5c = "INQ."
                MsgBox "Data Saved", 0
            Else
            End If
            mField_5c = "INQ."
            If gVar_18930f6 <> 0 Then
                mRs.CommitTrans
            End If
            Call Proc_0070dd40(ctl_318, 0)
        End If
    End If
End Sub

Public Sub isValidForm()
    If Me <> 0 Then
        MsgBox "Invalid Qty or Value", 0
    Else
    End If
End Sub

Private Sub Proc_00c86fd0()
    mField_5c = "INQ."
    mRsCheck.MoveFirst
End Sub

Private Sub Proc_00c87190()
    mField_5c = "INQ."
End Sub

Private Sub Proc_00c873b0()
    mField_5c = "INQ."
End Sub

Private Sub Proc_00c875d0()
    mField_5c = "INQ."
    mRsCheck.MoveLast
End Sub

Private Sub PrintReport_c87840(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg1 = gVar_1893180 Then
        If "DCBJOBWORKER" = UCase("") Then
            MsgBox "Do You Want To Add New Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                mField_44.Requery
                Do
                    ctl_320.ReportFileName = "acc_code"
                    If "DCBITEM" = UCase(0) Then
                        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                            mField_48.Requery
                        End If
                    End If
                Loop
            End If
        End If
        If pArg2 = 4 Then
            Call Proc_007074d0()
            If -408 <> 0 Then
            Else
                Call Proc_007074d0()
                If -408 <> 0 Then
                Else
                    Call Proc_007074d0()
                    If -408 <> 0 Then
                    Else
                        Call Proc_007074d0()
                    End If
                End If
            End If
        End If
        If pArg2 = 2 Then
            Call Proc_007074d0()
        End If
    End If
End Sub

Private Sub Proc_00c88560()
    If gVar_189324c = 0 Then
        mField_58 = 0x4f558c
    Else
        mField_58 = 0x5041f8
    End If
    Call OpenConnection()
    mField_5c = "INQ."
End Sub

Public Sub ResetForm()
    Dim sSql_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    Call OpenRecordsetCon(mRsCheck, "select * from jobIssue " & "where op_flag = '" & mField_58 & "' " & _
        "  and FullyReceived <> 1", mRs)
    ctl_328.ReportFileName = "billno"
    Call OpenRecordsetCon(mField_44, "select * from AccMst " & "where (acc_type='02' or acc_type = '52') " & _
        "  and grp_flag='N' " & "order by name", mRs)
    sSql_18 = "select * from item order by name"
    Call OpenRecordsetCon(mField_48, "select * from item order by name", mRs)
    ctl_320.ReportFileName = "acc_code"
    ctl_324.ReportFileName = "itemcode"
    sSql_18 = "select * from ItemTrn"
    Call OpenRecordsetCon(mField_4c, "select * from ItemTrn", mRs)
    mField_5c = "INQ."
    If Not (mRsCheck.RecordCount) Then
        mRsCheck.MoveLast
    End If
    If Not mRsCheck.EOF Then
        sVar_1c = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub QueryData_c88e60()
    Dim rs_28 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_2)) Then
        If mField_5c = 0x4f52a8 Then
            cbo_no_2.Text = Trim(Format(Val(cbo_no_2.Text), "#########0"))
            If Len(cbo_no_2.Text) <> 9 Then
                cbo_no_2.Text = Val(cbo_no_2.Text) & Trim(cbo_no_2)
            End If
            mField_54 = "select * from jobIssue " & "WHERE billno = '" & cbo_no_2.Text & "'"
            Set rs_28 = New ADODB.Recordset
            rs_28.Open "select * from jobIssue " & "WHERE billno = '" & cbo_no_2.Text & _
                "'", mRs, adOpenDynamic, adLockOptimistic
            If Not (rs_28.RecordCount) Then
                MsgBox "Job No. Already Entered", 64, "Message"
            End If
        End If
    End If
End Sub
