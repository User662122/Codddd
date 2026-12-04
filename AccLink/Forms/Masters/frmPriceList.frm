VERSION 5.00
Begin VB.Form frmPriceList
   Caption         =   "frmPriceList"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_Rate
   End
End
Attribute VB_Name = "frmPriceList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPriceList (Forms/Masters/frmPriceList.frm)
' SQL/ADO Procs : 16 (Total Procedures in Binary: 31)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_8 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub QueryData_8f5160()
    If Not ("" = Trim(ctl_330.Value)) Then
        mField_58 = "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & _
            "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name"
        Call OpenRecordsetCon(mField_48, "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & _
            "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name", mRs)
    End If
End Sub

Private Sub Proc_008f53f0()
    If Not ("" = Trim(ctl_330.Value)) Then
        mRsCheck.MoveFirst
        mRsCheck.Find "acc_code = '" & ctl_330.Value & "'"
    End If
End Sub

Private Sub Proc_008f5650()
    If Not ("" = Trim(ctl_31c.Value)) Then
        mRsCheck.MoveFirst
        mRsCheck.Find "name = '" & ctl_31c.Value & "'"
        If mRsCheck.EOF Then
            MsgBox "Invalid Party", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_8f5980()
    Dim rs_24 As ADODB.Recordset
    If Not ("" = Trim(ctl_334.Value)) Then
        mSql.MoveFirst
        mSql.Find "name = '" & ctl_334.Value & "'"
        If mSql.EOF Then
            MsgBox "Invalid Item", 64, "message"
        Else
            mField_58 = "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & mSql!itemcode
            Set rs_24 = New ADODB.Recordset
            rs_24.Open "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & _
                mSql!itemcode, gCon, adOpenDynamic, adLockOptimistic
            If rs_24.RecordCount > 0 Then
                cbo_Rate.Text = rs_24!Rate
                MsgBox "Item Already Exist In List... Item Will be Edited", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub Proc_008f6560()
    If Not ("" = Trim(ctl_320.Value)) Then
        mRsCheck.MoveFirst
        mRsCheck.Find "name = '" & ctl_320.Value & "'"
        If mRsCheck.EOF Then
            MsgBox "Invalid Party", 64, "Message"
        End If
    End If
End Sub

Private Sub AddRecord_8f6a20()
    Dim rs_18 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    mField_58 = "select * from priselist " & "where BT = '" & IIf(0, "PU", "SL") & "' " & _
        "  and acc_code = '" & ctl_31c.Value & "' "
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from priselist " & "where BT = '" & IIf(0, "PU", "SL") & "' " & _
        "  and acc_code = '" & ctl_31c.Value & "' ", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_18.EOF Then
            mField_58 = "select * from priselist " & "where bt = '" & rs_18!bt & "' " & "  and acc_code = '" & _
                ctl_320.Value & "' " & "  and itemcode = " & rs_18!itemcode
            Set rs_24 = New ADODB.Recordset
            rs_24.Open "select * from priselist " & "where bt = '" & rs_18!bt & "' " & "  and acc_code = '" & _
                ctl_320.Value & "' " & "  and itemcode = " & _
                rs_18!itemcode, gCon, adOpenDynamic, adLockOptimistic
            If rs_24.RecordCount <= 0 Then
                mField_44.AddNew
                mField_44!bt = rs_18!bt
                mField_44!acc_code = ctl_320.Value
                mField_44!itemcode = rs_18!itemcode
                mField_44!Rate = rs_18!Rate
                mField_44!UNIT = rs_18!UNIT
                mField_44!lstdate = rs_18!lstdate
                mField_44.Update
            End If
            rs_18.MoveNext
        End If
    Loop
End Sub

Private Sub PrintReport_8f8290()
    Call Proc_00703b80()
    Call OpenConnection()
    mField_58 = "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mRsCheck, "Select * from accmst " & "where acc_type In ('" & _
        IIf(0, "02','52", "01','51") & " " & "  and grp_flag <> 'Y' " & "order by name", mRs)
    ctl_330.ReportFileName = "acc_code"
    ctl_31c.ReportFileName = "acc_code"
    ctl_320.ReportFileName = "acc_code"
    mField_58 = "Select * from Item " & "order by name"
    Call OpenRecordsetCon(mSql, "Select * from Item " & "order by name", mRs)
    ctl_334.ReportFileName = "itemcode"
    mField_58 = "Select * from unitmst " & "order by name"
    Call OpenRecordsetCon(mField_54, "Select * from unitmst " & "order by name", mRs)
    mField_58 = "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by acc_code,itemcode"
    Call OpenRecordsetCon(mField_44, "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by acc_code,itemcode", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.MoveLast
    End If
    Call Proc_00705630()
    mField_5c = 65535
    mField_60 = "INQ."
End Sub

Private Sub Proc_008f91b0()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmPriceList", "Proc_008f91b0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_8f9680()
    Dim sVar_14 As String
    sVar_14 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    mField_58 = "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & _
        "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name"
    Call OpenRecordsetCon(mField_48, "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & _
        "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name", mRs)
    Call Proc_00707b50()
End Sub

Private Sub Proc_008fa940()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_60 = "INQ."
    Call Proc_00705630()
    mField_5c = ctl_740
    Call Proc_0070dd40(ctl_324, 0)
End Sub

Private Sub DeleteRecord_8fab00()
    Dim vVar_24 As Variant
    Dim vVar_48 As Variant
    Dim vVar_78 As Variant
    On Error GoTo ErrHandler
    MsgBox "Do You Want To EDIT / DELETE ? " & vVar_48 & "EDIT   => Yes" & vVar_78 & _
        "DELETE => No", 36, "Confirmation"
    If MsgBox "Do You Want To EDIT / DELETE ? " & vVar_48 & "EDIT   => Yes" & vVar_78 & "DELETE => No", 36, "Confirmation" <> 6 Then
        If mField_44.RecordCount > 0 Then
            mField_44.MoveFirst
        End If
        mField_44.Find "acc_code = '" & vVar_24 & "'"
        mField_44.Find "itemcode = " & vVar_24
        If Not mField_44.EOF Then
            mField_5c = 65535
        End If
    Else
        MsgBox "Do You Want To DELETE ? ", 36, "Confirmation"
        If MsgBox "Do You Want To DELETE ? ", 36, "Confirmation" <> 6 Then
            If mField_44.RecordCount > 0 Then
                mField_44.MoveFirst
            End If
            mField_44.Find "acc_code = '" & vVar_24 & "'"
            mField_44.Find "itemcode = " & vVar_24
            If Not mField_44.EOF Then
                mField_44.Delete
                mField_44.Requery
                mField_48.Requery
            End If
        End If
        If mField_44.RecordCount <> 0x8004d00e Then
        Else
            MsgBox CStr(mField_44.RecordCount) & " :- " & "itemcode = " & vVar_24, 0
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmPriceList", "DeleteRecord_8fab00", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_8fc170()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_28 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If 8 = 0 Then
            If "" = Trim(ctl_330.Value) Then
                MsgBox "Party Name Required", 64, "Message"
            Else
                MsgBox "Amount Required", 64, "Message"
                cbo_Rate.AddItem 0x8fcfe7
                If mField_60 = 0x4f52a8 Then
                    mRs.BeginTrans
                    mField_58 = "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                        "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & mSql!itemcode
                    Set rs_38 = New ADODB.Recordset
                    rs_38.Open "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                        "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & _
                        mSql!itemcode, gCon, adOpenDynamic, adLockOptimistic
                    If Not (rs_38.RecordCount) Then
                        mField_44.AddNew
                        Do
                            If Not (rs_38.RecordCount) Then
                                mField_44.Filter = ""
                            End If
                            If mField_60 = "Edit" Then
                                mRs.BeginTrans
                            End If
                            sVar_28 = "11100111111"
                            Call Proc_00706fc0()
                            sVar_18 = mField_60
                            mField_60 = "INQ."
                            mRs.CommitTrans
                            Call Proc_00705630()
                            Call Proc_0070dd40(ctl_324, 0)
                            mField_44.Filter = ""
                            mField_58 = mSql!itemcode
                            mField_44.Filter = mSql!itemcode
                        Loop
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub SaveRecord_8fd000()
    mField_44!bt = IIf(0, "PU", "SL")
    mField_44!acc_code = ctl_330.Value
    mField_44!itemcode = ctl_334.Value
    mField_44!Rate = Val(cbo_Rate.Text)
    mField_44!UNIT = ctl_338.Value
    mField_44!lstdate = ctl_32c.Text
    mField_44.Update
End Sub

Private Sub Proc_008fd590()
    mField_60 = "INQ."
    mField_44.MoveFirst
End Sub

Private Sub Proc_008fe6a0()
    mField_60 = "INQ."
    mField_44.MoveLast
End Sub

Private Sub Proc_008feaa0()
    Dim vVar_2c As Variant
    Dim vVar_4c As Variant
    MsgBox "Do You Want To Delete Current Record " & vVar_2c & vVar_4c & "Item  No. :  " & _
        mField_44!itemcode, 36, "Confirmation"
End Sub
