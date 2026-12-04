VERSION 5.00
Begin VB.Form frmCutTwsOp
   Caption         =   "frmCutTwsOp"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_no_2
   End
   Begin VB.TextBox txt_30c
   End
   Begin VB.ComboBox cbo_314
   End
   Begin MSComCtl2.DTPicker dtp_318
   End
   Begin VB.TextBox txt_31c
   End
   Begin VB.TextBox txt_doc_date
   End
   Begin VB.TextBox txt_uid
   End
End
Attribute VB_Name = "frmCutTwsOp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCutTwsOp (Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm)
' SQL/ADO Procs : 18 (Total Procedures in Binary: 29)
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
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_72 As Variant
Private mField_74 As Variant
Private mField_76 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00c31720()
    If Not ("" = Trim(ctl_334)) Then
        mRsTemp.MoveFirst
        mRsTemp.Find "doc_no = '" & ctl_334.Value & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Document Not Found", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_c31ad0()
    mField_64 = "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & ctl_328.Value & " " & _
        "  and a.rowitem = b.itemcode"
    Call OpenRecordsetCon(mField_58, "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & _
        ctl_328.Value & " " & "  and a.rowitem = b.itemcode", mRs)
    If mField_58.RecordCount <= 0 Then
        MsgBox "Please First define FINISH ITEM DEFINATION", 64, "Message"
    Else
        If mField_76 <> -1 Then
            If "" = mSql!acc_code Then
                MsgBox "Please first Assign A/c Code To Item In Item Master", 64, "Item Not Connecte With A/c"
            Else
                If mField_74 = 1 Then
                    txt_uid.WindowTitle = 1
                    Do
                        If Not mField_58.EOF Then
                            txt_uid.WindowTitle = txt_uid.WindowTitle
                            txt_uid.Value = mField_58!Name
                            txt_uid.Value = "O - Other"
                            txt_uid.Value = Format(mField_58!req_qnty, "#####0.000")
                            txt_uid.Value = "N"
                            txt_uid.Value = mField_58!rowitem
                            mField_58.MoveNext
                        End If
                    Loop
                End If
            End If
        End If
        MsgBox "Finish And Row Item Can Not Be Same", 64, "Message"
    End If
End Sub

Private Sub Proc_00c32db0()
    If ctl_328.Value <> ctl_330.Value Then
    Else
        mField_54.MoveFirst
        mField_54.Find "name = '" & ctl_330.Value & "'"
        If mField_54.EOF Then
            MsgBox "Item Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00c336a0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If pArg2 = 4 Then
        Call Proc_007074d0()
        If New Object <> -304 Then
        Else
            Call Proc_007074d0()
            If New Object <> 0 Then
            Else
                Call Proc_007074d0()
                If New Object <> 0 Then
                Else
                    Call Proc_007074d0()
                    If New Object <> 0 Then
                    Else
                        Call Proc_007074d0()
                        If New Object <> 0 Then
                        Else
                            Call Proc_007074d0()
                        End If
                    End If
                End If
            End If
        End If
    End If
    If pArg2 = 2 Then
        Call Proc_007074d0()
    End If
End Sub

Private Sub Form_Load_c33f40()
    Dim rs_24 As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    Call OpenConnection()
    If gDefaultTranType = "Sales" Then
        sVar_18 = "Sales"
        Call CheckUserFormRights()
    Else
        sVar_18 = "Purchase"
        Call CheckUserFormRights()
    End If
    mField_64 = "select * from control where prog_name = 'IT-AC-IN'"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control where prog_name = 'IT-AC-IN'", mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_24.RecordCount) Then
        rs_24.AddNew
        rs_24!prog_name = "IT-AC-IN"
        rs_24!Series = 0x4f783c
        rs_24.Update
        rs_24.Requery
        rs_24.MoveFirst
        rs_24.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = rs_24!Series Then
        mField_76 = 65535
        mField_64 = "select * from trantype " & "where bt = 'CP' and tran_type = '99'"
        Set rs_24 = New ADODB.Recordset
        rs_24.Open "select * from trantype " & _
            "where bt = 'CP' and tran_type = '99'", mRs, adOpenDynamic, adLockOptimistic
        If Not (rs_24.RecordCount) Then
            MsgBox "First define TRAN-TYPE A/c Code For CUTTING", 64, "Message"
        Else
            mField_78 = rs_24!acc_code
        End If
    End If
    mField_64 = "select * from control where prog_name = 'CUT-NO'"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control where prog_name = 'CUT-NO'", mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_24.RecordCount) Then
        rs_24.AddNew
        rs_24!prog_name = "CUT-NO"
        rs_24!no_1 = 0
        rs_24.Update
        rs_24.Requery
    End If
    mField_64 = "select * from cuth " & "where left(doc_no,3) = 'OP-' " & "order by doc_no"
    Call OpenRecordsetCon(mRsTemp, "select * from cuth " & "where left(doc_no,3) = 'OP-' " & _
        "order by doc_no", mRs)
    mField_64 = "select * from cutl " & "order by doc_no"
    Call OpenRecordsetCon(mField_48, "select * from cutl " & "order by doc_no", mRs)
    mField_64 = "select * from item order by name"
    Call OpenRecordsetCon(mSql, "select * from item order by name", mRs)
    ctl_328.ReportFileName = "Itemcode"
    mField_64 = "select * from item order by name"
    Call OpenRecordsetCon(mField_54, "select * from item order by name", mRs)
    ctl_330.ReportFileName = "Itemcode"
    If Not (mRsTemp.RecordCount) Then
        mRsTemp.MoveLast
    End If
    mField_7c = "INQ."
    Call Proc_00705630()
    If Not mRsTemp.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_6e = txt_uid
End Sub

Private Sub Proc_00c35370()
    txt_uid.WindowTitle = 1
    txt_uid.Value = "Row Item"
    txt_uid.Value = "Type"
    txt_uid.Value = "pcs"
    txt_uid.Value = "Mtrs."
    txt_uid.Value = "Acc Code"
    txt_uid.Value = "Item Code"
    txt_uid.Value = 3570
    txt_uid.Value = 1460
    txt_uid.Value = 1000
    txt_uid.Value = 0
End Sub

Private Sub QueryData_c35850()
    Dim sVar_14 As String
    Dim vVar_38 As Variant
    sVar_14 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    mField_64 = "select * from cutl " & "where doc_no = '" & vVar_38 & "'"
    Call OpenRecordsetCon(mField_4c, "select * from cutl " & "where doc_no = '" & vVar_38 & "'", mRs)
    Do
        txt_uid.WindowTitle = mField_4c
    Loop
    Call Proc_00707b50()
End Sub

Private Sub Proc_00c36db0()
    Call Proc_00705d30()
    txt_uid.WindowTitle = 1
End Sub

Private Sub Proc_00c36e80()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    If mField_72 = 0 Then
        mField_72 = 1
    Else
    End If
    mField_7c = 0x4f52a8
    Call Proc_00705630()
    cbo_no_2.Text = 0x52d284 & Format((mRsCheck!no_2 + 1), "0000000")
End Sub

Private Sub Proc_00c372f0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_7c = "INQ."
    Call Proc_00705630()
    mField_6e = 65535
    Call Proc_0070dd40(ctl_320, 0)
End Sub

Private Sub Proc_00c374c0()
    mField_7c = "INQ."
    mRsTemp.MoveFirst
    mField_7c = "INQ."
    mRsTemp.MoveLast
    mField_7c = "INQ."
End Sub

Private Sub Proc_00c378b0(ByRef pArg1 As Variant)
    mRs.Close
End Sub

Private Sub Proc_00c38170()
    If "" = Trim(cbo_314) Then
    Else
        If "" = Trim(ctl_330) Then
        Else
            If mField_68 <> 1 Then
                If mField_68 = 1 Then
                    txt_uid.Value = ctl_330.Value
                    txt_uid.Value = dtp_318.Value
                    txt_uid.Value = cbo_314.Text
                    txt_uid.Value = txt_31c.Text
                    txt_uid.Value = ctl_330.Value
                    Do
                        If 39 <= txt_uid Then
                            txt_uid.Value = txt_uid.Value
                        End If
                    Loop
                End If
                mField_6c = 1
                txt_uid.WindowTitle = 1
            Else
                mField_6c = ctl_330
                txt_uid.WindowTitle = ctl_330
                txt_uid.Value = ctl_330.Value
                txt_uid.Value = dtp_318.Value
                txt_uid.Value = cbo_314.Text
                txt_uid.Value = txt_31c.Text
                txt_uid.Value = ctl_330.Value
            End If
            dtp_318.Value = 15
            cbo_314.Text = ""
            txt_31c.Text = ""
        Else
        End If
    End If
    txt_30c.Text = "N"
    Do
        If 1 <= txt_uid Then
            txt_uid.Value = Format(Val(cbo_300.Text), "#####0.000")
            txt_30c.Text = Format(Val(cbo_314.Text), "#####0.000")
        End If
    Loop
End Sub

Private Sub QueryData_c3a3a0()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_28 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_no_2) Then
                MsgBox "Document No. Required", 64, "Message"
                Do
                    cbo_no_2.AddItem 0
                    If "" = Trim(ctl_328.Value) Then
                        MsgBox "Finish Item Required", 64, "Message"
                    Else
                        If mField_7c = 0x4f52a8 Then
                            If Not (mRsTemp.RecordCount) Then
                                mField_64 = "Select * from CutH " & "where doc_no = '" & cbo_no_2.Text & "' "
                                Set rs_38 = New ADODB.Recordset
                                rs_38.Open "Select * from CutH " & "where doc_no = '" & cbo_no_2.Text & _
                                    "' ", mRs, adOpenDynamic, adLockOptimistic
                                MsgBox "Document No. Already Exist" & "Finish Item Required" & _
                                    "Please Submit Another Document No ", 64, "Message"
                            End If
                        End If
                    End If
                Loop
            End If
            mRs.BeginTrans
            mRsCheck!no_2 = Val(Right(cbo_no_2, 7))
        Else
        End If
        sVar_18 = mField_7c
        sVar_28 = "11100111111"
        Call Proc_00706fc0()
        mField_7c = "INQ."
        If Not (mRsTemp.RecordCount) Then
            mRsTemp.MoveLast
        End If
        Call Proc_00705630()
        Call Proc_0070dd40(ctl_320, 0)
    End If
End Sub

Private Sub AddRecord_c3af60()
    mField_64 = "select * from itemtrn " & "where bt = 'CP' " & "  and tran_type = '99' " & _
        "  and doc_no = '" & "' " & "  and ItemCode = " & txt_30c
    Call OpenRecordsetCon(mField_5c, "select * from itemtrn " & "where bt = 'CP' " & _
        "  and tran_type = '99' " & "  and doc_no = '" & "' " & "  and ItemCode = " & txt_30c, mRs)
    mField_5c!doc_date = txt_doc_date.Text
    mField_5c!tran_date = Date
    mField_5c!old_bal = txt_30c
    mField_5c!tran_qty = mRsTemp!no_sets
    mField_5c!new_bal = mSql!QtyPcsClStock
    mField_5c!tran_qty_nos = mRsTemp!no_sets
    If mField_76 <> 0 Then
        mField_5c!acc_code = mField_78
    Else
        mField_5c!acc_code = mSql!acc_code
    End If
    mField_5c.Update
    Do
        mField_48.AddNew
        mField_48!uid = mField_80
        mField_48!doc_no = cbo_no_2.Text
        mField_48!itemcode = txt_uid.Value
        mField_48!Type = Left(txt_uid.Value, 1)
        mField_48!pcs = Val(txt_uid.Value)
        mField_64 = "select * from itemtrn " & "where bt = 'CM' " & "  and tran_type = '99' " & _
            "  and doc_no = '" & "' " & "  and ItemCode = " & txt_uid.Value
        Call OpenRecordsetCon(mField_5c, "select * from itemtrn " & "where bt = 'CM' " & _
            "  and tran_type = '99' " & "  and doc_no = '" & "' " & "  and ItemCode = " & _
            txt_uid.Value, mRs)
        mField_5c!doc_date = txt_doc_date.Text
        mField_5c!tran_date = Date
        mField_5c!old_bal = txt_uid.Value
        mField_5c!tran_qty = mField_48!mtrs
        mField_5c!new_bal = mField_54!QtyMtrClStock
        mField_5c!tran_qty_nos = mField_48!mtrs
        If mField_76 <> 0 Then
            mField_5c!acc_code = mField_78
        Else
            mField_5c!acc_code = mField_54!acc_code
        End If
        mField_5c.Update
    Loop
    mSql.Requery
    mField_54.Requery
End Sub

Private Sub Proc_00c3f220()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_3c As Variant
    mField_64 = "delete * from itemtrn " & "where (bt = 'CP' or bt = 'CM') " & "  and tran_type = '99' " & _
        "  and doc_no = '" & vVar_3c & "' "
    mField_64 = "select * from cutl " & "where doc_no = '" & "' "
    Set rs_20 = New ADODB.Recordset
End Sub

Private Sub Proc_00c40ef0()
    Dim sVar_14 As String
    If "" = Trim(cbo_no_2) Then
        MsgBox "Please Select Document No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_7c = "Edit"
        Call Proc_00705630()
    End If
End Sub

Private Sub Proc_00c42050()
    Dim vVar_4c As Variant
    If Not ("" = Trim(cbo_no_2)) Then
        MsgBox "Do You Want To Delete Current Record " & cbo_no_2 & vVar_4c & "Document No. :  " & _
            mRsTemp!doc_no, 36, "Confirmation"
    End If
End Sub
