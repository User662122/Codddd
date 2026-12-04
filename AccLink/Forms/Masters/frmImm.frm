VERSION 5.00
Begin VB.Form frmImm
   Caption         =   "frmImm"
   Begin MSComCtl2.DTPicker dtp_Status
   End
   Begin VB.CommandButton cmd_308
   End
   Begin MSComCtl2.DTPicker dtp_item_type
   End
   Begin VB.CommandButton cmd_318
   End
   Begin VB.TextBox txt_uom
   End
   Begin MSComctlLib.ProgressBar prg_324
   End
   Begin VB.ComboBox cbo_srate
   End
   Begin VB.ComboBox cbo_prate
   End
   Begin VB.TextBox txt_350
   End
   Begin VB.TextBox txt_354
   End
   Begin VB.CheckBox chk_360
   End
   Begin VB.TextBox txt_pcs
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_Rate
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_acc_code_sl
   End
   Begin VB.TextBox txt_vat_per
   End
   Begin VB.TextBox txt_vat_inc_exc
   End
   Begin VB.TextBox txt_vat_per_sl
   End
   Begin VB.TextBox txt_vat_inc_exc_sl
   End
   Begin VB.TextBox txt_unit_code
   End
   Begin VB.TextBox txt_op_st
   End
   Begin VB.TextBox txt_min_lev
   End
   Begin VB.TextBox txt_max_lev
   End
   Begin VB.TextBox txt_re_order
   End
   Begin VB.TextBox txt_OPENEXC
   End
   Begin VB.TextBox txt_std_weight
   End
   Begin VB.TextBox txt_op_stock_value
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_catno
   End
   Begin VB.TextBox txt_hsn_code
   End
   Begin VB.TextBox txt_Description
   End
   Begin VB.TextBox txt_prog_name
   End
End
Attribute VB_Name = "frmImm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmImm (Forms/Masters/frmImm.frm)
' SQL/ADO Procs : 17 (Total Procedures in Binary: 62)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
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
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00f05cd0()
    If Not ("" = Trim(mshf_catno.Value)) Then
        mField_54.MoveFirst
        mField_54.Find "cat_desc = '" & mshf_catno.Value & "'"
        If mField_54.EOF Then
            MsgBox "Category Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00f06320()
    mRsAux.MoveFirst
    mRsAux.Find "name = '" & ctl_35c.Value & "'"
    If mRsAux.EOF Then
        MsgBox "Please Select Item from List", 64, "Message"
    Else
    End If
End Sub

Private Sub Proc_00f06730()
    If Not ("" = Trim(txt_hsn_code.Value)) Then
        mField_58.MoveFirst
        mField_58.Find "hsn_code = '" & txt_hsn_code.Value & "'"
        If mField_4c.EOF Then
            MsgBox "HSN Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00f07030()
    If "" = Trim(txt_acc_code.Value) Then
    Else
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & txt_acc_code.Value & "'"
        If mField_44.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00f07490()
    If "" = Trim(mshf_acc_code_sl.Value) Then
    Else
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & mshf_acc_code_sl.Value & "'"
        If mField_48.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00f07a80()
    If Not ("" = Trim(txt_unit_code.Value)) Then
        mField_4c.MoveFirst
        mField_4c.Find "unit = '" & txt_unit_code.Value & "'"
        If mField_4c.EOF Then
            MsgBox "Unit Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_f08260()
    Dim rs_30 As ADODB.Recordset
    mField_80 = "update comploc set mst_flag = '0'"
    Do
        mField_80 = "select * from comploc " & "where companyno = " & chk_360.Value & " " & _
            "  and location = '" & "'"
        Set rs_30 = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mField_80 = "select * from control"
                Call OpenRecordsetCon(rs_30, "select * from control", gConTarget)
                mField_80 = "select a.*,ucase(name) AS UNAME from item a order by itemcode"
                Call OpenRecordsetCon(mField_64, "select a.*,ucase(name) AS UNAME from item a order by itemcode", gConTarget)
                mField_80 = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", gCon)
                Call OpenRecordsetCon(mField_70, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", gConTarget)
                mField_80 = "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo"
                Call OpenRecordsetCon(mField_74, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", gCon)
                Call OpenRecordsetCon(rs_30, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", gConTarget)
            Loop
        Loop
    Loop
    Call Proc_0070dd40(ctl_304, 0)
End Sub

Private Sub PrintReport_f0c940(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_34 As Variant
    Dim vVar_50 As Variant
    Dim vVar_58 As Variant
    Dim vVar_b0 As Variant
    Dim vVar_b8 As Variant
    If 0x1893170 = vVar_b0 Then
        mField_44.Requery
        txt_acc_code.ReportFileName = "Acc_Code"
        mField_48.Requery
        mshf_acc_code_sl.Value = vVar_b0
        mshf_acc_code_sl.ReportFileName = "Acc_Code"
        mshf_acc_code_sl.Value = vVar_50
        mField_4c.Requery
        txt_unit_code.ReportFileName = "Unit"
        mField_58.Requery
        txt_hsn_code.ReportFileName = "hsn_code"
        mField_80 = mshf_catno.Value
        mField_54.Requery
        mshf_catno.Value = vVar_b0
        mshf_catno.ReportFileName = "catno"
        mshf_catno.Value = vVar_b0
    End If
    If "CBOPURACC" = UCase(mField_54) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_80 = vVar_34.Value
            mField_44.Requery
            mField_48.Requery
            mshf_acc_code_sl.Value = vVar_b8
        Else
            If "CBOSALACC" = UCase(0) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    mField_80 = vVar_34.Value
                    mField_44.Requery
                    mField_48.Requery
                    mshf_acc_code_sl.Value = vVar_b8
                    mshf_acc_code_sl.Value = vVar_58
                Else
                    If "CBOUNIT" = UCase(0) Then
                        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection" <> 6 Then
                            mField_4c.Requery
                        Else
                            MsgBox "Do You Want To Add New HSN Code ?", 36, "Selection"
                            mField_58.Requery
                            MsgBox "Do You Want To Add New Category Code ?", 36, "Selection"
                            mField_54.Requery
                            mshf_catno.Value = vVar_b8
                        End If
                    End If
                    mshf_catno.Value = vVar_b8
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub AddRecord_f0f510()
    Dim rs_30 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_54 As Variant
    Dim vVar_58 As Variant
    Dim vVar_b8 As Variant
    Call Proc_00703b80()
    mField_80 = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_30.EOF Then
            If 0x4f2078 = rs_30!mst_flag Then
            Else
                vVar_54.Value = 0
            End If
            rs_30.MoveNext
        End If
    Loop
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    rs_30.Filter = "prog_name = 'BARCODE'"
    rs_30.Filter = ""
    rs_30.MoveFirst
    rs_30.Find "prog_name = 'IT-AC-IN'"
    If rs_30.EOF Then
        rs_30.AddNew
        rs_30!prog_name = "IT-AC-IN"
        rs_30!Series = 0x4f783c
        rs_30.Update
        rs_30.Requery
        rs_30.MoveFirst
        rs_30.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = rs_30!Series Then
    Else
        mField_88 = 65535
    End If
    mField_80 = "update item set status = 1 where status is null"
    gCon.Execute "update item set status = 1 where status is null"
    mField_80 = "select * from item " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from item " & "order by name", gCon)
    mField_80 = "select * from unitmst order by unit"
    Call OpenRecordsetCon(mField_4c, "select * from unitmst order by unit", gCon)
    mField_80 = "select * from taxmast order by hsn_code"
    Call OpenRecordsetCon(mField_58, "select * from taxmast order by hsn_code", gCon)
    mField_80 = "select * from catmast order by cat_desc"
    Call OpenRecordsetCon(mField_54, "select * from catmast order by cat_desc", gCon)
    mshf_catno.Value = vVar_b8
    mshf_catno.ReportFileName = "catno"
    mField_80 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_44, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    txt_acc_code.ReportFileName = "Acc_Code"
    mField_80 = "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name"
    Call OpenRecordsetCon(mField_48, "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name", gCon)
    mshf_acc_code_sl.Value = vVar_b8
    mshf_acc_code_sl.ReportFileName = "Acc_Code"
    mshf_acc_code_sl.Value = vVar_58
    mField_94 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    Call Proc_00705630()
    mshf_acc_code_sl.Value = vVar_b8
    If Not mRsAux.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub QueryData_f12f80()
    If Not ("" = Trim(txt_Name.Text)) Then
        If mField_94 = 0x4f52a8 Then
            mField_80 = "select * from item " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "'", gCon)
            If mRsCheck.EOF Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
        End If
        If mField_94 = "Edit" Then
            mField_80 = "select * from item " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                "  and itemcode <> " & mRsAux!itemcode
            Call OpenRecordsetCon(0, "select * from item " & "where ucase(name) = '" & UCase(txt_Name.Text) & _
                "' " & "  and itemcode <> " & mRsAux!itemcode, gCon)
            If rsTemp.EOF Then
                MsgBox "Item Name Already Exist In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
End Sub

Private Sub SaveRecord_f13a90()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
    mField_80 = "select * from item where itemcode = " & CStr(Val(0))
    Call OpenRecordsetCon(mRsTemp, "select * from item where itemcode = " & CStr(Val(0)), gCon)
    If Not (mRsTemp.RecordCount) Then
        mField_80 = "select max(itemcode) from item"
        Call OpenRecordsetCon(mRsTemp, "select max(itemcode) from item", gCon)
        mRs!no_1 = mRsTemp.Fields(0)
        mRs.Update
    End If
End Sub

Private Sub SaveRecord_f14470()
    mRsAux!Name = txt_Name.Text
    mRsAux!unit_code = txt_unit_code.Value
    mRsAux!hsn_code = txt_hsn_code.Value
    mRsAux!prate = Val(cbo_prate.Text)
    mRsAux!srate = Val(cbo_srate.Text)
    mRsAux!re_order = Val(txt_re_order.Text)
    mRsAux!min_lev = Val(txt_min_lev.Text)
    mRsAux!max_lev = Val(txt_max_lev.Text)
    mRsAux!op_st = Val(txt_op_st.Text)
    If mField_94 = 0x4f52a8 Then
        mRsAux!cl_st = 0
    End If
    If mField_88 <> 0 Then
        mRsAux!acc_code = txt_acc_code.Value
        mRsAux!acc_code_sl = mshf_acc_code_sl.Value
    End If
    mRsAux!OPENEXC = Val(txt_OPENEXC.Text)
    mRsAux!std_weight = Val(txt_std_weight.Text)
    mRsAux!op_stock_value = Val(txt_op_stock_value.Text)
    mRsAux!catno = Val(mshf_catno.Value)
    mRsAux!QtyPcsClStock = Val(txt_op_st.Text)
    mRsAux!QtyMtrClStock = Val(ctl_394.Text)
    mRsAux!QtyPcsopstock = CStr(Val(txt_op_st.Text))
    mRsAux!QtyMtropStock = CStr(Val(ctl_394.Text))
    mRsAux!Rate = CStr(Val(txt_Rate.Text))
    mRsAux!uom = 0x4f0e7c
    mRsAux!pcs = CStr(Val(txt_pcs.Text))
    mRsAux!vat_per = CStr(Val(txt_vat_per.Text))
    mRsAux!vat_inc_exc = txt_vat_inc_exc.Text
    mRsAux!vat_per_sl = CStr(Val(txt_vat_per_sl.Text))
    mRsAux!vat_inc_exc_sl = txt_vat_inc_exc_sl.Text
    mRsAux!item_type = Left(dtp_item_type.Value, 1)
    mRsAux!Description = txt_Description.Text
    mRsAux!barcode = txt_prog_name.Text
    If dtp_Status.Value <> "TRUE" Then
    Else
        mRsAux!Status = 0
    End If
    mRsAux.Update
    mRsAux.Requery
    mRsAux.Find "name = '" & txt_Name.Text & "'"
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_5c As Variant
    Dim vVar_6c As Variant
    Dim vVar_ac As Variant
    Dim vVar_f4 As Variant
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    mshf_acc_code_sl.Value = vVar_ac
    mField_44.MoveFirst
    mField_44.Find "acc_code = '" & "'"
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    If Not mField_48.EOF Then
        mshf_acc_code_sl.Value = vVar_5c
    End If
    txt_354.Text = Format(0, "########0.000")
    txt_350.Text = Format(0, "########0.000")
    If mField_54.RecordCount > 0 Then
        mField_54.MoveFirst
        mField_54.Find "catno = "
    End If
    cbo_srate.Text = Format(Val(0), "########0.00")
    cbo_prate.Text = Format(Val(0), "########0.00")
    If IsNull(0) Then
        dtp_item_type.Value = vVar_6c
    Else
        dtp_item_type.Value = IIf(0x502458 = 0, "ITEM", "NARATION")
    End If
    If Not mField_54.EOF Then
        mshf_catno.Value = vVar_f4
    Else
        mshf_catno.Value = vVar_ac
    End If
    dtp_Status.Value = vVar_ac
    dtp_Status.Value = "TRUE"
    Call Proc_00707b50()
    If mField_54.RecordCount <> 94 Then
    Else
        sVar_34 = "Data Assign"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_f1c010()
    Dim sVar_14 As String
    Dim vVar_64 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_94 = "Edit"
    mshf_acc_code_sl.Value = vVar_64
    Call Proc_00705630()
    mField_80 = "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode
    Call OpenRecordsetCon(mSql, "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode, gCon)
    If mSql.RecordCount > 0 Then
        mshf_acc_code_sl.Value = vVar_64
    End If
End Sub

Private Sub QueryData_f1c460()
    Dim vVar_94 As Variant
    mField_80 = "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode
    Call OpenRecordsetCon(mSql, "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode, gCon)
    MsgBox "Item History Exist, You Can't Delete Item Name", 64, "Message"
    If 0 <> "Item History Exist, You Can't Delete Item Name" Then
        MsgBox "Openning Stock Exist Can't Delete", 64, "Message"
    Else
        MsgBox "Do You Want To Delete Current Record " & "Openning Stock Exist Can't Delete" & _
            "Item Name  :  " & vVar_94, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & "Openning Stock Exist Can't Delete" & "Item Name  :  " & vVar_94, 36, "Confirmation" = 7 Then
            Call Proc_00705d30()
            mField_94 = "INQ."
        End If
    End If
End Sub

Private Sub AddRecord_f1ce20()
    Dim vVar_30 As Variant
    Dim vVar_d4 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If txt_unit_code.Value <> "" Then
                MsgBox "Empty Unit ... not allowed", 64, "Empty Unit"
            Else
                If mField_88 = -1 Then
                    mField_44.MoveFirst
                    MsgBox "Invalid Account for purchase", 64, "Invalid Account"
                    If "Y" = txt_acc_code!grp_flag Then
                        MsgBox "Purchase account defined as a group", 64, "Restriction"
                    Else
                        mField_48.MoveFirst
                        MsgBox "Invalid Account for sales ", 64, "Invalid Account"
                        If "Y" = mshf_acc_code_sl!grp_flag Then
                            MsgBox "Sales account defined as a group", 64, "Restriction"
                        Else
                            mField_80 = "select * from item " & "where ucase(name) = '" & _
                                UCase(txt_Name.Text) & "' " & "   or itemcode = " & Val(mField_84)
                            Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                                UCase(txt_Name.Text) & "' " & "   or itemcode = " & Val(mField_84), gCon)
                            gCon.BeginTrans
                            mRsAux.AddNew
                            mRsAux!itemcode = Val(mField_84)
                            mRs!no_1 = Val(mField_84)
                            mRs.Update
                            mField_90 = mField_94
                            mField_94 = "INQ."
                            MsgBox "Duplicate Name OR Code Found In Master", 64, "Duplicate Entry"
                            mField_80 = "select * from item " & "where ucase(name) = '" & _
                                UCase(vVar_30.Value) & "' " & "  and itemcode <> " & mRsAux!itemcode
                            Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                                UCase(vVar_30.Value) & "' " & "  and itemcode <> " & mRsAux!itemcode, gCon)
                            gCon.BeginTrans
                            mField_90 = "INQ."
                            Call Proc_00705630()
                            mshf_acc_code_sl.Value = vVar_d4
                            mField_94 = "INQ."
                            gCon.CommitTrans
                            Call Proc_0070dd40(txt_Name, 0)
                            Call Proc_00717960()
                            MsgBox "Item Name Already Exist In Master", 64, "Duplicate Entry"
                        End If
                    End If
                End If
            End If
            Call Proc_0070dd40(txt_Name, 0)
        End If
    End If
End Sub

Private Sub Proc_00f1e410()
    mField_94 = "INQ."
    mRsAux.MoveFirst
    mField_94 = "INQ."
    mRsAux.MoveLast
End Sub
