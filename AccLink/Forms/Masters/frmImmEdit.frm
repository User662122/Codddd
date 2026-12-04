VERSION 5.00
Begin VB.Form frmImmEdit
   Caption         =   "frmImmEdit"
   Begin VB.ComboBox cbo_op_stock_value
   End
   Begin VB.ComboBox cbo_std_weight
   End
   Begin VB.ComboBox cbo_OPENEXC
   End
   Begin MSComCtl2.DTPicker dtp_item_type
   End
   Begin VB.TextBox txt_uom
   End
   Begin VB.ComboBox cbo_Rate
   End
   Begin VB.ComboBox cbo_pcs
   End
   Begin VB.ComboBox cbo_324
   End
   Begin VB.ComboBox cbo_srate
   End
   Begin VB.ComboBox cbo_prate
   End
   Begin VB.ComboBox cbo_Name
   End
   Begin VB.ComboBox cbo_op_st
   End
   Begin VB.TextBox txt_358
   End
   Begin VB.TextBox txt_35c
   End
   Begin VB.ComboBox cbo_min_lev
   End
   Begin VB.ComboBox cbo_max_lev
   End
   Begin VB.ComboBox cbo_re_order
   End
   Begin VB.ComboBox cbo_36c
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_acc_code_sl
   End
   Begin VB.TextBox txt_unit_code
   End
   Begin VB.ComboBox cbo_380
   End
   Begin VB.TextBox txt_catno
   End
End
Attribute VB_Name = "frmImmEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmImmEdit (Forms/Masters/frmImmEdit.frm)
' SQL/ADO Procs : 18 (Total Procedures in Binary: 48)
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
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_007e2f00()
    If Not ("" = Trim(txt_catno.Value)) Then
        mField_58.MoveFirst
        mField_58.Find "cat_desc = '" & txt_catno.Value & "'"
        If mField_58.EOF Then
            MsgBox "Category Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_007e3270()
    mRsAux.MoveFirst
    cbo_Name.Text = cbo_36c.Value
End Sub

Private Sub Proc_007e35c0()
    mRsAux.MoveFirst
    cbo_Name.Text = cbo_36c.Value
End Sub

Private Sub Proc_007e3ee0()
    If "" = Trim(txt_acc_code.Value) Then
    Else
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & txt_acc_code.Value & "'"
        If mField_44.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_007e4310()
    If "" = Trim(mshf_acc_code_sl.Value) Then
    Else
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & mshf_acc_code_sl.Value & "'"
        If mField_48.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_007e48d0()
    If Not ("" = Trim(txt_unit_code.Value)) Then
        mSql.MoveFirst
        mSql.Find "unit = '" & txt_unit_code.Value & "'"
        If mSql.EOF Then
            MsgBox "Unit Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub PrintReport_7e4c40()
    Dim vVar_34 As Variant
    Dim vVar_44 As Variant
    If gVar_1893248 <> 0 Then
        mField_44.Requery
        txt_acc_code.ReportFileName = "Acc_Code"
        mField_48.Requery
        mshf_acc_code_sl.Value = vVar_44
        mshf_acc_code_sl.ReportFileName = "Acc_Code"
        mshf_acc_code_sl.Value = vVar_34
        mSql.Requery
        txt_unit_code.ReportFileName = "Unit"
        mField_58.Requery
        txt_catno.ReportFileName = "catno"
    End If
End Sub

Private Sub PrintReport_7e5360(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_3c As Variant
    Dim vVar_9c As Variant
    If "CBOPURACC" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_5c = mshf_acc_code_sl.Value
            mField_44.Requery
            txt_acc_code.ReportFileName = "Acc_Code"
            mField_48.Requery
            mshf_acc_code_sl.Value = vVar_9c
            mshf_acc_code_sl.ReportFileName = "Acc_Code"
            Do
                Do
                    mshf_acc_code_sl.Value = vVar_3c
                    If "CBOSALACC" = UCase(New Object) Then
                        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                            mField_5c = txt_acc_code.Value
                            mField_44.Requery
                            txt_acc_code.ReportFileName = "Acc_Code"
                            mField_48.Requery
                            mshf_acc_code_sl.Value = vVar_9c
                            mshf_acc_code_sl.ReportFileName = "Acc_Code"
                        End If
                    End If
                Loop
            Loop
        End If
    End If
    If "CBOUNIT" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection" <> 6 Then
            mSql.Requery
            Do
                txt_unit_code.ReportFileName = "Unit"
                If "CBOCAT" = UCase(0) Then
                    MsgBox "Do You Want To Add New Category Code ?", 36, "Selection"
                    If MsgBox "Do You Want To Add New Category Code ?", 36, "Selection" <> 6 Then
                        mField_58.Requery
                    End If
                End If
            Loop
        End If
    End If
    If pArg2 = 4 Then
        Call Proc_007074d0()
    End If
    If pArg2 = 2 Then
        Call Proc_007074d0()
    End If
End Sub

Private Sub PrintReport_7e7190()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_3c As Variant
    Dim vVar_4c As Variant
    Call Proc_00703b80()
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    mField_5c = "select * from item " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from item " & "order by name", gCon)
    mField_5c = "select * from unitmst order by unit"
    Call OpenRecordsetCon(mSql, "select * from unitmst order by unit", gCon)
    mField_5c = "select * from catmast order by cat_desc"
    Call OpenRecordsetCon(mField_58, "select * from catmast order by cat_desc", gCon)
    mField_5c = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_44, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    txt_acc_code.ReportFileName = "Acc_Code"
    mField_5c = "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name"
    Call OpenRecordsetCon(mField_48, "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name", gCon)
    mshf_acc_code_sl.Value = vVar_4c
    mshf_acc_code_sl.ReportFileName = "Acc_Code"
    mshf_acc_code_sl.Value = vVar_3c
    mField_5c = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_4c, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    mField_68 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    Call Proc_00705630()
    If Not mRsAux.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub QueryData_7e8a30()
    If Not ("" = Trim(cbo_Name)) Then
        If mField_68 = 0x4f52a8 Then
            mField_5c = "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                UCase(cbo_Name) & "'", gCon)
            If mRsCheck.EOF <> mRsCheck Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Do
                If mField_68 = "Edit" Then
                    mField_5c = "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & _
                        "  and itemcode <> " & mRsAux!itemcode
                    Call OpenRecordsetCon(0, "select * from item " & "where ucase(name) = '" & _
                        UCase(cbo_Name) & "' " & "  and itemcode <> " & mRsAux!itemcode, gCon)
                    If rsTemp.EOF <> Me Then
                        MsgBox "Item Name Already Exist In Master", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        End If
    End If
End Sub

Private Sub SaveRecord_7e95b0()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
    mField_5c = "select * from item where itemcode = " & CStr(Val(0))
    Call OpenRecordsetCon(mRsTemp, "select * from item where itemcode = " & CStr(Val(0)), gCon)
    If Not (mRsTemp.RecordCount) Then
        mField_5c = "select max(itemcode) from item"
        Call OpenRecordsetCon(mRsTemp, "select max(itemcode) from item", gCon)
        mRs!no_1 = mRsTemp.Fields(0)
        mRs.Update
    End If
End Sub

Private Sub SaveRecord_7e9f60()
    mRsAux!Name = cbo_Name.Text
    mRsAux!unit_code = txt_unit_code.Value
    mRsAux!prate = Val(cbo_prate.Text)
    mRsAux!srate = Val(cbo_srate.Text)
    mRsAux!re_order = Val(cbo_re_order.Text)
    mRsAux!min_lev = Val(cbo_min_lev.Text)
    mRsAux!max_lev = Val(cbo_max_lev.Text)
    mRsAux!op_st = Val(cbo_op_st.Text)
    mRsAux!cl_st = 0
    mRsAux!acc_code = txt_acc_code.Value
    mRsAux!acc_code_sl = mshf_acc_code_sl.Value
    mRsAux!OPENEXC = Val(cbo_OPENEXC.Text)
    mRsAux!std_weight = Val(cbo_std_weight.Text)
    mRsAux!op_stock_value = Val(cbo_op_stock_value.Text)
    mRsAux!catno = txt_catno.Value
    mRsAux!QtyPcsClStock = Val(cbo_op_st.Text)
    mRsAux!QtyMtrClStock = Val(cbo_324.Text)
    mRsAux!QtyPcsopstock = CStr(Val(cbo_op_st.Text))
    mRsAux!QtyMtropStock = CStr(Val(cbo_324.Text))
    mRsAux!Rate = CStr(Val(cbo_Rate.Text))
    mRsAux!uom = 0x4f0e7c
    mRsAux!pcs = CStr(Val(cbo_pcs.Text))
    mRsAux!item_type = Left(dtp_item_type.Value, 1)
    mRsAux.Update
    mRsAux.Requery
    mRsAux.Find "name = '" & cbo_Name.Text & "'"
End Sub

Private Sub Proc_007eba10()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    Dim vVar_50 As Variant
    Dim vVar_a0 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    mshf_acc_code_sl.Value = vVar_a0
    mField_44.MoveFirst
    mField_44.Find "acc_code = '" & "'"
    mField_48.MoveFirst
    mField_48.Find "acc_code = '" & "'"
    If Not mField_48.EOF Then
        mshf_acc_code_sl.Value = vVar_50
    End If
    txt_35c.Text = Format(0, "########0.000")
    txt_358.Text = Format(0, "########0.000")
    If mField_58.RecordCount > 0 Then
        mField_58.MoveFirst
        mField_58.Find "catno = "
    End If
    cbo_Name.Text = 0
    cbo_op_st.Text = Format(Val(0), "########0.000")
    cbo_min_lev.Text = Format(Val(0), "########0.000")
    cbo_max_lev.Text = Format(Val(0), "########0.000")
    cbo_re_order.Text = Format(Val(0), "########0.000")
    cbo_OPENEXC.Text = Format(Val(0), "########0.00")
    cbo_std_weight.Text = Format(Val(0), "######0.000")
    cbo_srate.Text = Format(Val(0), "########0.00")
    cbo_prate.Text = Format(Val(0), "########0.00")
    cbo_op_stock_value.Text = Format(Val(0), "######0.00")
    cbo_op_st.Text = Format(0, "######0.000")
    cbo_324.Text = Format(0, "######0.000")
    cbo_Rate.Text = Format(0, "######0.00")
    cbo_pcs.Text = Format(0, "#####0.000")
    If IsNull(0) Then
        dtp_item_type.Value = "ITEM"
    Else
        dtp_item_type.Value = IIf(0x502458 = 0, "ITEM", "NARATION")
    End If
    Call Proc_00707b50()
    If mField_58.RecordCount <> 94 Then
    Else
        MsgBox CStr(mField_58.RecordCount) & " :  " & vVar_2c, 48, "Error.."
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmImmEdit", "Proc_007eba10", Err.Number, Err.Description)
End Sub

Private Sub QueryData_7f02d0()
    Dim sVar_14 As String
    Dim vVar_60 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_68 = "Edit"
    mshf_acc_code_sl.Value = vVar_60
    Call Proc_00705630()
    mField_5c = "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode
    Call OpenRecordsetCon(mField_54, "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode, gCon)
    If mField_54.RecordCount > 0 Then
        MsgBox "Item History Exist, You Can't Edit Item ", 64, "Message"
        MsgBox "Do You Want To Edit A/c Relation ? ", 36, "Confirmation"
        If MsgBox "Do You Want To Edit A/c Relation ? ", 36, "Confirmation" <> 7 Then
            mshf_acc_code_sl.Value = vVar_60
        Else
            mshf_acc_code_sl.Value = vVar_60
            mField_64 = 65535
        End If
    End If
    cbo_Name.AddItem mshf_acc_code_sl
End Sub

Private Sub QueryData_7f08b0()
    Dim vVar_80 As Variant
    mField_5c = "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode
    Call OpenRecordsetCon(mField_54, "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode, gCon)
    MsgBox "Item History Exist, You Can't Delete Item Name", 64, "Message"
    If 0 <> "Item History Exist, You Can't Delete Item Name" Then
        MsgBox "Openning Stock Exist Can't Delete", 64, "Message"
    Else
        MsgBox "Do You Want To Delete Current Record " & "Openning Stock Exist Can't Delete" & _
            "Item Name  :  " & vVar_80, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & "Openning Stock Exist Can't Delete" & "Item Name  :  " & vVar_80, 36, "Confirmation" = 7 Then
            Call Proc_00705d30()
            mField_68 = "INQ."
        End If
    End If
End Sub

Private Sub AddRecord_7f11e0()
    Dim sVar_14 As String
    Dim vVar_24 As Variant
    Dim vVar_b4 As Variant
    Dim vVar_f4 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If txt_unit_code.Value <> "" Then
                MsgBox "Empty Unit ... not allowed", 64, "Empty Unit"
                Do
                    Do
                        mField_44.MoveFirst
                        MsgBox "Invalid Account for purchase", 64, "Invalid Account"
                    Loop
                    If "Y" = txt_acc_code!grp_flag Then
                        MsgBox "Purchase account defined as a group", 64, "Restriction"
                    End If
                Loop
            End If
            mField_48.MoveFirst
            MsgBox "Invalid Account for sales ", 64, "Invalid Account"
            If "Y" = mshf_acc_code_sl!grp_flag Then
                MsgBox "Sales account defined as a group", 64, "Restriction"
            End If
            If mField_68 = 0x4f52a8 Then
                mField_5c = "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & _
                    "   or itemcode = " & Val(mField_60)
                Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                    UCase(cbo_Name) & "' " & "   or itemcode = " & Val(mField_60), gCon)
                If Not mRsCheck.EOF Then
                    gCon.BeginTrans
                    mRsAux.AddNew
                    mRsAux!itemcode = Val(mField_60)
                    mRs!no_1 = Val(mField_60)
                    mRs.Update
                    sVar_14 = mField_68
                    mField_68 = "INQ."
                Else
                    MsgBox "Duplicate Name OR Code Found In Master", 64, "Duplicate Entry"
                    cbo_Name.AddItem vVar_f4
                End If
                If mField_68 = "Edit" Then
                    mField_5c = "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & _
                        "  and itemcode <> " & mRsAux!itemcode
                    Call OpenRecordsetCon(mRsCheck, "select * from item " & "where ucase(name) = '" & _
                        UCase(cbo_Name) & "' " & "  and itemcode <> " & mRsAux!itemcode, gCon)
                    If mRsCheck.EOF = mRsCheck Then
                        gCon.BeginTrans
                        MsgBox "Please Run Updation After Complete This Entry For Proper Data Updation", 64, "Run UPDATION"
                        Call Proc_00705630()
                        mshf_acc_code_sl.Value = vVar_b4
                        mField_68 = "INQ."
                        gCon.CommitTrans
                        Call Proc_0070dd40(mRsAux, 0)
                    Else
                        MsgBox "Item Name Already Exist In Master", 64, "Duplicate Entry"
                        cbo_Name.AddItem vVar_24
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_007f2710()
    mField_68 = "INQ."
    mRsAux.MoveFirst
    mField_68 = "INQ."
    mRsAux.MoveLast
End Sub

Private Sub DeleteRecord_7f3e20()
    Dim rs_28 As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim rs_4c As ADODB.Recordset
    Dim rs_54 As ADODB.Recordset
    Dim rs_60 As ADODB.Recordset
    Dim rs_74 As ADODB.Recordset
    Dim vVar_130 As Variant
    Dim vVar_a0 As Variant
    mField_5c = "select * from addons"
    Call OpenRecordset(rs_38, "select * from addons")
    mField_5c = "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no"
    Call OpenRecordset(rs_4c, "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no")
    Do
        mField_5c = "select * from eff " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "  and acc_code = '" & vVar_130 & "' "
        Call OpenRecordset(rs_54, "select * from eff " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "  and acc_code = '" & vVar_130 & "' ")
        mField_5c = "select * from inf " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no"
        Call OpenRecordset(rs_48, "select * from inf " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no")
        mField_5c = "select sum(amount) from PTHL1 " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' "
        Call OpenRecordset(rs_74, "select sum(amount) from PTHL1 " & "where bt = '" & vVar_a0 & "' " & _
            "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' ")
        mField_5c = "select * from pthl " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
            "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no"
        Call OpenRecordset(rs_28, "select * from pthl " & "where bt = '" & vVar_a0 & "' " & _
            "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no")
        Do
            mField_5c = "delete from eff " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & _
                "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
                "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
                "  and acc_code = '" & vVar_130 & "' "
        Loop
    Loop
    mField_5c = "select * from ptl " & "where bt = '" & "' " & "  and id_no = '" & "select * from ptl " & _
        "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & _
        "order by bt,id_no" & "' " & "order by bt,id_no"
    Call OpenRecordset(rs_60, "select * from ptl " & "where bt = '" & "' " & "  and id_no = '" & _
        "select * from ptl " & "where itemcode = " & vVar_a0 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
        "order by bt,id_no")
    Do
        mField_5c = "delete from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from ptl " & _
            "where itemcode = " & vVar_a0 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "  and acc_code = '" & vVar_130 & "' "
    Loop
End Sub
