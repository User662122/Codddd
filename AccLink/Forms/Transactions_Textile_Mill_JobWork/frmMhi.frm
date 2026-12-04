VERSION 5.00
Begin VB.Form frmMhi
   Caption         =   "frmMhi"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_cl_st
   End
End
Attribute VB_Name = "frmMhi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMhi (Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 9)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub Proc_0079dd60()
    If Not ("" = Trim(ctl_334)) Then
        If Not (0x4fe388 = Trim(ctl_334.Value)) Then
            MsgBox "Item Not Found", 64, "Message"
            txt_314.Text = Format(0, "#####0.000")
            txt_cl_st.Text = Format(mRs!cl_st, "#####0.000")
        End If
    End If
End Sub

Private Sub QueryData_79e7b0()
    If Not ("" = Trim(ctl_334.Value)) Then
        mField_48 = "select tran_date,bt,doc_no,doc_date,tran_qty " & "from itemtrn " & "where itemcode = " & _
            ctl_334.Value & " " & "  and format(tran_date,'yyyymmdd') >= '" & _
            Format(ctl_330.Text, "yyyymmdd") & "' " & "order by tran_date,doc_no"
        Call OpenRecordset(mRsCheck, "select tran_date,bt,doc_no,doc_date,tran_qty " & "from itemtrn " & _
            "where itemcode = " & ctl_334.Value & " " & "  and format(tran_date,'yyyymmdd') >= '" & _
            Format(ctl_330.Text, "yyyymmdd") & "' " & "order by tran_date,doc_no")
        If Not (mRsCheck.RecordCount) Then
            MsgBox "No Data For Inquiry", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_79f8f0()
    mField_48 = "select tran_date,bt,doc_no,doc_date,tran_qty " & "from itemtrn " & "where itemcode = " & _
        ctl_334.Value & " " & "  and bt = 'PU' " & "order by tran_date,doc_no"
    mField_48 = "select a.*,b.refno,b.refdate,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & _
        "  and (a.bt = 'PU' or a.bt = 'MA') " & "order by format(b.refdate,'yyyymmdd'),b.refno"
    mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & _
        "  and a.bt = 'PU' " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & _
        "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_334.Value & " " & _
        "  and a.bt = 'MA' " & "order by 1,2"
    Call OpenRecordset(mRsCheck, "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
        "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & _
        ctl_334.Value & " " & "  and a.bt = 'PU' " & "Union " & _
        "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & _
        "  and a.itemcode = " & ctl_334.Value & " " & "  and a.bt = 'MA' " & "order by 1,2")
    If Not (mRsCheck.RecordCount) Then
        mRsCheck.MoveLast
    End If
    ctl_324.WindowTitle = 1
    ctl_324.Value = "Vch.No"
    ctl_324.Value = "Date"
    ctl_324.Value = "Party"
    ctl_324.Value = "Pur.Qty"
    ctl_324.Value = "Stk.Qty"
    ctl_324.Value = "Basic Rate"
    ctl_324.Value = "TOTAL"
    ctl_324.Value = "GST %"
    ctl_324.Value = 3000
    Do
        ctl_324.WindowTitle = ctl_324.WindowTitle
        ctl_324.Value = mRsCheck!refno
        ctl_324.Value = Format(mRsCheck!refdate, "dd/mm/yy")
        ctl_324.Value = mRsCheck!Name
        ctl_324.Value = mRsCheck!tran_qty
        If Val(txt_cl_st.Text) > mRsCheck!tran_qty Then
            ctl_324.Value = CStr(Val(txt_cl_st.Text))
        Else
            ctl_324.Value = mRsCheck!tran_qty
        End If
        ctl_324.Value = mRsCheck!unit_rate
        ctl_324.Value = mRsCheck!entry_rate
        If mField_4c <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
            End If
        End If
        If mSql <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
                If Not mRsCheck.BOF Then
                    mField_68 = mRsCheck!bt
                End If
                If Not mRsCheck.BOF Then
                    mField_6a = mRsCheck!uom
                End If
            End If
        End If
        If mField_54 <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
                If Not mRsCheck.BOF Then
                    mField_6c = mRsCheck!uom
                End If
            End If
        End If
        ctl_324.Value = mRsCheck!id_no
        ctl_324.Value = CStr(0)
        mRsCheck.MovePrevious
    Loop
    mField_48 = "select a.*,b.refno,b.refdate,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & _
        "  and (a.bt = 'SL' or a.bt = 'ML') " & "order by format(b.refdate,'yyyymmdd'),b.refno"
    mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & _
        "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & _
        "  and (a.bt = 'SL') " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'ML' as Name " & _
        "from ptl a, pth b " & "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'ML') " & _
        "order by 1,2"
    Call OpenRecordset(mRsCheck, "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
        "from ptl a, pth b, accmst c " & "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & _
        ctl_334.Value & " " & "  and (a.bt = 'SL') " & "Union " & _
        "select b.refdate,b.refno,a.*,b.vchdate, 'ML' as Name " & "from ptl a, pth b " & _
        "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'ML') " & "order by 1,2")
    If Not (mRsCheck.RecordCount) Then
        mRsCheck.MoveLast
    End If
    ctl_328.WindowTitle = 1
    ctl_328.Value = "Vch.No"
    ctl_328.Value = "Date"
    ctl_328.Value = "Party"
    ctl_328.Value = "SAL Qty"
    ctl_328.Value = "Basic Rate"
    ctl_328.Value = "TOTAL"
    ctl_328.Value = "GST %"
    ctl_328.Value = 3000
    Do
        ctl_328.WindowTitle = ctl_328.WindowTitle
        ctl_328.Value = mRsCheck!refno
        ctl_328.Value = Format(mRsCheck!refdate, "dd/mm/yy")
        ctl_328.Value = mRsCheck!Name
        If Val(txt_cl_st.Text) > mRsCheck!tran_qty Then
            ctl_328.Value = CStr(Val(txt_cl_st.Text))
        Else
            ctl_328.Value = mRsCheck!tran_qty
        End If
        ctl_328.Value = mRsCheck!tran_qty
        ctl_328.Value = mRsCheck!unit_rate
        ctl_328.Value = mRsCheck!entry_rate
        If mField_4c <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
            End If
        End If
        If mSql <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
                If Not mRsCheck.BOF Then
                    mField_68 = mRsCheck!bt
                End If
                If Not mRsCheck.BOF Then
                    mField_6a = mRsCheck!uom
                End If
            End If
        End If
        If mField_54 <> 0 Then
            mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & _
                mRsCheck!id_no & "' "
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and id_no = '" & mRsCheck!id_no & "' ")
            If Not (mField_44.RecordCount) Then
                mField_44.MoveFirst
                If Not mRsCheck.BOF Then
                    mField_6c = mRsCheck!uom
                End If
            End If
        End If
        ctl_328.Value = mRsCheck!id_no
        ctl_328.Value = CStr(0)
        mRsCheck.MovePrevious
    Loop
End Sub

Private Sub PrintReport_7a6b70()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_48 = "select * from addons " & "where trim(fieldname) = 'SGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'SGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mSql = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'SGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'SGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mSql = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'CGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'CGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_52 = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'CGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'CGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_52 = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'IGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'IGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_54 = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'IGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'IGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_54 = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'GVAT'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'GVAT'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_4c = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'GVAT'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'GVAT'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_4c = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'ADDVAT'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'ADDVAT'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_4e = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'ADD VAT'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'ADD VAT'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_4e = rs_1c!addons
        End If
    End If
    mField_48 = "select * from accmst order by acc_Code"
    Call OpenRecordset(mRsAux, "select * from accmst order by acc_Code")
    mField_48 = "select * from item " & "order by name"
    Call OpenRecordset(mRs, "select * from item " & "order by name")
    ctl_334.ReportFileName = "Itemcode"
End Sub
