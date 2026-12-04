VERSION 5.00
Begin VB.Form frmChe
   Caption         =   "frmChe"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.Label lbl_314
   End
   Begin VB.TextBox txt_324
   End
   Begin VB.TextBox txt_328
   End
   Begin VB.TextBox txt_32c
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.CommandButton cmd_340
   End
   Begin VB.ComboBox cbo_344
   End
   Begin VB.ComboBox cbo_Rec_Qty
   End
   Begin VB.ComboBox cbo_tran_qty
   End
   Begin VB.ComboBox cbo_Rec_Qty_350
   End
   Begin VB.ComboBox cbo_Naration
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_cl_bal
   End
   Begin VB.TextBox txt_cl_st
   End
   Begin MSComctlLib.ProgressBar prg_378
   End
   Begin Crystal.CrystalReport CrystalReport_38c
   End
   Begin Crystal.CrystalReport CrystalReport_390
   End
   Begin Crystal.CrystalReport CrystalReport_394
   End
   Begin Crystal.CrystalReport CrystalReport_398
   End
   Begin VB.TextBox txt_new_bal
   End
   Begin Crystal.CrystalReport CrystalReport_3a0
   End
End
Attribute VB_Name = "frmChe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmChe (Forms/Transactions_Banking_JV_Cash/frmChe.frm)
' SQL/ADO Procs : 27 (Total Procedures in Binary: 49)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_1e8 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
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
Private mField_8 As Variant
Private mField_80 As Variant
Private mField_82 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8a As Variant
Private mField_8c As Variant
Private mField_8e As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_ae As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_ba As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_013ffbd0()
    If Not ("" = Trim(CrystalReport_394.Value)) Then
        mField_48.MoveFirst
        mField_48.Find "unit = '" & CrystalReport_398.Value & "'"
        If mField_48.EOF Then
            MsgBox "Unit Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_13fff40()
    Dim sSqlQuery As String
    Call OpenRecordset(mField_68, gSql)
    sSqlQuery = "select a.chno,a.chdate,b.name,a.status "
    sSqlQuery = "where a.acc_code = b.acc_code "
    sSqlQuery = "order by chno,format(chdate,'yyyymmdd')"
End Sub

Private Sub DeleteRecord_14009a0()
    Dim rs_1c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_24 As String
    Dim sVar_30 As String
    Call OpenRecordset(rs_1c, gSql)
    sVar_24 = 0x568980
    Call OpenRecordset(mField_64, gSql)
    CrystalReport_3a0.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_3a0.ReportFileName = App.Path & "\Reports\CH2New.rpt"
    CrystalReport_3a0.Value = gConStr
    CrystalReport_3a0.UserName = "admin"
    CrystalReport_3a0.Password = App.Path & "\Reports\CH2New.rpt" & gDbPassword
    CrystalReport_3a0.Value = "mCompName    =  '" & gCompName & "'"
    CrystalReport_3a0.Value = "mCompAdr1 =  '" & gCompAdr1 & "'"
    CrystalReport_3a0.Value = "mCompAdr2 =  '" & gCompAdr2 & "'"
    CrystalReport_3a0.Value = "mCompAdr3 =  '" & gCompAdr3 & "'"
    CrystalReport_3a0.Value = "mCompcity =  '" & gCompCity & "'"
    CrystalReport_3a0.Value = "mComphone =  '" & rs_1c!phone_no & "'"
    CrystalReport_3a0.Value = "mCompincode =  '" & rs_1c!Pin & "'"
    CrystalReport_3a0.SelectionFormula = "{CHH.CHNO} >= '" & CrystalReport1.Text & "' " & _
        " and {CHH.CHNO} <= '" & CrystalReport1.Text & "' " & " and {CHH.CH_BT} = '" & mField_b0 & "'"
    sVar_30 = 0x4fb0a0
    Call Proc_007171b0()
    CrystalReport_3a0.Action = 1
    sSqlQuery = "select * from company"
    sSqlQuery = "delete from tempchallan2"
    sSqlQuery = "select * from tempchallan2"
End Sub

Private Sub Proc_01403640()
    Dim vVar_24 As Variant
    If mField_68.RecordCount > 0 Then
        mField_4c.MoveFirst
        mField_4c.Find "chno = '" & vVar_24 & "'"
        If mField_4c.EOF = -1 Then
            MsgBox "Invalid Challan No ", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub Proc_01403d10()
    If mField_84 <> "INQ." Then
        txt_324.Text = CStr(0)
        txt_328.Text = CStr(0)
        txt_32c.Text = CStr(0)
        Do
            If ctl_384.Value <> txt_330.Text Then
                ctl_384.Value = "C"
            End If
        Loop
        Do
            If 1 <= 0 Then
                ctl_384.WindowTitle = ctl_384.WindowTitle
                ctl_384.Value = ctl_388.Value
                txt_324.Text = Format(Val(ctl_388.Value), "###0.000")
                txt_328.Text = Format(Val(ctl_388.Value), "###0.000")
                txt_32c.Text = Format(Val(ctl_388.Value), "###0.000")
            End If
        Loop
    End If
    txt_338.Text = Format(Val(txt_328.Text), "###0.000")
    cbo_Rec_Qty.Text = txt_324.Text
    cbo_Rec_Qty.AddItem Val(txt_324.Text)
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_38 As String
    Dim vVar_44 As Variant
    Dim vVar_bc As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If 0x1893150 = 10 Then
        If "CBOITEM" = UCase("") Then
            mRsTemp.MoveFirst
            mRsTemp.Find "name = '" & CrystalReport_394.Value & "'"
            mRsCheck.MoveFirst
            mRsCheck.Find "acc_code = '" & vVar_44 & "'"
        End If
        Call Proc_00708900()
    End If
    If 0x1893170 = 9 Then
        mRsCheck.Requery
        CrystalReport_38c.Value = vVar_bc
        CrystalReport_38c.ReportFileName = "acc_code"
        mField_48.Requery
        CrystalReport_398.Value = vVar_bc
        CrystalReport_398.ReportFileName = "Unit"
        mRsTemp.Requery
        CrystalReport_394.Value = vVar_bc
        CrystalReport_394.ReportFileName = "Itemcode"
        mField_44.Requery
        CrystalReport_390.Value = vVar_bc
        CrystalReport_390.ReportFileName = "Agentcode"
    Else
        If Me = gVar_1893180 Then
            If "CBOBOOKAC" = UCase(New Object) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    Call Proc_00708900()
                Else
                    If "CBOUNIT" = UCase(CrystalReport_38c.Value) Then
                        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection" <> 6 Then
                            mField_48.Requery
                            CrystalReport_398.Value = vVar_bc
                            CrystalReport_398.ReportFileName = "Unit"
                        Else
                            mField_82 = 65535
                            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                            Call Proc_00708900()
                            mRsTemp.Requery
                            CrystalReport_394.Value = vVar_bc
                            CrystalReport_394.ReportFileName = "Itemcode"
                            MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
                            mField_44.Requery
                            CrystalReport_390.Value = vVar_bc
                            CrystalReport_390.ReportFileName = "Agentcode"
                            sVar_38 = "Form_KeyDown"
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Form_Load_1408490()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_18 As String
    Dim vVar_6c As Variant
    Call Proc_00703b80()
    If gDefaultTranType = "Challan(V)" Then
        mField_b0 = 0x568a40
    Else
        mField_b0 = "+"
    End If
    mField_c8 = 0x51214c
    mField_78 = gDefaultTranType
    mField_ba = 65535
    sVar_18 = "Challan"
    Call CheckUserFormRights()
    Set rs_24 = New ADODB.Recordset
    rs_24.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_24.RecordCount) Then
        MsgBox "Please Contect EDP with Tran-Type Table", 64, "Message"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    rs_24.MoveFirst
    rs_24.Find "prog_name = 'CHLN'"
    If rs_24.EOF Then
        rs_24.AddNew
        rs_24!prog_name = "CHLN"
        rs_24!Series = ""
        rs_24!no_1 = 0
        rs_24.Update
        rs_24.Requery
        rs_24.MoveFirst
        rs_24.Find "prog_name = 'CHLN'"
    End If
    mField_b4 = Trim(rs_24!Series)
    Call OpenRecordset(mField_60, gSql)
    Set rs_24 = New ADODB.Recordset
    rs_24.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    CrystalReport_38c.Value = vVar_6c
    CrystalReport_38c.ReportFileName = "acc_code"
    CrystalReport_38c.Value = vVar_6c
    ctl_380.ReportFileName = "Acc_code"
    Call OpenRecordsetCon(mRsTemp, gSql, gCon)
    CrystalReport_394.Value = vVar_6c
    CrystalReport_394.ReportFileName = "Itemcode"
    CrystalReport_394.Value = vVar_6c
    Call OpenRecordsetCon(mField_44, gSql, gCon)
    CrystalReport_390.Value = vVar_6c
    CrystalReport_390.ReportFileName = "Agentcode"
    Call OpenRecordsetCon(mField_48, gSql, gCon)
    CrystalReport_398.Value = vVar_6c
    Set rs_24 = New ADODB.Recordset
    rs_24.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    mField_84 = "INQ."
    Call Proc_00705630()
    If Not rs_24.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_8c = 65535
    sSqlQuery = "select * from trantype "
    sSqlQuery = "where bt = '"
    sSqlQuery = "select * from control"
    sSqlQuery = "select * from itemtrn "
    sSqlQuery = "Select * from accmst "
    sSqlQuery = "where grp_flag <> 'Y' "
    sSqlQuery = "order by name"
    sSqlQuery = "select * from item order by name"
    sSqlQuery = "select * from agentmst order by name"
    sSqlQuery = "select * from unitmst order by Unit"
    sSqlQuery = "Select * from CHH "
    sSqlQuery = "where ch_bt = '"
    sSqlQuery = "order by chno"
End Sub

Private Sub Proc_01409cc0()
    txt_new_bal.WindowTitle = 1
    Do
        txt_new_bal.Value = 0.Text
    Loop
    txt_new_bal.Value = "Narration"
    txt_new_bal.Value = "ITEM CODE"
    txt_new_bal.Value = "PO.Vch.No"
    txt_new_bal.Value = "PO.Line.NO"
    txt_new_bal.Value = 0
    txt_new_bal.Value = 1200
    txt_new_bal.Value = 0
    ctl_388.WindowTitle = 1
    ctl_388.Value = 0x543560
    ctl_388.Value = "Meters"
    ctl_388.Value = "Weigki Kgs"
    ctl_388.Value = "Wgt. Veri."
    ctl_388.Value = "Item-Line"
    ctl_388.Value = "Weight/Mtr"
    ctl_388.Value = 300
    ctl_388.Value = 1200
    ctl_388.Value = 0
End Sub

Private Sub QueryData_140aad0()
    Dim sSqlQuery As String
    Dim sVar_28 As String
    Dim vVar_138 As Variant
    Dim vVar_68 As Variant
    ctl_384.WindowTitle = 0
    If mField_4c.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    If mField_4c.EOF Then
        Call Proc_00707b50()
    End If
    mField_84 = "INQ."
    mRsCheck.MoveFirst
    If Not mField_4c.BOF Then
        CrystalReport_38c.Value = vVar_68
        txt_cl_bal.Text = Format(mRsCheck!cl_bal, "#######0.00")
    End If
    CrystalReport1.Text = mField_4c!chno
    cbo_Naration.Text = mField_4c!Naration
    If mField_44.RecordCount > 0 Then
        If -840 <> 0 Then
            mField_44.MoveFirst
            mField_44.Find "agentcode = " & mField_4c!agentcode
        End If
    End If
    CrystalReport_390.Value = vVar_138
    If Not mField_44.EOF Then
        CrystalReport_390.Value = vVar_68
    End If
    Call OpenRecordsetCon(mField_5c, gSql, gCon)
    ctl_384.WindowTitle = 0
    ctl_384.WindowTitle = 1
    ctl_388.WindowTitle = 1
    ctl_388.Value = 0x543560
    ctl_388.Value = "Meters"
    ctl_388.Value = "Weigki Kgs"
    ctl_388.Value = "Wgt. Veri."
    ctl_388.Value = "Item-Line"
    ctl_388.Value = "Weight/Mtr"
    ctl_388.Value = 300
    ctl_388.Value = 1200
    ctl_388.Value = 0
    Do
        If Not mField_5c.EOF Then
            If 1 <= mField_5c!Line_No Then
                ctl_388.WindowTitle = ctl_388.WindowTitle
                ctl_388.Value = Format(mField_90, "JV")
                ctl_388.Value = Format(mField_5c!mtrs, "####0.00")
                ctl_388.Value = Format(mField_5c!Weight, "####0.000")
                ctl_388.Value = Format(mField_5c!Wgt_ver, "####0.000")
            End If
            ctl_384.WindowTitle = ctl_384.WindowTitle
            ctl_384.Value = Format(mField_90, "JV")
            ctl_384.Value = Format(mField_5c!mtrs, "####0.00")
            ctl_384.Value = Format(mField_5c!Weight, "####0.000")
            ctl_384.Value = Format(mField_5c!Wgt_ver, "####0.000")
            ctl_384.Value = mField_5c!Line_No
            If 0 > mField_5c!mtrs Then
                ctl_384.Value = Format((mField_5c!Weight / mField_5c!mtrs), "###0.000")
            End If
            mField_5c.MoveNext
        End If
    Loop
    Call OpenRecordsetCon(mField_58, gSql, gCon)
    Do
        If Not mField_58.EOF Then
            txt_new_bal.WindowTitle = 0
            txt_new_bal.Value = mField_58!Name
            txt_new_bal.Value = mField_58!UNIT
            txt_new_bal.Value = Format(mField_58!pcs, "#####0.000")
            txt_new_bal.Value = Format(mField_58!tran_nos, "#####0.000")
            txt_new_bal.Value = Format(mField_58!tran_qty, "#####0.000")
            txt_new_bal.Value = mField_58!Naration
            txt_new_bal.Value = mField_58!itemcode
            txt_new_bal.Value = mField_58!po_vchno
            txt_new_bal.Value = CStr(Val(mField_58!po_line_no))
            mField_58.MoveNext
        End If
    Loop
    Call Proc_00707b50()
    sSqlQuery = "select *  from CHTAKA "
    sSqlQuery = "where chno = '"
    sSqlQuery = "order by line_no,line"
    sSqlQuery = "select a.*,b.name from CHL a, item b "
    sSqlQuery = "where a.chno = '"
    sSqlQuery = "order by line_no"
End Sub

Private Sub Proc_0140f410()
    Dim vVar_1c As Variant
    Call Proc_00705d30()
    txt_new_bal.WindowTitle = 1
    CrystalReport_394.Value = vVar_1c
End Sub

Private Sub Proc_0140f520()
    mField_84 = "INQ."
    mField_4c.MoveFirst
    mField_84 = "INQ."
    mField_4c.MoveLast
    mField_84 = "INQ."
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_3c As Variant
    Dim vVar_a8 As Variant
    If mRsCheck.RecordCount <= 0 Then
        MsgBox "Please Define Party type In A/c Master", 64, "No Party Define"
    Else
        If mRsTemp.RecordCount <= 0 Then
            MsgBox "No Item Data Define" & "Please Define Party type In A/c Master" & _
                "First Define Item Data", 64, "Message"
            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                mRsTemp.Requery
                CrystalReport_394.Value = vVar_a8
                CrystalReport_394.ReportFileName = "Itemcode"
            Else
                sVar_24 = "00011000001"
                Call Proc_00706fc0()
                CrystalReport_38c.Value = vVar_a8
                CrystalReport1.Text = Format((0 + 1), "########0")
                CrystalReport1.Text = Trim(CrystalReport1)
                If Len(CrystalReport1.Text) <> 9 Then
                    CrystalReport1.Text = CrystalReport1 & CrystalReport1.Text
                End If
                ctl_384.WindowTitle = 0
                Me = 0x4f52a8
                Call Proc_00705630()
                CrystalReport1.AddItem vVar_3c
                sVar_30 = "Add_Pro"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01410a50()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_84 = "INQ."
    Call Proc_00705630()
    mField_8c = 65535
    Call Proc_0070dd40(ctl_33c, 0)
End Sub

Private Sub QueryData_1410be0()
    Dim sSqlQuery As String
    Dim vVar_60 As Variant
    Dim vVar_70 As Variant
    Dim vVar_90 As Variant
    If mField_ba <> 0 Then
        If mField_88 = 0 Then
            mField_bc = Me
            mField_c0 = ""
            mField_90 = 1
        End If
        mField_c0 = CrystalReport_38c.Value
        If CrystalReport_38c.Value <> "" Then
            mField_c4 = New Object
            Call OpenRecordset(mField_70, gSql)
            Call OpenRecordset(mField_74, gSql)
            If Not (mField_70.RecordCount) Then
                MsgBox "Invalid Challan No / Line", 64, "Message"
            Else
                mRsTemp.MoveFirst
                mRsTemp.Find "itemcode = " & mField_74!itemcode
                CrystalReport_394.Value = vVar_70
                CrystalReport_394.Value = vVar_60
                CrystalReport_398.Value = vVar_70
                cbo_Rec_Qty_350.Text = (mField_74!tran_nos - mField_74!Rec_Qty)
                cbo_Rec_Qty.Text = (mField_74!tran_qty - mField_74!Rec_Qty)
                cbo_tran_qty.Text = CStr(Val(mField_74!tran_qty))
                CrystalReport_394.Value = vVar_90
            End If
        End If
    End If
    sSqlQuery = "select * from pth_po "
    sSqlQuery = "where vchno = '"
    sSqlQuery = "select * from ptl_po "
End Sub

Private Sub Proc_01412a20()
    Dim vVar_40 As Variant
    Dim vVar_70 As Variant
    If Not ("" = Trim(CrystalReport_394.Value)) Then
        If mField_84 = "INQ." Then
            CrystalReport_394.Value = vVar_70
        Else
            mRsTemp.MoveFirst
            MsgBox "Item Not Found In Master", 64, "Message"
            If mField_88 <> 1 Then
                CrystalReport_398.Value = vVar_40
                cbo_tran_qty.Text = mRsTemp!pcs
            End If
            txt_cl_st.Text = Format(mRsTemp!cl_st, "######0.000")
        End If
    End If
End Sub

Private Sub Proc_01413230()
    MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?"
    If MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?" <> 6 Then
        mField_4c.MoveFirst
        mField_4c.Find "chno = '" & "'"
        If mField_4c.EOF = -1 Then
            MsgBox "Invalid Challan No", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub Proc_014136a0()
    If mField_ac = txt_new_bal.Value Then
        mField_ac = Me
        ctl_388.WindowTitle = 1
        ctl_388.Value = 0x543560
        ctl_388.Value = "Meters"
        ctl_388.Value = "Weigki Kgs"
        ctl_388.Value = "Wgt. Veri."
        ctl_388.Value = "Item-Line"
        ctl_388.Value = "Weight/Mtr"
        ctl_388.Value = 300
        ctl_388.Value = 1200
        ctl_388.Value = 0
        If ctl_384.WindowTitle <> 1 Then
            Do
                If mField_a8 <= 0 Then
                    If ctl_384.Value <> "C" Then
                        ctl_388.WindowTitle = ctl_388.WindowTitle
                        ctl_388.Value = ctl_384.Value
                    End If
                End If
            Loop
        End If
    End If
End Sub

Public Sub msfLine_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_84 = "INQ." Then
    Else
        cbo_Rec_Qty.AddItem Me
        If txt_new_bal.Value <> 1 Then
        Else
            If mField_88 = 1 Then
            Else
                mField_88 = 1
                mField_8a = txt_new_bal
                If "" = Trim(txt_new_bal.Value) Then
                Else
                    CrystalReport_394.Value = vVar_68
                    CrystalReport_398.Value = vVar_68
                    cbo_Rec_Qty.Text = txt_new_bal.Value
                    cbo_Rec_Qty_350.Text = txt_new_bal.Value
                    cbo_tran_qty.Text = txt_new_bal.Value
                    cbo_344.Text = txt_new_bal.Value
                End If
                sVar_44 = "msfLine_DblClick"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01415ba0(ByRef pArg1 As Variant)
    Dim vVar_64 As Variant
    If mField_84 <> "INQ." Then
        If CrystalReport_394 = 27 Then
            Call Proc_0070dd40(ctl_33c, 4)
        Else
            If pArg1 <> 46 Then
                MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
                If MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?" <> 6 Then
                    MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
                    Do
                        If Me <= Me Then
                            txt_new_bal.Value = txt_new_bal.Value
                        End If
                    Loop
                End If
                txt_new_bal.WindowTitle = 1
            End If
            CrystalReport_394.Value = vVar_64
            CrystalReport_398.Value = vVar_64
            cbo_Rec_Qty.Text = ""
            cbo_Rec_Qty_350.Text = ""
            cbo_tran_qty.Text = ""
            cbo_344.Text = ""
        End If
    End If
End Sub

Public Sub msfTaka_KeyDown(ByRef pArg1 As Variant)
    Dim sVar_34 As String
    If ctl_388.Value <> 2 Then
        ctl_388.Value = Format(Val(ctl_388.Value), "####0.000")
        ctl_388.Value = CStr(0)
        ctl_388.Value = Format(Val(ctl_388.Value), "###0.000")
        ctl_388.Value = CStr(0)
    End If
    If pArg1 = 13 Then
        If ctl_388.Value <> 2 Then
            If ctl_388.Value <> ctl_388.WindowTitle Then
            Else
                txt_324.Text = CStr(0)
                txt_328.Text = CStr(0)
                txt_32c.Text = CStr(0)
                Do
                    txt_324.Text = Format(Val(txt_324.Text), "###0.000")
                    txt_328.Text = Format(Val(txt_328.Text), "###0.000")
                    txt_32c.Text = Format(Val(txt_32c.Text), "###0.000")
                Loop
                txt_338.Text = Format(Val(txt_328.Text), "###0.000")
                sVar_34 = "msfTaka_KeyDown"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub AddRecord_141b290()
    Dim sSqlQuery As String
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        CrystalReport1.Text = Trim(Format((mRsAux!no_1 + 1), "#########0"))
        CrystalReport1.Text = Trim(CrystalReport1) & mField_b4
        CrystalReport1.Text = CrystalReport1 & Trim(CrystalReport1)
    Else
        Call OpenRecordsetCon(mField_6c, gSql, gCon)
        If Not (mField_6c.RecordCount) Then
            mField_6c.AddNew
            mField_6c!bt = mRsAux!bt
            mField_6c!tran_type = mRsAux!tran_type
            mField_6c!ser_val = Format(cbo_300.Text, "yyyymm")
            mField_6c!no_1 = 0
            mField_6c.Update
        End If
        Call OpenRecordsetCon(mField_6c, gSql, gCon)
        If Not (mField_6c.RecordCount) Then
            mField_6c.AddNew
            mField_6c!bt = mRsAux!bt
            mField_6c!tran_type = mRsAux!tran_type
            mField_6c!ser_val = Format(ctl_360.Text, "yymmdd")
            mField_6c!no_1 = 0
            mField_6c.Update
        End If
    End If
    sSqlQuery = "select * from trantypeser "
    sSqlQuery = "where bt = '"
End Sub

Public Sub txtNos_LostFocus()
    Dim sSqlQuery As String
    Dim sVar_34 As String
    Dim vVar_58 As Variant
    Dim vVar_68 As Variant
    txt_334.Text = CStr(mField_94)
    txt_330.Text = CStr(txt_new_bal.WindowTitle)
    ctl_388.Value = 0x543560
    ctl_388.Value = "Meters"
    ctl_388.Value = "Weigki Kgs"
    ctl_388.Value = "Wgt. Veri."
    ctl_388.Value = "Item-Line"
    ctl_388.Value = "Weight/Mtr"
    ctl_388.Value = 300
    ctl_388.Value = 1200
    ctl_388.Value = 0
    ctl_388.WindowTitle = 0
    Do
        If ctl_388 <= ctl_388 Then
            ctl_388.Value = Format(ctl_388, "JV")
            ctl_388.Value = CStr(0)
            ctl_388.Value = txt_330.Text
        End If
    Loop
    Call OpenRecordsetCon(0, gSql, gCon)
    Do
        If Not mField_5c.EOF Then
            If mField_5c <> ctl_388.WindowTitle Then
                ctl_388.Value = Format(txt_330, "####0.00")
                ctl_388.Value = Format(0, "####0.000")
                ctl_388.Value = Format(Val(ctl_388.Value), "####0.000")
                If 0 > 0 Then
                    ctl_388.Value = Format((0 / vVar_58), "###0.000")
                End If
            End If
            mField_5c.MoveNext
        End If
    Loop
    txt_330.Text = CStr(txt_new_bal.Value)
    Call OpenRecordsetCon(0, gSql, gCon)
    ctl_388.Value = 0x543560
    ctl_388.Value = "Meters"
    ctl_388.Value = "Weigki Kgs"
    ctl_388.Value = "Wgt. Veri."
    ctl_388.Value = "Item-Line"
    ctl_388.Value = "Weight/Mtr"
    ctl_388.Value = 300
    ctl_388.Value = 1200
    ctl_388.Value = 0
    ctl_388.WindowTitle = 0
    Do
        If ctl_388 <= ctl_388 Then
            ctl_388.Value = Format(vVar_68, "JV")
            ctl_388.Value = CStr(0)
            ctl_388.Value = txt_330.Text
        End If
    Loop
    If ctl_384.WindowTitle <> 1 Then
        Do
            If ctl_384.Value <> "C" Then
                ctl_388.Value = ctl_384.Value
            End If
        Loop
    End If
    cbo_Rec_Qty.Text = cbo_Rec_Qty_350.Text
    sVar_34 = "txtNos_LostFocus"
    sSqlQuery = "select *  from ChTaka "
    sSqlQuery = "where chno = '"
    sSqlQuery = "order by line_no,line"
    sSqlQuery = "order by line"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtQty_LostFocus()
    Dim sVar_50 As String
    Dim vVar_a4 As Variant
    txt_new_bal.Value = CrystalReport_394.Value
    txt_new_bal.Value = CrystalReport_398.Value
    txt_new_bal.Value = cbo_tran_qty.Text
    txt_new_bal.Value = cbo_Rec_Qty_350.Text
    txt_new_bal.Value = cbo_Rec_Qty.Text
    txt_new_bal.Value = cbo_344.Text
    txt_new_bal.Value = 0
    txt_new_bal.Value = CStr(txt_new_bal)
    MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
    If 1 = 1 Then
        Do
            txt_new_bal.Value = txt_new_bal.Value
        Loop
        txt_new_bal.WindowTitle = 8
    End If
    CrystalReport_394.Value = vVar_a4
    CrystalReport_398.Value = vVar_a4
    cbo_Rec_Qty.Text = ""
    cbo_Rec_Qty_350.Text = ""
    cbo_tran_qty.Text = ""
    cbo_344.Text = ""
    txt_new_bal.WindowTitle = CrystalReport_394
    txt_new_bal.Value = CrystalReport_394.Value
    txt_new_bal.Value = CrystalReport_398.Value
    txt_new_bal.Value = cbo_tran_qty.Text
    txt_new_bal.Value = cbo_Rec_Qty_350.Text
    txt_new_bal.Value = cbo_Rec_Qty.Text
    txt_new_bal.Value = cbo_344.Text
    txt_new_bal.Value = 0
    txt_new_bal.Value = CStr(Me)
    CrystalReport_394.Value = vVar_a4
    CrystalReport_398.Value = vVar_a4
    cbo_Rec_Qty.Text = ""
    cbo_Rec_Qty_350.Text = ""
    cbo_tran_qty.Text = ""
    cbo_344.Text = ""
    sVar_50 = "txtQty_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub SaveRecord_1426d60()
    Dim rs_4c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_20 As String
    Dim sVar_34 As String
    Dim vVar_64 As Variant
    Dim vVar_68 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_f8 As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_a4, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 10 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(CrystalReport1) <> 10 Then
        MsgBox "Challan No. Required", 64, "Message"
        CrystalReport1.AddItem 0x1428bc5
    Else
        If Len(CrystalReport1.Text) <> 8 Then
            If Len(CrystalReport1.Text) <> 8 Then
                MsgBox "Challan No. Not Valid", 64, "Message"
                CrystalReport1.AddItem -1
            Else
                If "" = Trim(CrystalReport_38c.Value) <> 10 Then
                    MsgBox CrystalReport_38c.Value, 64, CrystalReport_38c.Value
                Else
                    mRsCheck.MoveFirst
                    mRsCheck.Find "name = '" & CrystalReport_38c.Value & "'"
                    CrystalReport_38c.Value = vVar_68
                    sVar_20 = mField_84
                    If mField_84 = 0x4f52a8 Then
                        Set rs_4c = New ADODB.Recordset
                        rs_4c.Open gSql, gCon, adOpenDynamic, adLockOptimistic
                        If rs_4c.RecordCount > 10 Then
                            MsgBox "Challan No Already Exist" & mRsCheck!Name & _
                                "Please Submit Another Challan No ", 64, "Message"
                            CrystalReport1.AddItem vVar_64
                        Else
                            MsgBox "Please Enter Item Detail", 64, "Message"
                            gCon.BeginTrans
                            mRs!no_1 = Val(CrystalReport1.Text)
                            mRs.Update
                            mRsAux.Requery
                            mRsAux.Find gSql
                            mRsAux!no_1 = Val(CrystalReport1.Text)
                            mField_6c!no_1 = Val(Mid(CrystalReport1, 7, 4))
                            mField_6c.Update
                            gCon.BeginTrans
                            sVar_34 = "11100111111"
                            Call Proc_00706fc0()
                            mField_84 = "INQ."
                            gCon.CommitTrans
                            mField_4c.MoveFirst
                            mField_4c.Find "chno = '" & CrystalReport1.Text & "'"
                            Call Proc_00705630()
                            Call Proc_0070dd40(ctl_33c, 8)
                            CrystalReport_394.Value = vVar_f8
                        End If
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "Select * from chh "
    sSqlQuery = "where chno = '"
End Sub

Private Sub AddRecord_1428be0()
    Dim sSqlQuery As String
    Dim vVar_120 As Variant
    Dim vVar_b0 As Variant
    CrystalReport_38c.Value = vVar_120
    CrystalReport_38c.ReportFileName = "acc_code"
    mRsCheck.MoveFirst
    MsgBox "Account Name Not Found In Master", 64, "Message"
    CrystalReport_38c.Value = vVar_b0
    mField_4c.AddNew
    mField_4c!ch_bt = mField_b0
    mField_4c!uid = mField_a0
    mField_4c!chno = CrystalReport1.Text
    mField_4c!chDate = ctl_360.Text
    mField_4c!acc_code = CrystalReport_38c.Value
    If CrystalReport_390.Value <> 0 Then
        If Not (mField_44.RecordCount) Then
            mField_44.MoveFirst
            mField_44.Find "Name = '" & CrystalReport_390.Value & "'"
        End If
        If Not mField_44.EOF Then
            mField_4c!agentcode = mField_44!agentcode
        End If
    End If
    mField_4c!Naration = cbo_Naration.Text
    mField_4c.Update
    Call OpenRecordset(mField_54, gSql)
    Do
        mField_54.AddNew
        mField_54!ch_bt = mField_b0
        mField_54!uid = mField_a0
        mField_54!Line_No = 0
        mField_54!chno = CrystalReport1.Text
        mField_54!itemcode = txt_new_bal.Value
        mField_54!UNIT = txt_new_bal.Value
        mField_54!tran_qty = txt_new_bal.Value
        mField_54!tran_nos = Val(txt_new_bal.Value)
        mField_54!pcs = txt_new_bal.Value
        mField_54!Naration = txt_new_bal.Value
        mField_54!Status = 0x5041f8
        Call OpenRecordset(mField_74, gSql)
        If Not (mField_74.RecordCount) Then
            mField_54!po_bt = mField_74!bt
            mField_54!po_id_no = mField_74!id_no
            mField_54!po_vchno = mField_74!VchNo
            mField_54!po_tran_type = mField_74!tran_type
            mField_54!po_line_no = mField_74!Line_No
            mField_74!Rec_Qty = (mField_74!Rec_Qty + mField_54!tran_qty)
            mField_74.Update
            Call OpenRecordset(mField_70, gSql)
        End If
        mField_54.Update
        mRsTemp.MoveFirst
        mRsTemp.Find "itemcode = " & txt_new_bal.Value
        mField_60.AddNew
        mField_60!id_no = "N"
        mField_60!uid = mField_a0
        mField_60!itemcode = txt_new_bal.Value
        mField_60!bt = mField_b0
        mField_60!tran_type = "O"
        mField_60!tran_date = Date
        mField_60!doc_no = CrystalReport1.Text
        mField_60!doc_date = ctl_360.Text
        If Not mField_44.EOF Then
            mField_60!old_bal = ctl_360!cl_st
            mField_60!tran_qty = Val(txt_new_bal.Value)
            mField_60!tran_qty1 = Val(ctl_388.Value)
            mField_60!new_bal = (mRsTemp!cl_st - Val(txt_new_bal.Value))
            mField_60!tran_qty_nos = Val(txt_new_bal.Value)
            mField_60.Update
            mRsTemp!cl_st = (mRsTemp!cl_st - Val(txt_new_bal.Value))
            mRsTemp!QtyMtrClStock = (mRsTemp!QtyMtrClStock - Val(txt_new_bal.Value))
            mRsTemp!qtymtrpur = (mRsTemp!qtymtrpur - Val(txt_new_bal.Value))
            mRsTemp!QtyPcsClStock = (mRsTemp!QtyPcsClStock - Val(txt_new_bal.Value))
            mRsTemp!qtypcspur = (mRsTemp!qtypcspur - Val(txt_new_bal.Value))
            mRsTemp.Update
        End If
        Do
            If mRsTemp <= mRsTemp Then
                If ctl_384.Value <> "C" Then
                    mField_5c.AddNew
                    mField_5c!ch_bt = mField_b0
                    mField_5c!chno = CrystalReport1.Text
                    mField_5c!Line_No = mField_5c
                    mField_5c!Line = 0
                    mField_5c!mtrs = Val(ctl_384.Value)
                    mField_5c!Weight = Val(ctl_384.Value)
                    mField_5c!Wgt_ver = Val(ctl_384.Value)
                    mField_5c.Update
                End If
            End If
        Loop
    Loop
    mField_4c!po_rem1 = Left("", 250)
    mField_4c!po_rem2 = Left("", 250)
    mField_4c.Update
    mField_4c.Requery
    sSqlQuery = "select * from chl "
    sSqlQuery = "where chno = '"
    sSqlQuery = "select * "
    sSqlQuery = "where bt = '"
End Sub

Private Sub DeleteRecord_142ead0()
    Dim sSqlQuery As String
    Call OpenRecordset(mField_54, gSql)
    sSqlQuery = "select * from chl "
    sSqlQuery = "where chno = '"
    sSqlQuery = "where bt = '"
    sSqlQuery = "delete from ItemTrn "
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    If "" = Trim(CrystalReport1) Then
        MsgBox "Please Select Challan No From FIND", 64, "Message"
    Else
        If mField_ae = -1 Then
            MsgBox "SALES ENTRY FOUND.... CHALLAY CAN'T EDIT", 64, "First Delete SALES Entry"
        Else
            sVar_24 = "00011000001"
            Call Proc_00706fc0()
            Me = "Edit"
            Call Proc_00705630()
            sVar_30 = "Edit_Pro"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub
