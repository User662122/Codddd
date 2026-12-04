VERSION 5.00
Begin VB.Form frmPurTWSSumItem
   Caption         =   "frmPurTWSSumItem"
   Begin VB.CommandButton cmd_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin VB.Label lbl_314
   End
   Begin VB.Label lbl_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_320
   End
   Begin MSComCtl2.DTPicker dtp_324
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_SaleMeter
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_cl_dbcr
   End
   Begin VB.TextBox txt_cl_bal
   End
   Begin VB.TextBox txt_348
   End
   Begin VB.TextBox txt_34c
   End
   Begin VB.CommandButton cmd_350
   End
   Begin MSComctlLib.ProgressBar prg_354
   End
   Begin VB.Label lbl_358
   End
   Begin MSComCtl2.DTPicker dtp_35c
   End
   Begin VB.ComboBox cbo_360
   End
   Begin VB.TextBox txt_364
   End
   Begin VB.TextBox txt_368
   End
   Begin VB.CommandButton cmd_36c
   End
   Begin VB.ComboBox cbo_370
   End
   Begin VB.ComboBox cbo_374
   End
   Begin VB.ComboBox cbo_378
   End
   Begin VB.ComboBox cbo_37c
   End
   Begin VB.ComboBox cbo_380
   End
   Begin VB.ComboBox cbo_384
   End
   Begin VB.ComboBox cbo_388
   End
   Begin VB.ComboBox cbo_38c
   End
   Begin VB.ComboBox cbo_390
   End
   Begin VB.ComboBox cbo_394
   End
   Begin VB.ComboBox cbo_398
   End
   Begin VB.ComboBox cbo_pcs
   End
   Begin VB.ComboBox cbo_3e0
   End
   Begin VB.ComboBox cbo_3e4
   End
   Begin VB.CommandButton cmd_3e8
   End
   Begin VB.ComboBox cbo_3f8
   End
   Begin VB.CommandButton cmd_3fc
   End
   Begin VB.ComboBox cbo_400
   End
   Begin VB.CommandButton cmd_404
   End
   Begin VB.ComboBox cbo_408
   End
   Begin VB.CommandButton cmd_40c
   End
   Begin VB.ComboBox cbo_410
   End
   Begin VB.ComboBox cbo_414
   End
   Begin VB.ComboBox cbo_item_type
   End
   Begin VB.ComboBox cbo_41c
   End
   Begin MSComCtl2.DTPicker dtp_420
   End
   Begin VB.ComboBox cbo_424
   End
   Begin MSComCtl2.DTPicker dtp_428
   End
   Begin VB.ComboBox cbo_42c
   End
   Begin VB.ComboBox cbo_item_type_430
   End
   Begin VB.ComboBox cbo_434
   End
   Begin VB.ComboBox cbo_438
   End
   Begin VB.ComboBox cbo_43c
   End
   Begin VB.ComboBox cbo_440
   End
   Begin MSComCtl2.DTPicker dtp_444
   End
   Begin VB.ComboBox cbo_448
   End
   Begin VB.TextBox txt_44c
   End
   Begin VB.TextBox txt_450
   End
   Begin VB.TextBox txt_Type
   End
   Begin MSComctlLib.ProgressBar prg_458
   End
   Begin MSComctlLib.ProgressBar prg_460
   End
   Begin VB.TextBox txt_464
   End
   Begin VB.TextBox txt_468
   End
   Begin VB.TextBox txt_46c
   End
   Begin VB.TextBox txt_tran_qty
   End
   Begin MSComctlLib.ProgressBar prg_474
   End
   Begin VB.TextBox txt_47c
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_484
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_498
   End
   Begin VB.ComboBox cbo_49c
   End
   Begin Crystal.CrystalReport CrystalReport_4a0
   End
   Begin VB.ComboBox cbo_4ac
   End
   Begin VB.TextBox txt_SRNO
   End
   Begin VB.TextBox txt_4d8
   End
End
Attribute VB_Name = "frmPurTWSSumItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurTWSSumItem (Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm)
' SQL/ADO Procs : 46 (Total Procedures in Binary: 116)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_116 As Variant
Private mField_118 As Variant
Private mField_11c As Variant
Private mField_12c As Variant
Private mField_13c As Variant
Private mField_13e As Variant
Private mField_140 As Variant
Private mField_144 As Variant
Private mField_148 As Variant
Private mField_14a As Variant
Private mField_14c As Variant
Private mField_14e As Variant
Private mField_150 As Variant
Private mField_154 As Variant
Private mField_156 As Variant
Private mField_158 As Variant
Private mField_15a As Variant
Private mField_15c As Variant
Private mField_160 As Variant
Private mField_164 As Variant
Private mField_166 As Variant
Private mField_168 As Variant
Private mField_16c As Variant
Private mField_170 As Variant
Private mField_174 As Variant
Private mField_176 As Variant
Private mField_178 As Variant
Private mField_184 As Variant
Private mField_1a4 As Variant
Private mField_1f4 As Variant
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
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f4 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_bc2450()
    mField_100 = ctl_4a4.Value
    ctl_4a4.ReportFileName = "acc_code"
End Sub

Private Sub QueryData_bc2790()
    If mField_160 = "Purchase" Then
        mField_100 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
            "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
            "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & "' And Sauda.Fin ='N'"
        mField_dc.Close
        mField_dc.Open "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
            "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
            "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & _
            "' And Sauda.Fin ='N'", mRs, adOpenDynamic, adLockOptimistic
    Else
        mField_100 = "SELECT  ItemCode,Name,TotRecPcs,TotRecMts,TotSalePcs,TotSaleMts,(TotRecPcs)-(TotSalePcs) as BalancePcs,(TotRecMts)-(TotSaleMts) as BalanceMts " & _
            "FROM Item"
        mField_dc.Close
        mField_dc.Open "SELECT  ItemCode,Name,TotRecPcs,TotRecMts,TotSalePcs,TotSaleMts,(TotRecPcs)-(TotSalePcs) as BalancePcs,(TotRecMts)-(TotSaleMts) as BalanceMts " & _
            "FROM Item", mRs, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Proc_00bc2b60()
    If "" = Trim(ctl_4a4.Value) Then
    Else
        mField_4c.MoveFirst
        MsgBox "Account Name Not Found In Master", 64, "Message"
        txt_cl_bal.Text = Format(mField_4c!cl_bal, "#######0.00")
        txt_cl_dbcr.Text = IIf("C" = mField_4c!cl_dbcr, 0x51f400, 0x51f3f4)
    End If
End Sub

Private Sub Proc_00bc35a0()
    If Not ("" = Trim(ctl_4dc.Value)) Then
        mField_8c.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00bc3bc0()
    If Not ("" = Trim(ctl_4ec.Value)) Then
        mField_90.MoveFirst
        mField_90.Find "name = '" & ctl_4ec.Value & "'"
        If mField_90.EOF Then
            MsgBox "Other Addons Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_bc3fb0()
    If Not ("" = Trim(CrystalReport_4a0.Value)) Then
        If mField_160 = "Purchase" Then
            mField_100 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
                "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & "' And Sauda.Fin ='N' And Sauda.AgentCode = " & _
                CrystalReport_4a0.Value
            mField_dc.Close
            mField_dc.Open "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
                "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & "' And Sauda.Fin ='N' And Sauda.AgentCode = " & _
                CrystalReport_4a0.Value, mRs, adOpenDynamic, adLockOptimistic
        End If
    End If
End Sub

Private Sub Proc_00bc48c0()
    mField_54.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    mField_168 = "Please Select A/c Name From Selection List"
End Sub

Private Sub QueryData_bc5180()
    Dim vVar_84 As Variant
    Dim vVar_88 As Variant
    If "" = Trim(ctl_4e0) Then
        ctl_4b8.WindowTitle = 1
    End If
    If mField_7c!item_type <> 0 Then
        cbo_item_type_430.Text = "0.00"
        cbo_42c.Text = "1.00"
        cbo_43c.Text = "1.00"
        dtp_428.Value = 4
        cbo_408.Text = "0.00"
        cbo_410.Text = "0.00"
        cbo_414.Text = "0.00"
        cbo_438.Text = "0.00"
        cbo_item_type.AddItem vVar_84
    Else
        mField_100 = "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & ctl_4e0.Value & _
            " " & "  and a.rowitem = b.itemcode"
        Call OpenRecordsetCon(mField_d0, "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & _
            ctl_4e0.Value & " " & "  and a.rowitem = b.itemcode", mRs)
        If Not (mField_d0.RecordCount) Then
            MsgBox "Please First define FINISH ITEM DEFINATION", 64, "Message"
        Else
            If 1 = mField_104 Then
                txt_364.Text = CStr(vVar_88)
            Else
                txt_364.Text = CStr(txt_4d8.WindowTitle)
            End If
            If 1 <> mField_104 Then
                Do
                    If 1 <= Me Then
                        ctl_4bc.Value = "N"
                    End If
                Loop
            End If
            Do
                If Not mField_d0.EOF Then
                    ctl_4bc.WindowTitle = ctl_4bc.WindowTitle
                    ctl_4bc.Value = mField_d0!Name
                    ctl_4bc.Value = "O - Other"
                    ctl_4bc.Value = Format(mField_d0!req_qnty, "#####0.000")
                    ctl_4bc.Value = "N"
                    ctl_4bc.Value = mField_d0!rowitem
                    ctl_4bc.Value = txt_364.Text
                    If Not mField_d0.EOF Then
                        ctl_4bc.Value = txt_364.Text
                    End If
                    mField_d0.MoveNext
                End If
            Loop
        End If
    End If
    Do
        If 1 <= mField_d0!rowitem Then
            ctl_4bc.Value = 0
        End If
    Loop
End Sub

Private Sub Proc_00bc6d20()
    If Not ("" = Trim(ctl_4e0.Value)) Then
        mField_7c.MoveFirst
        MsgBox "Item Not Found In Master", 64, "Message"
        If "" <> Trim(mField_150) Then
            If mField_150 <> "Item Not Found In Master" Then
                MsgBox "Privious Item A/c Not Match With Currwnt A/c" & Trim(mField_150) & _
                    "Do You Want To Continue ? ", 36, "A/c Mismatch"
            End If
        End If
    End If
End Sub

Private Sub PrintReport_bc7b10()
    ctl_4a4.ReportFileName = "acc_code"
End Sub

Private Sub PrintReport_bc7de0()
    If "" = Trim(dtp_324.Value) Then
    Else
        mField_100 = ctl_4a4.Value
        ctl_4a4.ReportFileName = "acc_code"
    End If
End Sub

Private Sub Proc_00bc8290()
    If mField_170 = 0x4f52a8 Then
        cbo_SaleMeter.Text = GetSeries()
    Else
    End If
    If mField_166 = -1 Then
        mField_54.MoveFirst
    End If
End Sub

Private Sub Proc_00bc89c0()
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    If mField_166 = mRsTemp Then
        If "" = "Invalid Transaction Type" Then
            MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
        Else
            mField_168 = mRsTemp!acc_code
        End If
    End If
End Sub

Private Sub QueryData_bc9070()
    Dim rs_24 As ADODB.Recordset
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & ctl_4f4.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        If mField_160 = "Purchase" Then
            mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & _
                "order by bt,tran_type,vchno"
        Else
            mField_100 = Me & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                "order by bt,tran_type,vchno"
        End If
        Set rs_24 = New ADODB.Recordset
        rs_24.Open Me & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
            "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Proc_00bc9cc0()
    If ctl_4e4.Value = 0 Then
        If Not ("" = Trim(ctl_4e0.Value)) Then
            mField_84.MoveFirst
            MsgBox "Unit Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00bca240()
    If "" = Trim(ctl_4f0) Then
    Else
        mField_6c.Find "tran_type = '" & ctl_4f0!tran_type & "'"
        mField_6c.Find "vchno = '" & ctl_4f0.Value & "'"
        If mField_6c.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub PrintReport_bcb150()
    Dim vVar_2c As Variant
    Dim vVar_5c As Variant
    If mField_170 = "INQ." Then
        CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport1.ReportFileName = App.Path & "\Reports\Bill.rpt"
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App.Path & "\Reports\Bill.rpt" & gDbPassword
        CrystalReport1.WindowState = 2
        CrystalReport1.Value = vVar_5c
        CrystalReport1.Value = vVar_2c
        CrystalReport1.Value = vVar_5c
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub Proc_00bcbc30()
    cbo_3f8.AddItem Me
    txt_SRNO.WindowTitle = txt_SRNO.WindowTitle
    txt_SRNO.Value = CStr(mField_f0)
    txt_SRNO.Value = CStr(txt_SRNO.Value)
    txt_SRNO.Value = cbo_3f8.Text
    cbo_3f8.Text = ""
    cbo_3f8.AddItem txt_SRNO
End Sub

Private Sub PrintReport_bcde50(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_ac As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If 0x1893150 = vVar_ac Then
        If "CBOITEM" = UCase("") Then
            mField_7c.MoveFirst
        End If
        If "CBOADDNAME" = UCase(ctl_4e0!Name) Then
            mField_8c.MoveFirst
        End If
        Call Proc_00708900()
    End If
    If 0x1893170 = 9 Then
        ctl_4a4.ReportFileName = "acc_code"
        mField_8c.Requery
        ctl_4dc.ReportFileName = "addons"
        mField_88.Requery
        ctl_4a8.ReportFileName = "TaxCode"
        mField_84.Requery
        ctl_4e4.ReportFileName = "Unit"
        mField_7c.Requery
        ctl_4e0.ReportFileName = "Itemcode"
        mField_64.Requery
        CrystalReport_4a0.Value = vVar_ac
        CrystalReport_4a0.ReportFileName = "Agentcode"
    End If
    If CrystalReport_4a0 = gVar_1893180 Then
        If "CBOBOOKAC" = UCase("acc_code = '" & IIf(0, ctl_4dc!acc_code, mField_8c!acc_code_sl)) Then
            MsgBox "Do You Want To Add New Master ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                Call Proc_00708900()
            Else
                If "CBOADDNAME" = UCase(New Object) Then
                    MsgBox "Do You Want To Add New Addons ?", 36, "Selection"
                    If MsgBox "Do You Want To Add New Addons ?", 36, "Selection" <> 6 Then
                        mField_8c.Requery
                        Do
                            ctl_4dc.ReportFileName = "addons"
                            If "CBOTAXCODE" = UCase(0) Then
                                MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection"
                                mField_88.Requery
                            End If
                        Loop
                    End If
                    If "CBOUNIT" = UCase(0) Then
                        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
                        mField_84.Requery
                    End If
                    If "CBOITEM" = UCase(0) Then
                        mField_164 = 65535
                        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                        Call Proc_00708900()
                        mField_7c.Requery
                    End If
                    If "CBOAGENT" = UCase(0) Then
                        MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
                        mField_64.Requery
                        CrystalReport_4a0.Value = vVar_ac
                    End If
                    If ctl_4f4.Value = 0 Then
                        Call Proc_00707400()
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub AddRecord_bd1230()
    Dim rs_24 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_c4 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    mField_16c = ""
    mField_160 = gDefaultTranType
    mField_14c = 65535
    txt_34c.Text = IIf(0, 0x51f3f4, 0x51f400)
    mField_100 = "select * from control"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control", mRs, adOpenDynamic, adLockOptimistic
    rs_24.MoveFirst
    rs_24.Find "prog_name = 'IT-AC-IN'"
    If rs_24.EOF Then
        rs_24.AddNew
        rs_24!prog_name = "IT-AC-IN"
        rs_24!Series = 0x4f783c
        rs_24.Update
        rs_24.Requery
        rs_24.MoveFirst
        rs_24.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = rs_24!Series Then
        mField_166 = 65535
    Else
    End If
    mField_144 = ""
    rs_24.MoveFirst
    rs_24.Find "prog_name = 'EXCPLA'"
    If Not rs_24.EOF Then
        mField_144 = rs_24!Series & Format(rs_24!no_1, "000000000")
    End If
    If gDefaultTranType = "Purchase" Then
        mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and id_no < '9000000000' " & _
            "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & _
            "order by vchdate,bt,tran_type,vchno"
    Else
        mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and id_no < '9000000000' " & "order by vchdate,bt,tran_type,vchno"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and id_no < '9000000000' " & _
        "order by vchdate,bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,tran_type,vchno,remcode"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,tran_type,vchno,remcode", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accbom " & "order by compon_code,parent_code", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from accmst " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "order by name", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & _
        "  and grp_flag <> 'Y' " & "order by name", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & _
        "  and grp_flag <> 'Y' " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & _
        "  and grp_flag <> 'Y' " & "order by name", mRs, adOpenDynamic, adLockOptimistic
    ctl_4a4.ReportFileName = "acc_code"
    mField_100 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "order by name", mRs, adOpenDynamic, adLockOptimistic
    If mField_166 = -1 Then
        mField_100 = "Select * from accmst " & "where final_grp = '" & IIf(0, "A000000004", "A000000003") & _
            "' " & "  and grp_flag <> 'Y' " & "order by name"
        Set rs_24 = New ADODB.Recordset
        rs_24.Open "Select * from accmst " & "where final_grp = '" & IIf(0, "A000000004", "A000000003") & _
            "' " & "  and grp_flag <> 'Y' " & "order by name", mRs, adOpenDynamic, adLockOptimistic
        ctl_490.ReportFileName = "Acc_code"
    Else
    End If
    mField_100 = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,name", mRs, adOpenDynamic, adLockOptimistic
    ctl_4b0.ReportFileName = 0x4f783c
    ctl_4f4.ReportFileName = 0x4f783c
    mField_100 = "select * from item order by name"
    Call OpenRecordsetCon(mField_7c, "select * from item order by name", gCon)
    ctl_4e0.ReportFileName = "Itemcode"
    mField_100 = "select * from agentmst order by name"
    Call OpenRecordsetCon(mField_64, "select * from agentmst order by name", gCon)
    CrystalReport_4a0.Value = vVar_c4
    CrystalReport_4a0.ReportFileName = "Agentcode"
    mField_100 = "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by doc_no,tran_type"
    Call OpenRecordsetCon(mField_80, "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by doc_no,tran_type", mRs)
    mField_100 = "select * from unitmst order by Unit"
    Call OpenRecordsetCon(mField_84, "select * from unitmst order by Unit", gCon)
    mField_100 = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon(mField_88, "select * from taxcode order by taxcode", gCon)
    ctl_4a8.ReportFileName = "taxcode"
    mField_100 = "select * from AddOns order by name"
    Call OpenRecordsetCon(mField_8c, "select * from AddOns order by name", gCon)
    ctl_4dc.ReportFileName = "addons"
    mField_100 = "select * from AddOns1 order by name"
    Call OpenRecordsetCon(mField_90, "select * from AddOns1 order by name", gCon)
    ctl_4ec.ReportFileName = "addons"
    mField_100 = "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from PTHL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTHL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from PTHL1 " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTHL1 " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from PTLR " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTLR " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & IIf(0, "PU", "SL") & "' "
    Call OpenRecordsetCon(mField_bc, "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        IIf(0, "PU", "SL") & "' ", mRs)
    If Not (mField_bc.RecordCount) Then
        ctl_4b8.Value = 0
    End If
    If gDefaultTranType = "Purchase" Then
        ctl_4b8.Value = 0
    End If
    mField_100 = "select * from item order by name"
    Call OpenRecordsetCon(mField_d4, "select * from item order by name", gCon)
    ctl_4c0.ReportFileName = "Itemcode"
    If gDefaultTranType = "Purchase" Then
        mField_100 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
            "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
            "WHERE Sauda.Fin ='N'"
        Set rs_24 = New ADODB.Recordset
        rs_24.Open "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
            "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & _
            "WHERE Sauda.Fin ='N'", mRs, adOpenDynamic, adLockOptimistic
    Else
        mField_100 = "SELECT * " & "FROM DesignMst"
        Set rs_24 = New ADODB.Recordset
        rs_24.Open "SELECT * " & "FROM DesignMst", mRs, adOpenDynamic, adLockOptimistic
    End If
    mField_100 = "SELECT * from Sauda"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "SELECT * from Sauda", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "SELECT * from PurTakaDet"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "SELECT * from PurTakaDet", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "SELECT * from DesignTaka"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "SELECT * from DesignTaka", mRs, adOpenDynamic, adLockOptimistic
    cbo_49c.Value = 0
    cbo_49c.Value = 850
    cbo_49c.Value = 870
    cbo_49c.Value = 1770
    cbo_49c.Value = 735
    txt_SRNO.Value = 0
    txt_SRNO.Value = 750
    txt_SRNO.Value = 990
    If Not (rs_24.RecordCount) Then
        rs_24.MoveLast
    End If
    mField_170 = "INQ."
    Call Proc_00705630()
    If Not rs_24.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706b80()
    Else
        Call Proc_007076e0()
    End If
    mField_104 = 0
    mField_13e = mField_104
End Sub

Private Sub Proc_00bd6b70()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmPurTWSSumItem", "Proc_00bd6b70", Err.Number, Err.Description)
End Sub

Private Sub Proc_00bda220()
    Dim vVar_a0 As Variant
    If mField_14a = 0 Then
        If mField_5c.RecordCount <= 0 Then
        Else
            cbo_32c.Text = cbo_4ac.Value
            cbo_32c.AddItem vVar_a0
            mField_14a = 1
        End If
    End If
End Sub

Private Sub Proc_00bda850()
    Dim vVar_30 As Variant
    Dim vVar_58 As Variant
    mField_13c = 1
    ctl_4cc.WindowTitle = 2
    ctl_4cc.Value = "Gross Amount"
    ctl_4cc.Value = Format(Val(txt_46c.Text), "#######0.00")
    Do
        If 1 <= vVar_58 Then
            mField_13c = ctl_4cc
            ctl_4cc.WindowTitle = ctl_4cc
            If ctl_4d4.Value <> "+ Add" Then
                ctl_4cc.Value = 0x52bc10 & ctl_4d4.Value
                ctl_4cc.Value = ctl_4d4.Value
            Else
                ctl_4cc.Value = 0x52ad20 & ctl_4d4.Value
                ctl_4cc.Value = ctl_4d4.Value
            End If
            ctl_4cc.Value = ctl_4d4.Value
        End If
    Loop
    Do
        If 1 <= vVar_58 Then
            mField_13c = ctl_4cc.Value
            ctl_4cc.WindowTitle = ctl_4cc.Value
            If ctl_4e8.Value <> "+ Add" Then
                ctl_4cc.Value = 0x52bc10 & ctl_4e8.Value
                ctl_4cc.Value = ctl_4e8.Value
            Else
                ctl_4cc.Value = 0x52ad20 & ctl_4e8.Value
                ctl_4cc.Value = ctl_4e8.Value
            End If
            ctl_4cc.Value = ctl_4e8.Value
        End If
    Loop
    mField_13c = 1
    ctl_4cc.WindowTitle = 1
    ctl_4cc.Value = "Net Amount"
    ctl_4cc.Value = Format(((((Val(txt_46c.Text) + ctl_4cc.Value) - ctl_4cc.Value) + ctl_4cc.Value) - ctl_4cc.Value), "#######0.00")
    ctl_4d0.WindowTitle = 5
    ctl_4d0.Value = "Gross Amount"
    ctl_4d0.Value = Format(Val(txt_46c.Text), "#######0.00")
    ctl_4d0.Value = "Total Add"
    ctl_4d0.Value = Format(((0 + ctl_4cc.Value) + ctl_4cc.Value), "#######0.00")
    ctl_4d0.Value = "Total Less"
    ctl_4d0.Value = Format(vVar_30, "#######0.00")
    ctl_4d0.Value = "Net Amount"
    ctl_4d0.Value = Format(((((Val(txt_46c.Text) + ctl_4cc.Value) - ctl_4cc.Value) + ctl_4cc.Value) - ctl_4cc.Value), "#######0.00")
    txt_348.Text = Format(((((Val(txt_46c.Text) + ctl_4cc.Value) - ctl_4cc.Value) + ctl_4cc.Value) - ctl_4cc.Value), "#######0.00")
End Sub

Private Sub Proc_00bdd5c0()
    Dim vVar_54 As Variant
    If Not ("" = Trim(ctl_4dc)) Then
        If mField_114 <> 1 Then
            If mField_114 = 1 Then
                ctl_4d4.Value = dtp_444.Value
                ctl_4d4.Value = ctl_4dc.Value
                ctl_4d4.Value = cbo_448.Text
                ctl_4d4.Value = cbo_440.Text
                ctl_4d4.Value = ctl_4dc.Value
                ctl_4d4.Value = txt_464.Text
            End If
            Do
                If 39 <= ctl_4d4 Then
                    ctl_4d4.Value = ctl_4d4.Value
                End If
            Loop
        End If
        mField_12c = (mField_12c - 1)
        ctl_4d4.WindowTitle = ((mField_12c - 1) + 1)
        Do
            cbo_448.Text = ""
            cbo_440.Text = ""
            txt_464.Text = ""
            0.WindowTitle = ((mField_12c + 1) + 1)
            0.Value = Format((mField_12c + 1), "JV")
            0.Value = dtp_444.Value
            0.Value = ctl_4dc.Value
            0.Value = cbo_448.Text
            0.Value = cbo_440.Text
            0.Value = ctl_4dc.Value
            0.Value = txt_464.Text
            0.Value = vVar_54
        Loop
    End If
End Sub

Private Sub Proc_00bdf4a0()
    Dim vVar_110 As Variant
    If mField_114 = 1 Then
        ctl_4e8.Value = dtp_420.Value
        ctl_4e8.Value = ctl_4ec.Value
        ctl_4e8.Value = cbo_41c.Text
        ctl_4e8.Value = cbo_424.Text
        ctl_4e8.Value = ctl_4ec.Value
    End If
    Do
        If 39 <= ctl_4e8 Then
            ctl_4e8.Value = ctl_4e8.Value
        End If
    Loop
    mField_14e = 1
    ctl_4e8.WindowTitle = 1
    ctl_4e8.WindowTitle = 0
    ctl_4e8.Value = Format(mField_14e, "JV")
    ctl_4e8.Value = dtp_420.Value
    ctl_4e8.Value = ctl_4ec.Value
    ctl_4e8.Value = cbo_41c.Text
    ctl_4e8.Value = cbo_424.Text
    ctl_4e8.Value = ctl_4ec.Value
    cbo_41c.Text = ""
    cbo_424.Text = ""
    txt_Type.Text = "0.00"
    Do
        If 1 <= vVar_110 Then
            If 0x4f9a8c = Left(Trim(ctl_4e8.Value), 1) Then
            Else
                txt_Type.Text = CStr(Val(ctl_4e8.Value))
            End If
        End If
    Loop
    txt_Type.Text = Format(Val(txt_Type.Text), "#####0.00")
End Sub

Private Sub Proc_00be20e0()
    Dim vVar_28 As Variant
    Dim vVar_70 As Variant
    MsgBox "No Effect Of This Row Transaction", 64, "Message"
    If mField_158 <> 1 Then
        If mField_158 = 1 Then
            0.Value = vVar_28.Value
            0.Value = dtp_35c.Value
            0.Value = cbo_360.Text
            0.Value = txt_368.Text
            0.Value = ctl_4c0.Value
            0.Value = txt_364.Text
            Do
                0.Value = vVar_70
            Loop
            Do
                If 39 <= 0 Then
                    0.Value = 0.Value
                End If
            Loop
        End If
        0.WindowTitle = 1
    Else
        0.WindowTitle = ctl_4c0
        0.Value = ctl_4c0.Value
        0.Value = dtp_35c.Value
        0.Value = cbo_360.Text
        0.Value = txt_368.Text
        0.Value = ctl_4c0.Value
        0.Value = txt_364.Text
        0.Value = vVar_70
    End If
    dtp_35c.Value = 15
    cbo_360.Text = ""
    txt_368.Text = ""
    cbo_43c.Text = "0.000"
    Do
        If 1 <= ctl_4bc Then
            If ctl_4bc.Value <> txt_364.Text Then
                ctl_4bc.Value = CStr(Val(ctl_4bc.Value))
                cbo_43c.Text = Format(Val(ctl_4bc.Value), "#####0.000")
            End If
        End If
    Loop
End Sub

Private Sub Proc_00be4aa0()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_SaleMeter)) Then
        If mField_170 = "Edit" Then
            mField_6c.Find "id_no = '" & cbo_SaleMeter.Text & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706b80()
                mField_170 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub Proc_00be53d0()
    MsgBox "You cannot add more than " & CStr(mField_f4) & " pieces.", 0
    If mField_f8 = 0 Then
        MsgBox "Do you wan't to maintain taka level detail for this entry ?", 292
        If Not (7 = MsgBox "Do you wan't to maintain taka level detail for this entry ?", 292) Then
            txt_SRNO.WindowTitle = 0
            cbo_3f8.AddItem txt_SRNO
        End If
    End If
End Sub

Private Sub Proc_00be98b0()
    If cmd_40c <> 0 Then
        cbo_410.AddItem cmd_40c
    Else
        If "N" = mField_7c!item_type Then
            cbo_438.Text = cbo_item_type.Text
        End If
    End If
End Sub

Private Sub AddRecord_be9bd0()
    Dim vVar_40 As Variant
    Dim vVar_b4 As Variant
    cbo_410.AddItem cmd_40c
    txt_4d8.Value = ctl_4e0.Value
    txt_4d8.Value = ctl_4e4.Value
    txt_4d8.Value = cbo_43c.Text
    txt_4d8.Value = cbo_42c.Text
    txt_4d8.Value = cbo_item_type_430.Text
    txt_4d8.Value = dtp_428.Value
    txt_4d8.Value = cbo_438.Text
    txt_4d8.Value = cbo_item_type.Text
    txt_4d8.Value = ctl_4e0.Value
    txt_4d8.Value = txt_468.Text
    txt_4d8.Value = cbo_414.Text
    txt_4d8.Value = cbo_410.Text
    txt_4d8.Value = cbo_408.Text
    txt_4d8.Value = cbo_400.Text
    txt_4d8.Value = cbo_378.Text
    txt_4d8.Value = cbo_pcs.Text
    txt_4d8.Value = cbo_390.Text
    txt_4d8.Value = cbo_38c.Text
    txt_4d8.Value = cbo_374.Text
    txt_4d8.Value = cbo_398.Text
    txt_4d8.Value = cbo_388.Text
    txt_4d8.Value = cbo_384.Text
    txt_4d8.Value = cbo_370.Text
    txt_4d8.Value = cbo_394.Text
    txt_4d8.Value = cbo_380.Text
    txt_4d8.Value = cbo_37c.Text
    txt_4d8.Value = IIf(0, "'", 0x4f792c)
    Do
        txt_4d8.Value = txt_4d8.Value
    Loop
    Do
        If 1 <= cbo_410 Then
            ctl_4bc.Value = CStr(0)
            ctl_4bc.Value = CStr(Val(ctl_4bc.Value))
        End If
    Loop
    txt_4d8.WindowTitle = ((mField_11c - 1) + 1)
    txt_4d8.WindowTitle = (((mField_11c - 1) + 1) + 1)
    txt_4d8.Value = ctl_4e0.Value
    txt_4d8.Value = ctl_4e4.Value
    txt_4d8.Value = cbo_43c.Text
    txt_4d8.Value = cbo_42c.Text
    txt_4d8.Value = cbo_item_type_430.Text
    txt_4d8.Value = dtp_428.Value
    txt_4d8.Value = cbo_438.Text
    txt_4d8.Value = cbo_item_type.Text
    txt_4d8.Value = ctl_4e0.Value
    txt_4d8.Value = txt_468.Text
    txt_4d8.Value = cbo_414.Text
    txt_4d8.Value = cbo_410.Text
    txt_4d8.Value = cbo_408.Text
    txt_4d8.Value = cbo_400.Text
    txt_4d8.Value = cbo_378.Text
    txt_4d8.Value = cbo_pcs.Text
    txt_4d8.Value = cbo_390.Text
    txt_4d8.Value = cbo_38c.Text
    txt_4d8.Value = cbo_374.Text
    txt_4d8.Value = cbo_398.Text
    txt_4d8.Value = cbo_388.Text
    txt_4d8.Value = cbo_384.Text
    txt_4d8.Value = cbo_370.Text
    txt_4d8.Value = cbo_394.Text
    txt_4d8.Value = cbo_380.Text
    txt_4d8.Value = cbo_37c.Text
    txt_4d8.Value = IIf(ctl_4bc, "'", 0x4f792c)
    cbo_43c.Text = ""
    cbo_42c.Text = ""
    cbo_item_type_430.Text = ""
    cbo_438.Text = ""
    cbo_item_type.Text = ""
    cbo_414.Text = ""
    cbo_410.Text = ""
    cbo_408.Text = ""
    cbo_400.Text = ""
    txt_tran_qty.Text = "0.00"
    txt_46c.Text = "0.00"
    Do
        If 1 <= vVar_40 Then
            txt_tran_qty.Text = Format(Val(cbo_item_type.Text), "#####0.000")
            txt_46c.Text = Format(Val(ctl_4bc.Value), "######0.00")
        End If
    Loop
    mField_150 = txt_468.Text
    txt_468.Text = ""
    If ctl_4e0.Value <> vVar_b4 Then
        If mField_160 = "Purchase" Then
            Do
                mField_e4.AddNew
                mField_e4!SRNO = txt_SRNO.Value
                mField_e4!Taka_No = Val(txt_SRNO.Value)
                mField_e4!Meter = Val(txt_SRNO.Value)
                mField_e4.Update
            Loop
        End If
        mField_100 = "Select * from DesignTaka where DesignDocNo = " & CStr(Val(cbo_498.Value)) & _
            " Order by DesignDocNo,SrNo"
        mField_e8.Close
        mField_e8.Open "Select * from DesignTaka where DesignDocNo = " & CStr(Val(cbo_498.Value)) & _
            " Order by DesignDocNo,SrNo", mRs, adOpenKeyset, adLockOptimistic
        If mField_e8.EOF Then
            mField_e8.MoveFirst
        End If
        Do
            If Not mField_e8.EOF Then
                mField_e8!SaleMeter = Val(mField_e8!SaleMeter)
                mField_e8!pcs = Val(cbo_SaleMeter.Value)
                mField_e8.MoveNext
            End If
        Loop
    End If
    cbo_pcs.Text = ""
    cbo_398.Text = ""
    cbo_394.Text = ""
    cbo_390.Text = ""
    cbo_388.Text = ""
    cbo_380.Text = ""
    cbo_38c.Text = ""
    cbo_390.Text = ""
    cbo_380.Text = ""
    txt_SRNO.WindowTitle = 0
End Sub

Private Sub AddRecord_bf1ba0()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_100 = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_494.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_494.Text, "yyyymm") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_494.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_100 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_494.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_494.Text, "yymmdd") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_494.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_bf3950()
    Dim rs_20 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If cbo_no_1 <> 0 Then
            MsgBox "First Two Charecter [O-] Reserved For Op. Bills", 64, "Message"
        Else
            If mField_170 = 0x4f52a8 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                If cbo_no_1 <> 0 Then
                    cbo_no_1.Text = Trim(cbo_no_1)
                    cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
                Else
                End If
                mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno"
                Set rs_20 = New ADODB.Recordset
                rs_20.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                If rs_20.RecordCount > 0 Then
                    MsgBox "Voucher No Already Exist" & "PU" & "Please Submit Another Voucher No ", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00bf4850()
    Dim sVar_18 As String
    Dim vVar_30 As Variant
    MsgBox "No Party / Bank / Cash Data Define" & vVar_30 & "First Define Party Data", 64, "Message"
    MsgBox "No Item Data Define" & vVar_30 & "First Define Item Data", 64, "Message"
    MsgBox "No Tax Code Data Define" & vVar_30 & "First Define Tax Code", 64, "Message"
    sVar_18 = "00011000001"
    Call Proc_00706b80()
    mField_100 = ctl_4a4.Value
    cbo_SaleMeter.Text = "No Tax Code Data Define" & vVar_30 & CStr(0)
    txt_348.Text = "0.00"
    ctl_4b8.WindowTitle = 0
    mField_170 = 0x4f52a8
    Call Proc_00705630()
    mRsAux.MoveFirst
    mRsAux.Find "Prog_name = 'PTLSrNo'"
    txt_SRNO.WindowTitle = 0
    ctl_4bc.WindowTitle = 1
End Sub

Private Sub Proc_00bf57c0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706b80()
    mField_170 = "INQ."
    Call Proc_00705630()
    txt_SRNO.WindowTitle = 0
    mField_13e = 65535
End Sub

Private Sub QueryData_bf5b20()
    Dim sVar_14 As String
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        mField_100 = "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "
        Call OpenRecordsetCon(mField_b8, "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
            "  and adj_amt > 0 ", mRs)
        If Not (mField_b8.RecordCount) Then
            MsgBox "Please First Delete Data " & ctl_4b0.Value & "From Bill To Bill Adjustment" & _
                "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & "  and vchno = '" & _
                cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "For Vch No  :  " & _
                cbo_no_1.Text, 64, "Bill 2 Bill Entry Found"
        Else
            sVar_14 = "00011000001"
            Call Proc_00706b80()
            mField_170 = "Edit"
            Call Proc_00705630()
            If mField_166 = -1 Then
                mField_54.MoveFirst
            Else
            End If
        End If
    End If
End Sub

Private Sub Proc_00bf6a20()
    mField_170 = "INQ."
    mField_6c.MoveFirst
End Sub

Private Sub SaveRecord_bf6db0()
    Dim sSqlQuery As String
    Dim sVar_1f4 As String
    Dim vVar_dc As Variant
    mField_100 = "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "
    Call OpenRecordsetCon(mField_b8, "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & _
        "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 ", mRs)
    If Not (mField_b8.RecordCount) Then
        mField_100 = "select * from payhist " & "where bt2 = '" & ctl_4b0.Value & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_d8, "select * from payhist " & "where bt2 = '" & ctl_4b0.Value & "' " & _
            "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
            "' ", mRs)
        mField_100 = ""
        Do
            If Not mField_d8.EOF Then
                mField_100 = mField_d8!our_vchno & "'"
                mField_d8.MoveNext
            End If
        Loop
    End If
    MsgBox "Please First Delete Data " & mField_d8!our_vchno & "From Bill To Bill Adjustment" & _
        "select * from payhist " & "where bt2 = '" & ctl_4b0.Value & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "For Vch No  :  " & cbo_no_1.Text & _
        vVar_dc & "Receipt No : " & mField_d8!our_vchno & "'", 64, "Bill 2 Bill Entry Found"
    MsgBox "Do You Want To Delete Current Record " & mField_d8!our_vchno & "Please First Delete Data " & _
        mField_d8!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & _
        mField_6c!VchNo, 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & mField_d8!our_vchno & "Please First Delete Data " & mField_d8!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & mField_6c!VchNo, 36, "Confirmation" = 7 Then
        mRs.BeginTrans
        sVar_1f4 = gVar_18931dc
        If gVar_18931dc = "Y" Then
            If mRsTemp!no_1 = Val(cbo_no_1.Text) Then
                If gVar_18931dc = 0x4f0e7c Then
                    Call OpenRecordsetCon(mField_44, "", mRs)
                    If Not (mField_44.RecordCount) Then
                        mField_44!no_1 = (mField_44!no_1 - 1)
                        Call OpenRecordsetCon(mField_44, "", mRs)
                        mField_44!no_1 = (mField_44!no_1 - 1)
                        mField_44.Update
                    End If
                End If
            End If
        End If
    End If
    mField_170 = "INQ."
    mField_6c.MoveLast
    mField_170 = "INQ."
    sSqlQuery = "select * from trantypeser "
End Sub

Private Sub SaveRecord_bf90c0()
    Dim sVar_20 As String
    Dim sVar_38 As String
    Dim vVar_44 As Variant
    Dim vVar_6c As Variant
    Dim vVar_9c As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_9c, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 8 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_no_1) <> 8 Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem vVar_44
        Do
            Do
                If "" = Trim(ctl_4b0.Value) <> 8 Then
                    MsgBox "Transaction Type Required", 64, "Message"
                    Do
                        Do
                            If "" = Trim(ctl_4a8.Value) Then
                                MsgBox "Tax Code Required", 64, "Message"
                            End If
                        Loop
                        If "" = Trim(ctl_4a4.Value) <> 8 Then
                            MsgBox "Book Name Required", 64, "Message"
                        End If
                    Loop
                End If
                MsgBox "All Item Not Connect With Same A/c ..Please Check Item", 64, "Message"
                If vVar_44.Value <> "Cash" Then
                    mField_58.MoveFirst
                    mField_58.Find 15 & ctl_4a4.Value & "'"
                Else
                    mSql.MoveFirst
                    mSql.Find 15 & ctl_4a4.Value & "'"
                End If
                mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '98' " & _
                    "order by bt,tran_type,vchno"
                Set mField_70 = New ADODB.Recordset
                mField_70.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '98' " & _
                    "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno"
                Set mField_70 = New ADODB.Recordset
                mField_70.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                    "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                    "' " & "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                If Not (mField_70.RecordCount) Then
                    MsgBox "Voucher No Already Exist" & "PU" & "Please Submit Another Voucher No ", 64, "Message"
                End If
            Loop
        Loop
    End If
    If txt_4d8.Value <> 1 Then
        MsgBox "Please Enter Item Detail", 64, "Message"
    Else
        mRs.BeginTrans
        If mField_160 = "Purchase" Then
            mRsAux.MoveFirst
        Else
            mRsAux.MoveFirst
            mRsAux.Find "Prog_name = 'SL'"
        End If
        mRsAux!no_1 = Val(vVar_44.Text)
        mRsAux.Update
        If gVar_18931dc = "Y" Then
            If mRsTemp!no_1 > Val(cbo_no_1.Text) Then
                mRsTemp!no_1 = Val(cbo_no_1.Text)
            End If
        Else
            If mField_44!no_1 > Val(Mid(mRsTemp!no_1, 7, 4)) Then
                mField_44!no_1 = Val(Mid(mField_44, 7, 4))
            End If
            mField_44.Update
        End If
        mRsAux.MoveFirst
        mRsAux.Find "Prog_name = 'PTLSrNo'"
        mRsAux!no_1 = mField_f0
        mRsAux.Update
        If mField_ec <> 0 Then
            mField_e0.Close
            mField_e0.Open "Select * from sauda where SaudaDocNo = " & _
                cbo_49c.Value, mRs, adOpenDynamic, adLockOptimistic
            mField_e0!purlot = vVar_6c
            If mField_e0!nooflot >= 0 Then
                mField_e0!0x52c874 = "Y"
            End If
            mField_e0.Update
        End If
        If mField_170 = "Edit" Then
            mRs.BeginTrans
        End If
        sVar_20 = mField_170
        sVar_38 = "11100111111"
        Call Proc_00706b80()
        mField_170 = "INQ."
        mRs.CommitTrans
        mField_6c.MoveFirst
        mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
        mField_6c.Find "vchno = '" & vVar_44.Text & "'"
        Call Proc_00705630()
    End If
End Sub

Private Sub QueryData_bfc6d0()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_48 As Variant
    Dim vVar_e4 As Variant
    sVar_14 = "10000000001"
    Call Proc_00706b80()
    If 0x4f9dc0 = 0 Then
        mField_140 = 65535
    End If
    If mField_166 = -1 Then
        mField_168 = ""
        If "" = "" Then
            MsgBox "Pl. First Connect BOOK With A/c Code  Using Transaction Setup", 64, "Code Not Define"
        End If
    End If
    Do
        cbo_4ac.Value = ""
    Loop
    Do
        If ('IAT', '__vbaVarDup') <= mField_68 Then
            If cbo_4ac.Value = "id_no = '" & cbo_4ac.WindowTitle Then
                cbo_4ac.Value = cbo_4ac.Value
            End If
        End If
    Loop
    CrystalReport_4a0.Value = vVar_48
    mField_100 = "Select * from ExcPla " & "where bt = '" & "' " & "  and vchno = '" & _
        IIf("+" = 0, "Cash", "Credit") & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & vVar_e4 & _
        "' " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    mField_100 = "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & "' " & "  and a.id_no = '" & _
        IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_a8, "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & "' " & _
        "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.addons = b.addons ", mRs)
    mField_100 = "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & "' " & _
        "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_b0, "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & _
        "' " & "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & _
        "  and a.addons = b.addons ", mRs)
    mField_100 = "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & "  and a.id_no = '" & _
        IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.itemcode = b.itemcode"
    Call OpenRecordsetCon(mField_b4, "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & _
        "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.itemcode = b.itemcode", mRs)
    Do
        txt_4d8.WindowTitle = ((0 + 1) + 1)
        txt_4d8.Value = mField_b4!Name
        txt_4d8.Value = mField_b4!UNIT
        txt_4d8.Value = Format(mField_b4!tran_qty, "#####0.000")
        txt_4d8.Value = Format(mField_b4!tran_nos, "#####0.000")
        txt_4d8.Value = Format(mField_b4!pcs, "#####0.000")
        txt_4d8.Value = "Qty."
        txt_4d8.Value = Format(mField_b4!unit_rate, "######0.00")
        txt_4d8.Value = Format(mField_b4!Value, "######0.00")
        txt_4d8.Value = mField_b4!itemcode
        txt_4d8.Value = mField_b4!acc_code
        txt_4d8.Value = Format(mField_b4!OTHER_AMT, "######0.00")
        txt_4d8.Value = Format(mField_b4!other_rate, "######0.00")
        txt_4d8.Value = Format(mField_b4!gross_qty, "#####0.000")
        txt_4d8.Value = mField_b4!Naration
        txt_4d8.Value = mField_b4!stock_flag
        txt_tran_qty.Text = Format((Val(txt_tran_qty.Text) + mField_b4!tran_qty), "#####0.000")
        mField_150 = mField_b4!Value
        mField_168 = mField_b4!Value
    Loop
    If mField_166 <> 0 Then
        mField_54.MoveFirst
        If Not mField_b4.EOF Then
            txt_Name.Text = mField_54!Name
        Else
        End If
    End If
    ctl_4bc.WindowTitle = 1
    mField_100 = "select a.*,b.name from ptlr a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and vchno = '" & mField_6c!VchNo & "' " & "  and tran_type = '" & mField_6c!tran_type & "' " & _
        "  and a.itemcode = b.itemcode " & "order by line_no"
    Call OpenRecordsetCon(mField_a4, "select a.*,b.name from ptlr a, item b " & "where bt = '" & _
        IIf(0, "PU", "SL") & "' " & "  and vchno = '" & mField_6c!VchNo & "' " & "  and tran_type = '" & _
        mField_6c!tran_type & "' " & "  and a.itemcode = b.itemcode " & "order by line_no", mRs)
    Do
        If Not mField_a4.EOF Then
            ctl_4bc.WindowTitle = 0
            ctl_4bc.Value = mField_a4!Name
            ctl_4bc.Value = mField_a4!Type
            ctl_4bc.Value = Format(mField_a4!pcs, "####0.000")
            ctl_4bc.Value = Format(mField_a4!mtrs, "#####0.000")
            ctl_4bc.Value = mField_a4!itemcode
            ctl_4bc.Value = mField_a4!acc_code
            ctl_4bc.Value = mField_a4!Line_No
            mField_a4.MoveNext
        End If
    Loop
    Do
        If Not mField_a8.EOF Then
            ctl_4d4.WindowTitle = ((0 + 1) + 1)
            ctl_4d4.Value = Format((0 + 1), "JV")
            ctl_4d4.Value = IIf(0x4f9a8c = mField_a8!Type, "+ Add", "- Less")
            ctl_4d4.Value = mField_a8!Name
            ctl_4d4.Value = Format(mField_a8!uom, "##0.00")
            ctl_4d4.Value = Format(mField_a8!amount, "######0.00")
            ctl_4d4.Value = mField_a8!addons
            ctl_4d4.Value = mField_a8!acc_code
            mField_a8.MoveNext
        End If
    Loop
    txt_Type.Text = "0.00"
    Do
        If Not mField_b0.EOF Then
            ctl_4e8.WindowTitle = 0
            ctl_4e8.Value = Format(mField_14e, "JV")
            ctl_4e8.Value = IIf(0x4f9a8c = mField_b0!Type, "+ Add", "- Less")
            ctl_4e8.Value = mField_b0!Name
            ctl_4e8.Value = Format(mField_b0!uom, "##0.00")
            ctl_4e8.Value = Format(mField_b0!amount, "######0.00")
            ctl_4e8.Value = mField_b0!addons
            If 0x4f9a8c = Left(Trim(ctl_4e8.Value), 1) Then
            Else
                txt_Type.Text = CStr(0)
            End If
            mField_b0.MoveNext
        End If
    Loop
    txt_Type.Text = Format(Val(txt_Type.Text), "#####0.00")
    Call Proc_007076e0()
End Sub

Private Sub Proc_00c054a0()
    Call Proc_00705d30()
    txt_4d8.WindowTitle = 1
    ctl_4d4.WindowTitle = 1
    ctl_4e8.WindowTitle = 1
    ctl_4cc.WindowTitle = 1
    ctl_4d0.WindowTitle = 1
End Sub

Private Sub AddRecord_c05660()
    Dim sSqlQuery As String
    Dim sVar_74 As String
    Dim sVar_78 As String
    Dim vVar_464 As Variant
    Dim vVar_468 As Variant
    Dim vVar_84 As Variant
    Dim vVar_90 As Variant
    ctl_4a4.ReportFileName = "acc_code"
    mField_4c.MoveFirst
    mField_4c.Find "name = '" & ctl_4a4.Value & "'"
    If mField_4c.EOF Then
        MsgBox "Account Name Not Found In Master", 64, "Message"
    End If
    If "" <> Trim(cbo_32c) Then
        cbo_4ac.Value = 8
    End If
    mRsTemp.MoveFirst
    mRsTemp.Find 15 & ctl_4b0.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    End If
    mField_94.AddNew
    mField_94!bt = vVar_84.Value
    mField_94!id_no = cbo_SaleMeter.Text
    mField_94!VchNo = vVar_84.Text
    mField_94!vchdate = vVar_84.Value
    mField_94!refno = cbo_31c.Text
    mField_94!refdate = vVar_84.Value
    mField_94!acc_code = ctl_4a4.Value
    mField_94!goodamt = Val(ctl_4d0.Value)
    mField_94!AddAmt = Val(ctl_4d0.Value)
    mField_94!lessamt = Val(ctl_4d0.Value)
    mField_94!NetAmt = Val(ctl_4d0.Value)
    mField_94!taxcode = mField_88!taxcode
    mField_94!tran_type = mRsTemp!tran_type
    If CrystalReport_4a0.Value <> 0 Then
        mField_94!agentcode = Val(CrystalReport_4a0.Value)
    End If
    If vVar_84.Value <> "Cash" Then
    Else
        mField_94!PayMode = "-"
    End If
    If 0.WindowTitle <> 1 Then
        Do
            If 1 <= vVar_464 Then
                mField_98.AddNew
                mField_98!bt = vVar_84.Value
                mField_98!id_no = cbo_SaleMeter.Text
                mField_98!VchNo = vVar_84.Text
                mField_98!Type = Left(0.Value, 1)
                mField_98!addons = 0.Value
                mField_98!uom = Val(0.Value)
                mField_98!amount = Val(0.Value)
                mField_98!acc_code = 0.Value
                mField_98!tran_type = mRsTemp!tran_type
                mField_98.Update
            End If
        Loop
    End If
    If 0.WindowTitle <> 1 Then
        Do
            If 1 <= vVar_468 Then
                mField_ac.AddNew
                mField_ac!bt = vVar_84.Value
                mField_ac!id_no = cbo_SaleMeter.Text
                mField_ac!VchNo = vVar_84.Text
                mField_ac!Type = Left(0.Value, 1)
                mField_ac!addons = 0.Value
                mField_ac!uom = Val(0.Value)
                mField_ac!amount = Val(0.Value)
                mField_ac!tran_type = mRsTemp!tran_type
                mField_ac.Update
            End If
        Loop
    End If
    mField_6c.AddNew
    mField_6c!bt = vVar_84.Value
    mField_6c!id_no = cbo_SaleMeter.Text
    mField_6c!VchNo = vVar_84.Text
    mField_6c!vchdate = vVar_84.Value
    mField_6c!refdate = ctl_4b4.Value
    mField_6c!refno = cbo_31c.Text
    mField_6c!acc_code = vVar_84.Value
    mField_6c!Naration = cbo_320.Text
    mField_6c!tran_type = mRsTemp!tran_type
    mField_6c!entry_date = mRsTemp!tran_type
    mField_6c!taxcode = mField_88!taxcode
    mField_6c!userid = 8
    mField_6c!tran_amt = Val(ctl_4d0.Value)
    If mField_160 = "Purchase" Then
    Else
        mField_6c!dbcr = "C"
    End If
    mField_6c!agentcode = Val(vVar_84.Value)
    mField_6c.Update
    Do
        If "" <> Trim(cbo_4ac.Value) Then
            mField_68.AddNew
            mField_68!bt = vVar_84.Value
            mField_68!id_no = cbo_SaleMeter.Text
            mField_68!VchNo = vVar_84.Text
            mField_68!tran_type = mRsTemp!tran_type
            mField_68!remcode = cbo_4ac.Value
            mField_68!remark = cbo_4ac.Value
            mField_68.Update
        End If
    Loop
    Call PostLedgerVoucher()
    mField_100 = 2 & ctl_4b0.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and vchno = '" & vVar_90.Text & "'"
    Call OpenRecordsetCon(mField_b8, 2 & ctl_4b0.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
        "' " & "  and vchno = '" & vVar_90.Text & "'", mRs)
    If Not (mField_b8.RecordCount) Then
        mField_b8.AddNew
    End If
    mField_b8!bt = ctl_4b0.Value
    mField_b8!id_no = cbo_SaleMeter.Text
    mField_b8!VchNo = vVar_84.Text
    mField_b8!vchdate = vVar_84.Value
    mField_b8!refno = cbo_31c.Text
    mField_b8!refdate = vVar_84.Value
    mField_b8!acc_code = ctl_4a4.Value
    mField_b8!tran_amt = Val(ctl_4d0.Value)
    mField_b8!tran_type = mRsTemp!tran_type
    mField_b8.Update
    mField_9c.AddNew
    mField_9c!Line_No = -2208
    mField_9c!bt = vVar_84.Value
    mField_9c!id_no = cbo_SaleMeter.Text
    mField_9c!VchNo = vVar_84.Text
    mField_9c!itemcode = txt_4d8.Value
    mField_9c!UNIT = txt_4d8.Value
    mField_9c!tran_qty = txt_4d8.Value
    mField_9c!tran_nos = Val(txt_4d8.Value)
    mField_9c!pcs = Val(txt_4d8.Value)
    mField_9c!rate_per = Left(txt_4d8.Value, 1)
    mField_9c!unit_rate = txt_4d8.Value
    mField_9c!Value = txt_4d8.Value
    mField_9c!acc_code = txt_4d8.Value
    mField_9c!tran_type = mRsTemp!tran_type
    mField_9c!OTHER_AMT = txt_4d8.Value
    mField_9c!other_rate = Val(txt_4d8.Value)
    mField_9c!gross_qty = Val(txt_4d8.Value)
    mField_9c!Naration = txt_4d8.Value
    mField_9c!TopRecNo = txt_4d8.Value
    mField_9c!TopCut = Val(txt_4d8.Value)
    mField_9c!TopPcs = Val(txt_4d8.Value)
    mField_9c!TopMtr = Val(txt_4d8.Value)
    mField_9c!BotRecNo = txt_4d8.Value
    mField_9c!BotCut = Val(txt_4d8.Value)
    mField_9c!BotPcs = Val(txt_4d8.Value)
    mField_9c!BotMtr = Val(txt_4d8.Value)
    mField_9c!DupRecNo = txt_4d8.Value
    mField_9c!DupCut = Val(txt_4d8.Value)
    mField_9c!DupPcs = Val(txt_4d8.Value)
    mField_9c!DupMtr = Val(txt_4d8.Value)
    mField_9c!stock_flag = txt_4d8.Value
    mField_9c!SRNO = mField_f0
    mField_e0.Close
    mField_e0.Open "Select * from Item Where Item.ItemCode = " & _
        CStr(Val(txt_4d8.Value)), "", adOpenUnspecified, adLockUnspecified
    If mField_e0.EOF Then
        mField_e0.MoveFirst
        mField_e0!TotSalePcs = (mField_e0!TotSalePcs + Val(txt_4d8.Value))
        mField_e0!TotSaleMts = (mField_e0!TotSaleMts + Val(txt_4d8.Value))
        mField_e0.Update
        mField_e0.Close
        mField_e0.Open "Select * from Item Where Item.ItemCode = " & _
            CStr(Val(txt_4d8.Value)), "", adOpenUnspecified, adLockUnspecified
        mField_e0!TotSalePcs = (mField_e0!TotSalePcs + Val(txt_4d8.Value))
        mField_e0!TotSaleMts = (mField_e0!TotSaleMts + Val(txt_4d8.Value))
        mField_e0.Update
        mField_e0.Close
        mField_e0.Open "Select * from Item Where Item.ItemCode = " & _
            CStr(Val(txt_4d8.Value)), "", adOpenUnspecified, adLockUnspecified
        mField_e0!TotSalePcs = (mField_e0!TotSalePcs + Val(txt_4d8.Value))
        mField_e0!TotSaleMts = (mField_e0!TotSaleMts + Val(txt_4d8.Value))
        mField_e0.Update
    End If
    mField_9c.Update
    mField_7c.Requery
    mField_7c.MoveFirst
    mField_7c.Find "itemcode = " & txt_4d8.Value
    mField_80.AddNew
    mField_80!id_no = cbo_SaleMeter.Text
    mField_80!itemcode = txt_4d8.Value
    mField_80!bt = ctl_4b0.Value
    mField_80!tran_type = mRsTemp!tran_type
    mField_80!tran_date = Date
    mField_80!doc_no = cbo_no_1.Text
    mField_80!doc_date = vVar_84.Value
    mField_80!acc_code = txt_4d8.Value
    mField_80!old_bal = mField_7c!cl_st
    If 0x511dc4 = mField_7c!unit_code Then
    Else
        mField_80!tran_qty = Val(txt_4d8.Value)
    End If
    mField_80!tran_qty_nos = Val(txt_4d8.Value)
    If mField_160 = "Purchase" Then
        If 0x511dc4 = mField_7c!unit_code Then
        Else
            mField_7c!cl_st = (1!cl_st + Val(txt_4d8.Value))
        End If
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock + Val(txt_4d8.Value))
        mField_7c!qtymtrpur = (mField_7c!qtymtrpur + Val(txt_4d8.Value))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock + Val(txt_4d8.Value))
    Else
        If 0x511dc4 = txt_4d8.Value Then
        Else
            mField_7c!cl_st = (mField_7c!qtypcspur - Val(txt_4d8.Value))
        End If
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock - Val(txt_4d8.Value))
        mField_7c!qtymtrSold = (mField_7c!qtymtrSold + Val(txt_4d8.Value))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock - Val(txt_4d8.Value))
        mField_7c!qtypcssold = (mField_7c!qtypcssold + Val(txt_4d8.Value))
    End If
    mField_7c.Update
    mField_a0.AddNew
    mField_a0!bt = vVar_84.Value
    mField_a0!id_no = cbo_SaleMeter.Text
    mField_a0!tran_type = mRsTemp!tran_type
    mField_a0!Line_No = mRsTemp
    mField_a0!VchNo = cbo_no_1.Text
    mField_a0!itemcode = ctl_4bc.Value
    mField_a0!acc_code = ctl_4bc.Value
    mField_a0!pcs = Val(ctl_4bc.Value)
    mField_a0!mtrs = Val(ctl_4bc.Value)
    mField_a0!Type = Left(ctl_4bc.Value, 1)
    mField_7c.Find "itemcode = " & ctl_4bc.Value
    mField_80.AddNew
    mField_80!id_no = cbo_SaleMeter.Text
    mField_80!itemcode = ctl_4bc.Value
    mField_80!bt = ctl_4b0.Value
    mField_80!tran_type = mRsTemp!tran_type
    mField_80!tran_date = Date
    mField_80!doc_no = cbo_no_1.Text
    mField_80!doc_date = vVar_84.Value
    mField_80!acc_code = ctl_4bc.Value
    mField_80!old_bal = mField_7c!cl_st
    If 0x511dc4 = mField_7c!unit_code Then
    Else
        mField_80!tran_qty = Val(ctl_4bc.Value)
    End If
    mField_80!tran_qty_nos = Val(txt_4d8.Value)
    If mField_160 = "Purchase" Then
        If 0x511dc4 = mField_7c!unit_code Then
        Else
            mField_7c!cl_st = (txt_4d8!cl_st + Val(ctl_4bc.Value))
        End If
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock + Val(ctl_4bc.Value))
        mField_7c!qtymtrpur = (mField_7c!qtymtrpur + Val(ctl_4bc.Value))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock + Val(txt_4d8.Value))
    Else
        If 0x511dc4 = txt_4d8.Value Then
        Else
            mField_7c!cl_st = (mField_7c!qtypcspur - Val(ctl_4bc.Value))
        End If
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock - Val(ctl_4bc.Value))
        mField_7c!qtymtrSold = (mField_7c!qtymtrSold + Val(ctl_4bc.Value))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock - Val(txt_4d8.Value))
        mField_7c!qtypcssold = (mField_7c!qtypcssold + Val(txt_4d8.Value))
    End If
    mField_7c.Update
    mField_94!tran_qty = (0 + mField_9c!tran_qty)
    mField_94!tran_nos = ((0 + mField_9c!tran_qty) + mField_9c!tran_nos)
    mField_94.Update
    Call PostLedgerVoucher()
    If 1 <= 4 Then
        Call PostLedgerVoucher()
    End If
    mField_100 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        vVar_84.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"
    vVar_84.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        vVar_84.Text & "' " & "  and tran_type = '98' " & _
        "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_100 = "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & _
        "order by bt,vchno"
    Set mField_c8 = New ADODB.Recordset
    mField_c8.Open "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & _
        "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    If Not (mField_c8.RecordCount) Then
        mField_c8.AddNew
    End If
    mField_c8!bt = ctl_4b0.Value
    mField_c8!id_no = 0x4f8fd4 & Right(mField_7c, 9)
    mField_c8!VchNo = cbo_no_1.Text
    mField_c8!tran_type = mField_bc!tran_type
    mField_c8!tran_type2 = mRsTemp!tran_type
    mField_c8!tran_amt = Val(cbo_434.Text)
    mField_c8.Update
    vVar_84.AddNew
    vVar_84!bt = ctl_4b0.Value
    vVar_84!id_no = 0x4f8fd4 & Right(mRsTemp, 9)
    vVar_84!VchNo = cbo_no_1.Text
    vVar_84!vchdate = vVar_84.Value
    vVar_84!refdate = vVar_84.Value
    vVar_84!refno = cbo_31c.Text
    vVar_84!acc_code = vVar_84.Value
    vVar_84!Naration = cbo_320.Text
    vVar_84!tran_type = mField_bc!tran_type
    vVar_84!entry_date = mField_bc!tran_type
    vVar_84!taxcode = mField_88!taxcode
    vVar_84!userid = 8
    vVar_84!tran_amt = Val(vVar_84.Text)
    If mField_160 = "Purchase" Then
    Else
        vVar_84!dbcr = "C"
    End If
    mField_6c!agentcode = Val(CrystalReport_4a0.Value)
    vVar_84.Update
    sVar_78 = 0x4f8fdc
    sVar_74 = "Exc PLA"
    Call PostLedgerVoucher()
    sVar_78 = 0x4f8fdc
    sVar_74 = "Exc PLA"
    Call PostLedgerVoucher()
    mRsTemp.MoveFirst
    mRsTemp.Find "tran_type = '" & mField_6c!tran_type & "'"
    sSqlQuery = "select * from billhist "
End Sub

Private Sub Proc_00c1d640()
    txt_4d8.WindowTitle = 1
    mField_11c = 0
    Do
        txt_4d8.Value = 0.Text
    Loop
    txt_4d8.Value = "ITEM CODE"
    txt_4d8.Value = "ACC. CODE"
    txt_4d8.Value = "Other Amt"
    txt_4d8.Value = "Other Rate"
    txt_4d8.Value = "Gross Qty."
    txt_4d8.Value = "Narration"
    txt_4d8.Value = "Stock Flag"
    txt_4d8.Value = 0
    txt_4d8.Value = 1200
    txt_4d8.Value = 2000
    txt_4d8.Value = 0
    ctl_4d4.WindowTitle = 1
    mField_12c = 0
    Do
        ctl_4d4.Value = 0.Text
    Loop
    ctl_4d4.Value = "Addons"
    ctl_4d4.Value = "Acc.Code"
    ctl_4d4.Value = 0
    ctl_4e8.WindowTitle = 1
    mField_12c = 0
    Do
        ctl_4e8.Value = 0.Text
    Loop
    ctl_4e8.Value = "Addons"
    ctl_4e8.Value = 0
    ctl_4cc.WindowTitle = 1
    ctl_4cc.Value = "Description"
    ctl_4cc.Value = "Value"
    ctl_4cc.Value = "Addons"
    ctl_4cc.Value = 3000
    ctl_4cc.Value = 2000
    ctl_4d0.WindowTitle = 1
    ctl_4d0.Value = "Description"
    ctl_4d0.Value = "Value"
    ctl_4d0.Value = 3000
    ctl_4d0.Value = 2000
    ctl_4bc.WindowTitle = 1
    ctl_4bc.Value = "Row Item"
    ctl_4bc.Value = "Type"
    ctl_4bc.Value = "pcs"
    ctl_4bc.Value = "Mtrs."
    ctl_4bc.Value = "Item Code"
    ctl_4bc.Value = "Acc Code"
    ctl_4bc.Value = "Linr_no"
    ctl_4bc.Value = 3570
    ctl_4bc.Value = 1460
    ctl_4bc.Value = 1000
    ctl_4bc.Value = 0
End Sub

Private Sub QueryData_c1fa70()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_50 As Variant
    Dim vVar_a0 As Variant
    Dim vVar_e0 As Variant
    mField_100 = "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '" & vVar_a0 & "' "
    Set rs_24 = New ADODB.Recordset
    Do
        Do
            mField_184 = mField_48
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    mField_100 = "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & _
        "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'"
    Do
        mField_100 = "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and doc_no = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & _
            "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & _
            "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & _
            "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
            ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & _
            "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & _
            "order by doc_no,tran_type"
        Call OpenRecordsetCon(mField_cc, "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & _
            "' " & "  and doc_no = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & _
            "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & _
            "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & _
            "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
            ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & _
            "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & _
            "order by doc_no,tran_type", mRs)
    Loop
    mField_100 = "select * from ptlr " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & _
        "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete * from billhist " & _
        "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & _
        "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by line_no"
    Call OpenRecordsetCon(mField_a4, "select * from ptlr " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and vchno = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & _
        "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & _
        "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & _
        "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & _
        "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by line_no", mRs)
    mField_100 = "select * from ptlr " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & _
        "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete * from billhist " & _
        "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & _
        "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by line_no"
    Set rs_24 = New ADODB.Recordset
    mField_100 = "select * from ptlr " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & _
        "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & _
        "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete * from billhist " & _
        "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & _
        vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & _
        "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by line_no"
    Set rs_24 = New ADODB.Recordset
    Do
        Do
            mField_184 = mField_48
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    mField_100 = "select * from inf " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_24 = New ADODB.Recordset
    sSqlQuery = "Select * from ExcPla "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_00c29e40()
    If ctl_4a8.Value = 0 Then
        mField_88.MoveFirst
        mField_88.Find "name = '" & ctl_4a8.Value & "'"
        If mField_88.EOF Then
            MsgBox "Tax Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub DeleteRecord_c2a1d0()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    mField_100 = "delete from billprn"
    mField_100 = "delete from billprnH"
    MsgBox "Invalid Transaction Type", 64, "Message"
    Do
        mField_100 = "select * from billprn " & "order by bt,tran_type,vchno"
        Call OpenRecordsetCon(rs_14, "select * from billprn " & "order by bt,tran_type,vchno", mRs)
        mField_100 = "select * from billprnH " & "order by bt,tran_type,vchno"
        Call OpenRecordsetCon(rs_1c, "select * from billprnH " & "order by bt,tran_type,vchno", mRs)
        mField_100 = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and tran_type = '" & "' " & "  and vchno between '" & "select * from billprnH " & _
            "order by bt,tran_type,vchno" & "' and '" & "name = '" & ctl_4b0.Value & "' " & _
            "order by bt,vchno"
        Set rs_24 = New ADODB.Recordset
        mField_100 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and a.tran_type = '" & "' " & "  and vchno between '" & 8 & "' and '" & "' " & _
            "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
        Set rs_18 = New ADODB.Recordset
        mField_100 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & _
            "  and a.addons = b.addons " & "order by bt,vchno"
        Set rs_20 = New ADODB.Recordset
        Do
            mField_100 = "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
                "  and tran_type = '" & "' " & "  and vchno = '" & "' " & "order by remCode"
            Set rs_34 = New ADODB.Recordset
        Loop
    Loop
End Sub

Private Sub QueryData_c2fc80()
    Dim vVar_d0 As Variant
    cbo_4ac.WindowTitle = 0
    mField_100 = "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_5c, "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If Not mField_5c.EOF Then
            cbo_4ac.WindowTitle = cbo_4ac.WindowTitle
            cbo_4ac.Value = mField_5c!remcode
            cbo_4ac.Value = mField_5c!ShortName
            cbo_4ac.Value = 315
            mField_5c.MoveNext
        End If
    Loop
    cbo_4ac.Value = 0
    cbo_4ac.Value = 1500
    cbo_4ac.Value = 3500
    mField_100 = "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_60, "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If Not mField_60.EOF Then
            If 0x511ca0 = mField_60!remcode Then
                If 1 = mField_60!Status Then
                Else
                    If 1 = mField_60!Status Then
                        CrystalReport_4a0.Value = vVar_d0
                    Else
                        CrystalReport_4a0.Value = vVar_d0
                    End If
                End If
            End If
            mField_60.MoveNext
        End If
    Loop
End Sub
