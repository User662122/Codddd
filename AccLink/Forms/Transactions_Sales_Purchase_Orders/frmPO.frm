VERSION 5.00
Begin VB.Form frmPO
   Caption         =   "frmPO"
   Begin VB.Label lbl_2fc
   End
   Begin VB.CommandButton cmd_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.CommandButton cmd_320
   End
   Begin VB.Label lbl_324
   End
   Begin VB.Label lbl_330
   End
   Begin VB.Label lbl_334
   End
   Begin VB.ComboBox cbo_tran_type
   End
   Begin VB.ComboBox cbo_tax_inv_no
   End
   Begin VB.ComboBox cbo_Name
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_uid
   End
   Begin VB.ComboBox cbo_refno
   End
   Begin VB.TextBox txt_368
   End
   Begin VB.TextBox txt_36c
   End
   Begin VB.TextBox txt_370
   End
   Begin VB.TextBox txt_374
   End
   Begin VB.TextBox txt_cl_dbcr
   End
   Begin VB.TextBox txt_cl_bal
   End
   Begin VB.TextBox txt_388
   End
   Begin VB.CommandButton cmd_390
   End
   Begin MSComCtl2.DTPicker dtp_394
   End
   Begin VB.ComboBox cbo_39c
   End
   Begin MSComCtl2.DTPicker dtp_3a0
   End
   Begin VB.ComboBox cbo_3a4
   End
   Begin MSComctlLib.ProgressBar prg_addon_flag
   End
   Begin VB.TextBox txt_3ac
   End
   Begin VB.TextBox txt_3b0
   End
   Begin VB.TextBox txt_3b4
   End
   Begin VB.ComboBox cbo_3bc
   End
   Begin MSComCtl2.DTPicker dtp_3c0
   End
   Begin VB.ComboBox cbo_3c4
   End
   Begin MSComctlLib.ProgressBar prg_3c8
   End
   Begin VB.ComboBox cbo_3d4
   End
   Begin MSComCtl2.DTPicker dtp_3d8
   End
   Begin VB.ComboBox cbo_3dc
   End
   Begin MSComCtl2.DTPicker dtp_3e0
   End
   Begin VB.CommandButton cmd_3e8
   End
   Begin VB.ComboBox cbo_3ec
   End
   Begin VB.CommandButton cmd_3f0
   End
   Begin VB.ComboBox cbo_3f4
   End
   Begin VB.CommandButton cmd_3f8
   End
   Begin VB.ComboBox cbo_3fc
   End
   Begin VB.ComboBox cbo_400
   End
   Begin VB.ComboBox cbo_404
   End
   Begin VB.ComboBox cbo_408
   End
   Begin MSComCtl2.DTPicker dtp_40c
   End
   Begin VB.ComboBox cbo_tran_nos
   End
   Begin VB.ComboBox cbo_tran_qty
   End
   Begin VB.ComboBox cbo_tran_qty_418
   End
   Begin VB.ComboBox cbo_line_roundoff
   End
   Begin VB.ComboBox cbo_srate
   End
   Begin VB.TextBox txt_tran_nos
   End
   Begin VB.TextBox txt_428
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_434
   End
   Begin VB.TextBox txt_438
   End
   Begin VB.TextBox txt_Value
   End
   Begin VB.TextBox txt_id_no
   End
   Begin MSComctlLib.ProgressBar prg_444
   End
   Begin VB.TextBox txt_Name_44c
   End
   Begin VB.TextBox txt_450
   End
   Begin VB.TextBox txt_458
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_468
   End
   Begin Crystal.CrystalReport CrystalReport_46c
   End
   Begin Crystal.CrystalReport CrystalReport_470
   End
   Begin Crystal.CrystalReport CrystalReport_474
   End
   Begin Crystal.CrystalReport CrystalReport_478
   End
   Begin Crystal.CrystalReport CrystalReport_47c
   End
   Begin Crystal.CrystalReport CrystalReport_484
   End
   Begin Crystal.CrystalReport CrystalReport_490
   End
   Begin Crystal.CrystalReport CrystalReport_498
   End
   Begin Crystal.CrystalReport CrystalReport_4a0
   End
   Begin VB.TextBox txt_4b0
   End
   Begin Crystal.CrystalReport CrystalReport_4b4
   End
   Begin Crystal.CrystalReport CrystalReport_4b8
   End
   Begin Crystal.CrystalReport CrystalReport_4c0
   End
End
Attribute VB_Name = "frmPO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPO (Forms/Transactions_Sales_Purchase_Orders/frmPO.frm)
' SQL/ADO Procs : 64 (Total Procedures in Binary: 154)
' =============================================================================

Private mField_100 As Variant
Private mField_102 As Variant
Private mField_104 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_124 As Variant
Private mField_126 As Variant
Private mField_128 As Variant
Private mField_130 As Variant
Private mField_132 As Variant
Private mField_134 As Variant
Private mField_136 As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_140 As Variant
Private mField_144 As Variant
Private mField_148 As Variant
Private mField_14c As Variant
Private mField_150 As Variant
Private mField_154 As Variant
Private mField_158 As Variant
Private mField_15c As Variant
Private mField_160 As Variant
Private mField_162 As Variant
Private mField_18c As Variant
Private mField_190 As Variant
Private mField_194 As Variant
Private mField_198 As Variant
Private mField_19c As Variant
Private mField_1a0 As Variant
Private mField_1a4 As Variant
Private mField_1b4 As Variant
Private mField_1c0 As Variant
Private mField_1c8 As Variant
Private mField_1cc As Variant
Private mField_1d0 As Variant
Private mField_1d2 As Variant
Private mField_1d4 As Variant
Private mField_1d6 As Variant
Private mField_1d8 As Variant
Private mField_1da As Variant
Private mField_1dc As Variant
Private mField_1de As Variant
Private mField_1e0 As Variant
Private mField_1e2 As Variant
Private mField_1e4 As Variant
Private mField_1e6 As Variant
Private mField_1e8 As Variant
Private mField_1f4 As Variant
Private mField_1fc As Variant
Private mField_204 As Variant
Private mField_208 As Variant
Private mField_20a As Variant
Private mField_20c As Variant
Private mField_20e As Variant
Private mField_210 As Variant
Private mField_21c As Variant
Private mField_22c As Variant
Private mField_22e As Variant
Private mField_230 As Variant
Private mField_234 As Variant
Private mField_23c As Variant
Private mField_23e As Variant
Private mField_248 As Variant
Private mField_24c As Variant
Private mField_24e As Variant
Private mField_250 As Variant
Private mField_258 As Variant
Private mField_25c As Variant
Private mField_260 As Variant
Private mField_264 As Variant
Private mField_26c As Variant
Private mField_270 As Variant
Private mField_274 As Variant
Private mField_278 As Variant
Private mField_27c As Variant
Private mField_280 As Variant
Private mField_282 As Variant
Private mField_284 As Variant
Private mField_288 As Variant
Private mField_29c As Variant
Private mField_2b0 As Variant
Private mField_2b8 As Variant
Private mField_2bc As Variant
Private mField_2c0 As Variant
Private mField_2d0 As Variant
Private mField_2d4 As Variant
Private mField_2d8 As Variant
Private mField_2dc As Variant
Private mField_2e0 As Variant
Private mField_2e4 As Variant
Private mField_2e8 As Variant
Private mField_2ec As Variant
Private mField_2f0 As Variant
Private mField_2f4 As Variant
Private mField_2f8 As Variant
Private mField_300 As Variant
Private mField_304 As Variant
Private mField_308 As Variant
Private mField_30c As Variant
Private mField_310 As Variant
Private mField_318 As Variant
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
Private mField_c As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_d0 As Variant
Private mField_dc As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_f8 As Variant
Private mField_fa As Variant
Private mField_fc As Variant
Private mField_fe As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0176f0d0()
    If mField_4c.RecordCount > 0 Then
        mField_4c.MoveFirst
    End If
    If Not (mField_4c.RecordCount) Then
        mField_c8.Find "acc_code = '" & CrystalReport_47c!acc_code & "'"
    End If
End Sub

Private Sub PrintReport_176f520()
    Dim vVar_1c As Variant
    Dim vVar_3c As Variant
    CrystalReport_47c.Value = vVar_3c
    CrystalReport_47c.ReportFileName = "acc_code"
    If mField_25c = 0x4f52a8 Then
        CrystalReport_47c.Value = vVar_1c
    End If
    mField_e4 = "select * from addr "
    Call OpenRecordset(mField_c8, "select * from addr ")
End Sub

Private Sub QueryData_176f740()
    If cbo_tran_type <> 0 Then
        cbo_tran_type.Text = ""
    End If
    If cbo_Name <> 0 Then
        cbo_Name.Text = "N"
    End If
    If mField_25c = 0x4f52a8 Then
        mField_e4 = "select * from addr " & "where acc_code = '" & cbo_Name!acc_code & "'"
        Call OpenRecordset(mField_c8, "select * from addr " & "where acc_code = '" & cbo_Name!acc_code & "'")
    End If
End Sub

Private Sub Proc_0176fcd0()
    Dim vVar_40 As Variant
    If "" = Trim(CrystalReport_47c.Value) Then
    Else
        mSql.MoveFirst
        MsgBox "Please Select Account Name From List", 64, "Message"
        mField_4c.Find CrystalReport_47c.Value
        If mField_4c.EOF Then
            MsgBox "Account Name Not Found In Master", 64, "Message"
        Else
            mField_64.Find CStr(Val(CrystalReport_474!agentcode))
            If Not mField_64.EOF Then
                CrystalReport_474.Value = vVar_40
            End If
            mField_314 = mField_64!Name
            CrystalReport_47c.Value = vVar_40
            txt_cl_bal.Text = Format(mField_4c!cl_bal, "#######0.00")
            txt_cl_dbcr.Text = IIf("C" = mField_4c!cl_dbcr, 0x51f400, 0x51f3f4)
            mField_31c = Trim(mField_4c!cl_dbcr)
            mField_c8.Find "acc_code = '" & mField_4c!acc_code & "'"
        End If
    End If
End Sub

Private Sub Proc_01771720()
    If dtp_3d8 = 0 Then
        If "-" <> Left(dtp_3d8.Value, 1) Then
            MsgBox "Please Select From List", 64, "Message"
        End If
    End If
End Sub

Public Sub cboAddIE_LostFocus()
    Dim sVar_34 As String
    Dim vVar_88 As Variant
    If mField_f8 = 1 Then
        ctl_49c.Value = dtp_3d8.Value
        ctl_49c.Value = CrystalReport_4a0.Value
        ctl_49c.Value = cbo_3d4.Text
        ctl_49c.Value = cbo_3dc.Text
        ctl_49c.Value = CrystalReport_4a0.Value
        If "" = Trim(txt_434.Text) Then
            ctl_49c.Value = txt_4b0.Value
        Else
            ctl_49c.Value = txt_434.Text
        End If
        ctl_49c.Value = Left(dtp_3e0.Value, 1)
        Do
            Do
                ctl_49c.Value = ctl_49c.Value
            Loop
        Loop
        ctl_49c.WindowTitle = ctl_49c.WindowTitle
        Me = ctl_49c.WindowTitle
    Else
        Me = (ctl_49c.WindowTitle + 1)
        ctl_49c.WindowTitle = ((ctl_49c.WindowTitle + 1) + 1)
        ctl_49c.Value = Format((ctl_49c.WindowTitle + 1), "JV")
        ctl_49c.Value = dtp_3d8.Value
        ctl_49c.Value = CrystalReport_4a0.Value
        ctl_49c.Value = cbo_3d4.Text
        ctl_49c.Value = cbo_3dc.Text
        ctl_49c.Value = CrystalReport_4a0.Value
        If "" = Trim(txt_434.Text) Then
            ctl_49c.Value = txt_4b0.Value
        Else
            ctl_49c.Value = txt_434.Text
        End If
        ctl_49c.Value = Left(dtp_3e0.Value, 1)
    End If
    CrystalReport_4a0.Value = vVar_88
    cbo_3d4.Text = ""
    cbo_3dc.Text = ""
    txt_434.Text = ""
    sVar_34 = "cboAddIE_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01774af0()
    If " " <> Left(dtp_3e0.Value, 1) Then
        MsgBox "Pl. select from List", 64, "Message"
    End If
End Sub

Private Sub PrintReport_17750b0()
    Dim vVar_48 As Variant
    If Not ("" = Trim(CrystalReport_4a0.Value)) Then
        CrystalReport_4a0.ReportFileName = "addons"
        mField_8c.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
        CrystalReport_4a0.Value = vVar_48
        Do
            If CrystalReport_4a0.Value <> ctl_49c.Value Then
                If mField_f8 = 1 Then
                Else
                    MsgBox "Addons Already Present", 64, "Message"
                End If
            End If
        Loop
        MsgBox "Addons Already Present", 64, "Message"
    End If
End Sub

Private Sub Proc_01776580()
    If Not ("" = Trim(CrystalReport_498.Value)) Then
        mField_90.MoveFirst
        mField_90.Find "name = '" & CrystalReport_498.Value & "'"
        If mField_90.EOF Then
            MsgBox "Other Addons Not Found In Master", 64, "Message"
        Else
        End If
    End If
    MsgBox "Addons Already Present", 64, "Message"
End Sub

Private Sub Proc_01776c40()
    If Not ("" = Trim(CrystalReport_490.Value)) Then
        mField_8c.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
    MsgBox "Addons Already Present", 64, "Message"
End Sub

Private Sub QueryData_17781b0()
    Dim vVar_118 As Variant
    Dim vVar_60 As Variant
    Dim vVar_70 As Variant
    Dim vVar_90 As Variant
    CrystalReport_4b8.Value = vVar_90
    mField_2f0 = 0 = mField_e8
    mField_2f4 = ""
    mField_e4 = ""
    mField_138 = 1
    Do
        If -1 <= -1 Then
            If txt_4b0.Value <> "" Then
                mField_e4 = "(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & _
                    CStr(Val(txt_4b0.Value)) & ") OR "
            End If
        End If
    Loop
    If "" <> Trim("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ") Then
        mField_e4 = Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR "))
    End If
    mField_2f4 = Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & _
        ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & _
        ") OR "))
    If Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) <> "" Then
        mField_2f8 = New Object
        mField_e4 = "select * from chh " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' "
        Call OpenRecordset(mField_d0, "select * from chh " & "where chno = '" & Left("(b.chno = '" & _
            txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_4b0.Value)) & ") OR ")) & "' ")
        If CrystalReport_474.Value <> 0 Then
            If 0 <> mField_d0!agentcode Then
                mField_64.MoveFirst
                CrystalReport_474.Value = vVar_60
            End If
        End If
        mField_e4 = "select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = " & _
            CStr("select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = ") & _
            " "
        Call OpenRecordset(mField_d0, "select * from chl " & "where chno = '" & Left("(b.chno = '" & _
            txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = " & CStr("select * from chl " & _
            "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = ") & " ")
        If Not (mField_d0.RecordCount) Then
            MsgBox "Invalid Challan No / Line", 64, "Message"
        Else
            mField_7c.MoveFirst
            mField_7c.Find "itemcode = " & mField_d0!itemcode
            CrystalReport_4b4.Value = vVar_70
            CrystalReport_4b4.Value = vVar_60
            CrystalReport_4b8.Value = vVar_70
            cbo_tran_nos.Text = mField_d0!tran_nos
            cbo_tran_qty_418.Text = mField_d0!tran_qty
            cbo_tran_qty.Text = CStr(Val(mField_d0!tran_qty))
            dtp_40c.Value = vVar_118
            CrystalReport_4b8.Value = vVar_90
            cbo_srate.AddItem __vbaVarDup
            CrystalReport_4b4.Value = vVar_90
        End If
    End If
End Sub

Private Sub Proc_0177a4a0()
    Dim vVar_74 As Variant
    Dim vVar_94 As Variant
    Dim vVar_98 As Variant
    If Not ("" = Trim(CrystalReport_4b4)) Then
        If mField_208 <> 0 Then
            mField_2bc = 0
            mField_2c0 = 0
        Else
        End If
        If "N" = txt_4b0.Value Then
            If "" <> Trim(CrystalReport_4b4.Value) Then
                cbo_line_roundoff.AddItem vVar_94
                dtp_40c.Value = vVar_98
                dtp_40c.Value = txt_4b0
                If mField_25c = 0x4f52a8 Then
                    cbo_tran_nos.Text = CStr(1)
                    cbo_tran_qty_418.Text = CStr(1)
                End If
                If mField_1da <> 0 Then
                    cbo_3ec.AddItem cmd_3e8
                End If
                If gVar_189328c <> 0 Then
                    cbo_tran_qty.Text = "1.00"
                    cbo_tran_nos.Text = CStr(Val(mField_7c!defa_qty))
                    cbo_tran_qty_418.Text = CStr(Val(mField_7c!defa_qty))
                    dtp_40c.Value = -1
                    cbo_3f4.Text = "0.00"
                    cbo_400.Text = "0.00"
                    cbo_404.Text = "0.00"
                    cbo_3fc.Text = "N"
                    cbo_srate.Text = CStr(Val(mField_7c!srate))
                    cbo_line_roundoff.Text = CStr(Val(CStr(0)))
                    CrystalReport_4b4.Value = vVar_74
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_177be30()
    Dim rs_18 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_78 As Variant
    Dim vVar_88 As Variant
    Dim vVar_f8 As Variant
    If mField_25c = "INQ." Then
        CrystalReport_4b4.Value = vVar_f8
    End If
    If gVar_189328c <> 0 Then
        Do
            MsgBox "InValid BARCODE", 64, "Invalid BARCODE"
            Do
                CrystalReport_4b4.Value = vVar_88
            Loop
            If 1 <> mField_e8 Then
                If mField_2f4 = "" Then
                    CrystalReport_4b8.Value = vVar_78
                End If
                If mField_318 = 1 Then
                    If mField_31c = "" Then
                        mField_e4 = "select * from priselist " & "where bt = '" & mField_274 & "' " & _
                            "  and acc_code = '" & mField_314 & "' " & "  and itemcode = " & _
                            CrystalReport_4b4.Value & " "
                    Else
                        mField_e4 = "select a.* from priselist a, accmst b " & "where a.bt = '" & mField_274 & _
                            "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & mField_31c & _
                            "' " & "  and itemcode = " & CrystalReport_4b4.Value & " " & _
                            "order by format(lstdate,'yyyymmdd')"
                    End If
                    Call OpenRecordsetCon(rs_18, "select a.* from priselist a, accmst b " & "where a.bt = '" & _
                        mField_274 & "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & _
                        mField_31c & "' " & "  and itemcode = " & CrystalReport_4b4.Value & " " & _
                        "order by format(lstdate,'yyyymmdd')", mRs)
                    Set rs_18 = New ADODB.Recordset
                End If
            End If
        Loop
    End If
    If "" <> Trim(mField_13c) Then
        If mField_13c <> CrystalReport_4b4.Value Then
            MsgBox "Privious Item A/c Not Match With Currwnt A/c" & Trim(mField_13c) & _
                "Do You Want To Continue ? ", 36, "A/c Mismatch"
        End If
    End If
    mField_e4 = "select * from catmast where catno = "
    Call OpenRecordsetCon(mField_80, "select * from catmast where catno = ", gCon)
    sSqlQuery = "select a.vchdate,b.unit_rate "
    sSqlQuery = "where a.bt = b.bt "
    sSqlQuery = "order by a.vchdate"
End Sub

Public Sub cboLineIE_LostFocus()
    Dim sVar_34 As String
    Dim vVar_88 As Variant
    ctl_48c.Value = dtp_3a0.Value
    ctl_48c.Value = CrystalReport_490.Value
    ctl_48c.Value = cbo_39c.Text
    ctl_48c.Value = cbo_3a4.Text
    ctl_48c.Value = CrystalReport_490.Value
    If "" = Trim(txt_3b4.Text) Then
        ctl_48c.Value = txt_438.Text
    Else
        ctl_48c.Value = txt_3b4.Text
    End If
    ctl_48c.Value = txt_3b0.Text
    ctl_48c.Value = "N"
    ctl_48c.Value = Left(dtp_394.Value, 1)
    If ctl_48c.Value <> 0x502458 Then
        ctl_48c.Value = " "
    End If
    Do
        Do
            ctl_48c.Value = ctl_48c.Value
        Loop
    Loop
    ctl_48c.WindowTitle = 8
    Do
        If ctl_48c <= ctl_48c Then
            If ctl_48c.Value <> txt_3b0.Text Then
                ctl_48c.Value = 350
            Else
                ctl_48c.Value = 0
            End If
        End If
    Loop
    ctl_48c.WindowTitle = 0
    ctl_48c.Value = Format(0, "JV")
    ctl_48c.Value = dtp_3a0.Value
    ctl_48c.Value = CrystalReport_490.Value
    ctl_48c.Value = cbo_39c.Text
    ctl_48c.Value = cbo_3a4.Text
    ctl_48c.Value = CrystalReport_490.Value
    If "" = Trim(txt_3b4.Text) Then
        ctl_48c.Value = txt_438.Text
    Else
        ctl_48c.Value = txt_3b4.Text
    End If
    ctl_48c.Value = txt_3b0.Text
    ctl_48c.Value = "N"
    ctl_48c.Value = Left(dtp_394.Value, 1)
    CrystalReport_490.Value = vVar_88
    cbo_39c.Text = ""
    cbo_3a4.Text = ""
    txt_3b4.Text = ""
    txt_3ac.Text = cbo_line_roundoff.Text
    Do
        If ctl_48c.Value <> txt_3b0.Text Then
            If 0x4f9a8c = Left(ctl_48c.Value, 1) Then
                txt_3ac.Text = CStr(Val(cbo_3a4.Text))
            Else
                txt_3ac.Text = CStr(Val(ctl_48c.Value))
            End If
        End If
    Loop
    sVar_34 = "cboLineIE_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_1783050()
    Dim rs_20 As ADODB.Recordset
    If mField_25c = 0x4f52a8 Then
        cbo_uid.Text = GetSeries()
        mField_248 = Trim(mRsCheck!Series)
    Else
    End If
    If mField_22e = -1 Then
        If mField_1d8 = 0 Then
            mField_e4 = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
            Set rs_20 = New ADODB.Recordset
            rs_20.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "order by name", mRs, adOpenDynamic, adLockOptimistic
        End If
        rs_20.MoveFirst
        rs_20.Find "acc_code = '" & mField_230 & "'"
    End If
End Sub

Public Sub cboTranType_Validate()
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    Dim vVar_68 As Variant
    If mRsTemp.RecordCount > 0 Then
        mRsTemp.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 0
    End If
    mRsTemp.Find "name = '" & CrystalReport_470.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
    Me = "Y"
    Me = "N"
    If 3 = vVar_48 Then
        mField_1d8 = 65535
    End If
    Me = ""
    mField_138 = 1
    Do
        Me = mField_2d0 & "'" & Mid(vVar_40, vVar_68, 2) & "',"
    Loop
    Me = Left(mField_2d0 & "'" & Mid(vVar_40, vVar_68, 2) & "',", Len(mField_2d0))
    Me = "select * from addons " & "where format(addons,'00') in (" & mField_2d0 & ") " & "order by disp_sr"
    Me = "select * from addons " & "where addons = -1 " & "order by disp_sr"
    Call OpenRecordset("select * from addons " & "where addons = -1 " & _
        "order by disp_sr", "select * from addons " & "where addons = -1 " & "order by disp_sr")
    If mField_22e = -1 Then
        If "" = vVar_40 Then
            MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
        Else
            If mField_25c = "Edit" Then
            Else
                Me = vVar_40
            End If
            Me = vVar_40
            If mField_194 = 0x4f792c Then
                vVar_40.Text = "Rate"
            Else
                vVar_40.Text = 0x503568
            End If
            ctl_49c.Value = vVar_40.Text
            If mField_25c <> "Edit" Then
                Me = "select * from remmstP " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & _
                    vVar_40 & "' " & "order by remcode"
                Call OpenRecordsetCon("select * from remmstP " & "where bt = '" & mField_274 & "' " & _
                    "  and tran_type = '" & vVar_40 & "' " & "order by remcode", "select * from remmstP " & _
                    "where bt = '" & mField_274 & "' " & "  and tran_type = '" & vVar_40 & "' " & _
                    "order by remcode", "select * from remmstP " & "where bt = '" & mField_274 & "' " & _
                    "  and tran_type = '" & vVar_40 & "' " & "order by remcode")
                If mField_60.RecordCount <= 0 Then
                    MsgBox "First Setup Tran Type In Transection Setup", 64, "Message"
                Else
                    sVar_30 = "cboTranType_Validate"
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub cboTranTypeFind_Validate()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    mRsTemp.MoveFirst
    mRsTemp.Find "name = '" & CrystalReport_4c0.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        Me = vVar_40
        If mField_194 = 0x4f792c Then
            vVar_40.Text = "Rate"
        Else
            vVar_40.Text = 0x503568
        End If
        ctl_49c.Value = vVar_40.Text
        Me = "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & vVar_40 & _
            "' " & "order by bt,tran_type,vchno"
        Set rs_3c = New ADODB.Recordset
        mField_70.Open mField_e4, 12, adOpenDynamic, adLockOptimistic
        sVar_30 = "cboTranTypeFind_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01786de0()
    If CrystalReport_4b8.Value = 0 Then
        If Not ("" = Trim(CrystalReport_4b4.Value)) Then
            mField_84.MoveFirst
            mField_84.Find "unit = '" & CrystalReport_4b8.Value & "'"
            If mField_84.EOF Then
                MsgBox "Unit Not Found In Master", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub Proc_01787320()
    Dim vVar_94 As Variant
    If "" = Trim(ctl_4bc) Then
        CrystalReport_4c0.Value = vVar_94
    Else
        mField_6c.Find "tran_type = '" & ctl_4bc!tran_type & "'"
        mField_6c.Find "vchno = '" & ctl_4bc.Value & "'"
        If mField_6c.EOF = -1 Then
            mField_6c.MoveFirst
            mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
            mField_6c.Find "vchno = '" & ctl_4bc.Value & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "Voucher Not Found", 64, "Message"
                Do
                    Do
                        CrystalReport_4c0.Value = vVar_94
                        ctl_488.WindowTitle = 0
                        Call Proc_0070dd40(ctl_32c, 0)
                    Loop
                Loop
            End If
        End If
    End If
End Sub

Private Sub QueryData_17881f0()
    mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport1.Value <> "" Then
        mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' "
    End If
    If CrystalReport_468.Value <> "" Then
        mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_468.Value & "' "
    End If
    If cbo_314.Text <> "" Then
        mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_468.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' "
    End If
    If cbo_30c.Text <> "" Then
        mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_468.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
            "  and trim(refno) = '" & cbo_30c.Text & "' "
    End If
    mField_e4 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_468.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
        "  and trim(refno) = '" & cbo_30c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_dc, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_468.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & _
        "  and trim(refno) = '" & cbo_30c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub DeleteRecord_1789640()
    Dim rs_18 As ADODB.Recordset
    Dim sVar_28 As String
    Dim vVar_7c As Variant
    If gDefaultTranType = "Sales" Then
        ctl_328.Text = txt_388.Text
    End If
    mRsCheck.MoveFirst
    sVar_28 = "PO.rpt"
    mField_e4 = "delete from billprnh"
    mField_e4 = "select * from billprnh"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from billprnh", mRs, adOpenDynamic, adLockOptimistic
    rs_18.AddNew
    rs_18!bt = mField_274
    rs_18!VchNo = cbo_no_1.Text
    rs_18.Update
    rs_18.Requery
    CrystalReport_46c.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_46c.ReportFileName = App.Path & "\Reports\" & Trim(ctl_328) & ".rpt"
    CrystalReport_46c.Value = gConStr
    CrystalReport_46c.UserName = "admin"
    CrystalReport_46c.Password = App.Path & "\Reports\" & Trim(ctl_328) & ".rpt" & gDbPassword
    CrystalReport_46c.Destination = 0
    CrystalReport_46c.Value = "mCompany =  '" & gCompName & "'"
    CrystalReport_46c.Value = "mAdr1 =  '" & gCompAdr1 & "'"
    CrystalReport_46c.Value = "mAdr2 =  '" & gCompAdr2 & "'"
    CrystalReport_46c.Value = "mAdr3 =  '" & gCompAdr3 & "'"
    CrystalReport_46c.Value = "mcity =  '" & gCompCity & "'"
    CrystalReport_46c.Value = "mcst =  '" & gVar_18930e0 & "'"
    CrystalReport_46c.Value = "mtin =  '" & gVar_18930dc & "'"
    Do
        mField_e4 = CrystalReport_46c.Value
        CrystalReport_46c.Value = vVar_7c
        CrystalReport_46c.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport_46c.Value = gConStr
        CrystalReport_46c.UserName = "admin"
        CrystalReport_46c.Password = gDataPath & "Accurate.mdb" & gDbPassword
    Loop
    CrystalReport_46c.Action = 1
End Sub

Private Sub Proc_0178b860()
    Dim vVar_24 As Variant
    If mField_dc.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_178c630()
    Dim vVar_5c As Variant
    If "Y" <> mRsTemp!type_flag Then
        MsgBox "Outside Entry Not Allowed In A/c", 64, "Message"
    Else
        mField_2d0 = ""
        mField_138 = 1
        Do
            If 1 <= vVar_5c Then
                mField_2d0 = "'" & Mid(mRsTemp!line_addons, 1, 2) & "',"
            End If
        Loop
    End If
    mField_2d0 = Left("'" & Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & _
        "',"))
    mField_e4 = "select * from addons " & "where format(addons,'00') in (" & Left("'" & _
        Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & "',")) & ") " & _
        "order by disp_sr"
    mField_e4 = "select * from addons " & "where addons = -1 " & "order by disp_sr"
    Call OpenRecordset(0, "select * from addons " & "where addons = -1 " & "order by disp_sr")
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_38 As String
    Dim vVar_44 As Variant
    Dim vVar_50 As Variant
    Dim vVar_e4 As Variant
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If mField_274 = "SL" Then
        If pArg1 = 121 Then
            If gVar_189328c = -1 Then
                MsgBox "Bar Code System  OFF ", 36, "OFF Barcode"
            Else
                MsgBox "Bar Code System  ON ", 36, "ON Barcode"
            End If
        End If
    End If
    If mField_25c = "INQ." Then
        mField_24e = 65535
    End If
    If 0x1893184 = txt_4b0 Then
        Me = 0
    End If
    If "CBOITEM" = UCase(ctl_33c) Then
        mField_7c.MoveFirst
        mField_7c.Find "name = '" & CrystalReport_4b4.Value & "'"
        mField_4c.MoveFirst
        If mField_274 = 0x51214c Then
            mField_4c.Find "acc_code = '" & IIf(0, vVar_44, vVar_50) & "'"
        Else
            mField_4c.Find "acc_code = '" & IIf(0, 0, 0) & "'"
        End If
    End If
    If "CBOADDNAME" = UCase(0) Then
        mField_8c.MoveFirst
        mField_8c.Find "name = '" & CrystalReport_4a0.Value & "'"
        mField_4c.MoveFirst
        If mField_274 = 0x51214c Then
            mField_4c.Find "acc_code = '" & IIf(0, 0, 0) & "'"
        Else
            mField_4c.Find "acc_code = '" & IIf(0, 0, 0) & "'"
        End If
    End If
    Call Proc_00708900()
    If 0x1893170 = 9 Then
        mField_4c.Requery
        mSql.Requery
        mField_54.Requery
        mField_48.Requery
        mRsAux.Requery
        CrystalReport_47c.Value = vVar_e4
        CrystalReport_47c.ReportFileName = "acc_code"
        mField_8c.Requery
        CrystalReport_4a0.Value = vVar_e4
        CrystalReport_4a0.ReportFileName = "addons"
        mField_88.Requery
        CrystalReport_484.Value = vVar_e4
        CrystalReport_484.ReportFileName = "TaxCode"
        mField_84.Requery
        CrystalReport_4b8.Value = vVar_e4
        CrystalReport_4b8.ReportFileName = "Unit"
        mField_7c.Requery
        CrystalReport_4b4.Value = vVar_e4
        CrystalReport_4b4.ReportFileName = "Itemcode"
        mField_64.Requery
        CrystalReport_474.Value = vVar_e4
        CrystalReport_474.ReportFileName = "Agentcode"
        mField_c4.Requery
        CrystalReport_478.Value = vVar_e4
        CrystalReport_478.ReportFileName = "Transportcode"
        mField_90.Requery
        CrystalReport_498.Value = vVar_e4
        CrystalReport_498.ReportFileName = "addons"
    End If
    If "CBOBOOKAC" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            Call Proc_00708900()
        End If
    End If
    If "CBOADDNAME" = UCase(CrystalReport_47c.Value) Then
        MsgBox "Do You Want To Add New Addons ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Addons ?", 36, "Selection" <> 6 Then
            mField_8c.Requery
            CrystalReport_4a0.Value = vVar_e4
            CrystalReport_4a0.ReportFileName = "addons"
        End If
    End If
    If "CBOADDNAME1" = UCase(0) Then
        MsgBox "Do You Want To Add New Other Addons ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Other Addons ?", 36, "Selection" <> 6 Then
            mField_90.Requery
            CrystalReport_498.Value = vVar_e4
            CrystalReport_498.ReportFileName = "addons"
        End If
    End If
    If "CBOTAXCODE" = UCase(0) Then
        MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection" <> 6 Then
            mField_88.Requery
            CrystalReport_484.Value = vVar_e4
            CrystalReport_484.ReportFileName = "TaxCode"
        End If
    End If
    If "CBOUNIT" = UCase(0) Then
        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection" <> 6 Then
            mField_84.Requery
            CrystalReport_4b8.Value = vVar_e4
            CrystalReport_4b8.ReportFileName = "Unit"
        End If
    End If
    If "CBOITEM" = UCase(0) Then
        mField_1d0 = 65535
        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
            Call Proc_00708900()
            mField_7c.Requery
            CrystalReport_4b4.Value = vVar_e4
            CrystalReport_4b4.ReportFileName = "Itemcode"
        End If
    End If
    If "CBOAGENT" = UCase(0) Then
        MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
            mField_64.Requery
            CrystalReport_474.Value = vVar_e4
            CrystalReport_474.ReportFileName = "Agentcode"
        Else
            If "CBOTRANSPORT" = UCase(CrystalReport_474) Then
                MsgBox "Do You Want To Add New Transport Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Transport Master ?", 36, "Selection" <> 6 Then
                    mField_c4.Requery
                    CrystalReport_478.Value = vVar_e4
                    CrystalReport_478.ReportFileName = "transportcode"
                Else
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                        If cmd_304 <> 0 Then
                        Else
                            Call Proc_007074d0()
                            mField_1d0 = 65535
                            Call Proc_007074d0()
                        End If
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                        If Me <> 0 Then
                        Else
                            ctl_328.Text = txt_388.Text
                            MsgBox "Do You Want To Open " & CrystalReport_4c0.Value & _
                                "AUTO EDIT ?", 36, "OPEN AUTO ADD ?"
                            MsgBox "First GO TO First Record Of BOOK" & CrystalReport_4c0.Value & _
                                "And Press AUTO ADD Button" & "OPEN AUTO ADD ?" & _
                                "SYSTEM AUTO UPDATE REMAINING DATA FOR SELECTED BOOK FROM CURRENT VCH.NO", 64, "READ ME"
                        End If
                    End If
                    If pArg1 = 17 Then
                    Else
                        If pArg2 = 4 Then
                        Else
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

Public Sub Form_Load()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_1fc As String
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_0 As Variant
    Dim vVar_128 As Variant
    Dim vVar_130 As Variant
    Dim vVar_40 As Variant
    Dim vVar_58 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Set rs_3c = New ADODB.Recordset
    Me = "select * from addr "
    Call OpenRecordset("select * from addr ", "select * from addr ")
    Me = ""
    mField_128 = 65535
    If mField_194 = 0x4f792c Then
        vVar_40.Text = "Rate"
    End If
    Me = gDefaultTranType
    sVar_1fc = mField_1cc
    If mField_1cc = "Quotation" Then
        Me = "SL"
        Me = "C"
        Me = "D"
    Else
        If mField_1cc = 0x512028 Then
            Me = 0x511af4
            Me = "D"
            Me = "C"
        Else
            If mField_1cc = 0x51204c Then
                Me = 0x51214c
                Me = "C"
                Me = "D"
            End If
        End If
    End If
    Call CheckUserFormRights()
    mField_1d4 = 65535
    mField_1da = 65535
    mField_1e8 = 65535
    mField_1d6 = 65535
    mField_1de = 65535
    mField_1dc = 65535
    mField_1e0 = 65535
    mField_1e2 = 65535
    mField_1e4 = 65535
    mField_1e6 = 65535
    mField_134 = 65535
    Me = "select * from addons " & "where trim(fieldname) = 'GVAT'"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_e4, mField_1cc & "  Maintanence                   For [WEAVERS]", mField_1cc & _
        "  Maintanence", lbl_330
    If mRsCheck.RecordCount > 0 Then
        mField_2d4 = mRsCheck!addons
    End If
    Me = "select * from addons " & "where trim(name) = 'GVAT'"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_e4, rs_3c, 0x4f1b08, Me
    If mRsCheck.RecordCount > 0 Then
        mField_2d4 = mRsCheck!addons
    End If
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_e4, -24, adOpenDynamic, vVar_0
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'PRISELST'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 68
        mRsCheck!Series = 100
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'PRISELST'"
    End If
    If "Y" = mRsCheck!addons Then
        mField_318 = 1
    End If
    If mField_274 = "SL" Then
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'BARCODE'"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'RATEDEC'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 276
        mRsCheck!Series = 308
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'RATEDEC'"
    End If
    Me = Trim(mRsCheck!addons)
    Me = "PO.rpt"
    mRsCheck.MoveFirst
    mRsCheck.Find "Series = 'PO'"
    If Not mRsCheck.EOF Then
        Me = Trim(0) & ".rpt"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'PUITVAL'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 504
        mRsCheck!Series = 536
        mRsCheck!no_1 = 568
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'PUITVAL'"
    End If
    mField_234 = 65535
    mField_22e = 65535
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_4c.Open mField_e4, 652, adOpenDynamic, adLockOptimistic
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'CALC-RATE'"
    If Not mRsCheck.EOF Then
        If "Y" = 0 Then
            mField_22c = 65535
        Else
        End If
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'LINE-ADDON'"
    If Not mRsCheck.EOF Then
        If 0 > Trim(0) & ".rpt" Then
            Me = "Y"
        Else
            Me = "N"
        End If
    Else
        mRsCheck.AddNew
        mRsCheck!prog_name = 772
        mRsCheck!Series = 804
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.Find "prog_name = 'LINE-ADDON'"
        Me = Left(0, 1)
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'TAXINVNO'"
    If Not mRsCheck.EOF Then
        Me = Trim("")
    Else
        mRsCheck.AddNew
        mRsCheck!prog_name = 980
        mRsCheck!Series = 1012
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.Find "prog_name = 'TAXINVNO'"
        Me = Trim("")
    End If
    Me = ""
    Me = "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "order by bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_6c.Open mField_e4, 1112, adOpenDynamic, adLockOptimistic
    Me = "Select * from infrem " & "where bt = '" & mField_274 & "' " & "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_e4, vVar_130, vVar_128, adLockOptimistic
    Me = "Select * from ptl_po " & "where bt = '" & mField_274 & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_e4, 1172, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_48.Open mField_e4, 1204, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & _
        "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_e4, 1236, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & _
        "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & _
        "order by name"
    If mField_274 = 0x51214c Then
        If gVar_18931cc = 1 Then
            Me = "Select * from accmst " & "where (acc_type = '02' or acc_type = '01' " & _
                "       or acc_type = '52' or acc_type = '51') " & "  and grp_flag <> 'Y' " & _
                "order by name"
        Else
            Me = "Select * from accmst " & "where (acc_type = '" & IIf(0, "01", "02") & "' " & _
                "       or acc_type = '" & IIf(0, "03'", "04'") & " " & "  and grp_flag <> 'Y' " & _
                "order by name"
        End If
    Else
        Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    End If
    Set rs_3c = New ADODB.Recordset
    mSql.Open mField_e4, 1268, adOpenDynamic, adLockOptimistic
    CrystalReport_47c.Value = vVar_128
    CrystalReport_47c.ReportFileName = "acc_code"
    CrystalReport_47c.Value = vVar_128
    If "CREDIT NOTE" = UCase(gDefaultTranType) Then
        Me = "Select * from accmst " & "where final_grp = 'A000000004' " & "  and grp_flag <> 'Y' " & _
            "order by name"
    Else
        Me = "Select * from accmst " & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & _
            "order by name"
    End If
    Set rs_3c = New ADODB.Recordset
    mField_58.Open mField_e4, 8, "", vVar_128
    Me = "Select * from trantype " & "where bt = '" & mField_274 & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_e4, -1, "Name", vVar_128
    CrystalReport_470.Value = vVar_128
    CrystalReport_470.ReportFileName = 0x4f783c
    If mRsTemp.RecordCount = 1 Then
        CrystalReport_470.Value = vVar_58
    End If
    CrystalReport_4c0.Value = vVar_128
    CrystalReport_4c0.ReportFileName = 0x4f783c
    CrystalReport1.Value = vVar_128
    CrystalReport1.ReportFileName = "tran_type"
    CrystalReport_468.Value = vVar_128
    CrystalReport_468.ReportFileName = "Acc_code"
    Me = "select * from item " & "where isnull(status) or status = 1 " & "order by name"
    Call OpenRecordsetCon("select * from item " & "where isnull(status) or status = 1 " & _
        "order by name", "select * from item " & "where isnull(status) or status = 1 " & _
        "order by name", gCon)
    CrystalReport_4b4.Value = vVar_128
    CrystalReport_4b4.ReportFileName = "Itemcode"
    CrystalReport_4b4.Value = vVar_128
    Me = "select * from agentmst order by name"
    Call OpenRecordsetCon("select * from agentmst order by name", "select * from agentmst order by name", gCon)
    CrystalReport_474.Value = vVar_128
    CrystalReport_474.ReportFileName = "Agentcode"
    Me = "select * from Transport order by name"
    Call OpenRecordsetCon("select * from Transport order by name", "select * from Transport order by name", gCon)
    CrystalReport_478.Value = vVar_128
    CrystalReport_478.ReportFileName = "Transportcode"
    Me = "select * from Transport order by name"
    Call OpenRecordsetCon("select * from Transport order by name", "select * from Transport order by name", gCon)
    Me = "select * from unitmst order by Unit"
    Call OpenRecordsetCon("select * from unitmst order by Unit", "select * from unitmst order by Unit", gCon)
    CrystalReport_4b8.Value = vVar_128
    Me = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon("select * from taxcode order by taxcode", "select * from taxcode order by taxcode", gCon)
    CrystalReport_484.Value = vVar_128
    CrystalReport_484.ReportFileName = "Taxcode"
    CrystalReport_484.Value = vVar_128
    Me = "update addons " & "set acc_code = '' " & "where len(acc_code) < 8"
    gCon.Execute mField_e4
    Me = "update addons " & "set acc_code_sl = '' " & "where len(acc_code_sl) < 8"
    gCon.Execute mField_e4
    Me = "select * from AddOns where addons = 99"
    Call OpenRecordsetCon("select * from AddOns where addons = 99", "select * from AddOns where addons = 99", gCon)
    If mField_94.RecordCount <= 0 Then
        mField_94.AddNew
        mField_94!addons = ""
        mField_94!Name = vVar_128
        mField_94!sys_flag = vVar_128
        mField_94!disp_sr = vVar_128
        mField_94!FieldName = 1348
        mField_94.Update
    End If
    Me = "select * from AddOns order by disp_sr"
    Call OpenRecordsetCon("select * from AddOns order by disp_sr", "select * from AddOns order by disp_sr", gCon)
    Me = "select * from AddOns order by name"
    Call OpenRecordsetCon("select * from AddOns order by name", "select * from AddOns order by name", gCon)
    CrystalReport_4a0.Value = vVar_128
    CrystalReport_4a0.ReportFileName = "addons"
    CrystalReport_4a0.Value = vVar_128
    CrystalReport_490.Value = vVar_128
    CrystalReport_490.ReportFileName = "addons"
    CrystalReport_490.Value = vVar_128
    Me = "select * from AddOns1 order by name"
    Call OpenRecordsetCon("select * from AddOns1 order by name", "select * from AddOns1 order by name", gCon)
    CrystalReport_498.Value = vVar_128
    CrystalReport_498.ReportFileName = "addons"
    CrystalReport_498.Value = vVar_128
    Me = "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_9c.Open mField_e4, vVar_130, vVar_128, "addons"
    Me = "Select * from PTHL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_a0.Open mField_e4, "addons", "Name", vVar_128
    Me = "Select * from PTL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno,line_no"
    Set rs_3c = New ADODB.Recordset
    mField_a4.Open mField_e4, vVar_128, adOpenDynamic, adLockOptimistic
    Me = "Select * from PTLL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno,line_no,line"
    Set rs_3c = New ADODB.Recordset
    mField_ac.Open mField_e4, 1436, adOpenDynamic, adLockOptimistic
    Me = "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & mField_274 & "' "
    Call OpenRecordsetCon("select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_274 & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_274 & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_274 & "' ")
    If mField_c0.RecordCount <= 0 Then
        ctl_488.Value = 0
    End If
    If mField_1cc = 0x512028 Then
        ctl_488.Value = 0
    End If
    If mField_6c.RecordCount > 0 Then
        mField_6c.MoveLast
    End If
    Me = "INQ."
    Call Proc_00705630()
    If mField_6c.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    Me = 0
    mField_128 = 65535
    If -1 = 0x1893138 Then
        CrystalReport_4c0.Value = vVar_128
    End If
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0179e400()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
End Sub

Private Sub Proc_0179e8e0()
    MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?"
    If MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?" <> 6 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
End Sub

Public Sub msfAdj_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_25c = "INQ." Then
    Else
        If mField_f8 = 1 Then
        Else
            mField_f8 = 1
            mField_fa = ctl_49c
            dtp_3d8.Value = ctl_49c.Value
            CrystalReport_4a0.Value = vVar_68
            cbo_3d4.Text = ctl_49c.Value
            cbo_3dc.Text = ctl_49c.Value
            If ctl_49c.Value <> 0x502458 Then
                dtp_3e0.Value = "I - Inclusive"
            Else
                dtp_3e0.Value = "E - Exclusive"
            End If
            txt_434.Text = ctl_49c.Value
            If ctl_49c.Value <> 0x502458 Then
                dtp_3e0.Value = "I - Inclusive"
            Else
                dtp_3e0.Value = "E - Exclusive"
            End If
        End If
        sVar_44 = "msfAdj_DblClick"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdj_LeaveCell()
    Dim sVar_58 As String
    Dim vVar_30 As Variant
    If ctl_49c.Value <> 7 Then
        If ctl_49c.Value <> 0x502458 Then
            ctl_49c.Value = CStr(0)
        End If
        If ctl_49c.Value <> " " Then
            ctl_49c.Value = CStr(0)
        End If
    End If
    txt_Value.Text = "N"
    mField_138 = 1
    Do
        txt_Value.Text = Format(0, "######0.00")
    Loop
    mField_138 = 1
    Do
        mField_138 = txt_4b0.Value
        mField_8c.MoveFirst
        mField_8c.Find "Addons = " & CStr(Val(ctl_49c.Value))
        If 0x4f9a8c = Left(ctl_49c.Value, 1) Then
            If mField_194 = 0x4f792c Then
                ctl_49c.Value = Format(Val(ctl_49c.Value), "#####0.00")
            Else
                If 0x4f05d0 = txt_4b0 Then
                    ctl_49c.Value = Format(Val(txt_Value.Text), "#####0.00")
                Else
                    If 0x5699c0 = txt_4b0 Then
                        ctl_49c.Value = Format(Val(ctl_49c.Value), "#####0.00")
                    Else
                        ctl_49c.Value = Format(Val(ctl_49c.Value), "#####0.00")
                    End If
                End If
            End If
        Else
            If "-" = Left(ctl_49c.Value, 1) Then
                If mField_194 = 0x4f792c Then
                    ctl_49c.Value = Format(Val(ctl_49c.Value), "#####0.00")
                Else
                    If 0x4f05d0 = txt_4b0 Then
                        ctl_49c.Value = Format(Val(txt_Value.Text), "#####0.00")
                    Else
                        ctl_49c.Value = Format(Val(ctl_49c.Value), "#####0.00")
                    End If
                End If
            End If
        End If
    Loop
    mField_138 = 1
    Do
        If 0x4f8dd4 = Left(txt_4b0.Value, 1) Then
            txt_4b0.Value = CStr(Val(ctl_49c.Value))
        Else
            txt_4b0.Value = CStr(0)
        End If
        If 0x4f2078 = txt_4b0 Then
            txt_4b0.Value = Format(CStr(0), "#0.00")
        End If
    Loop
    If txt_4b0.WindowTitle <> 1 Then
        If txt_4b0.WindowTitle <> 2 Then
            mField_138 = 1
        Else
            If 0x4f2078 = txt_4b0 Then
                txt_4b0.Value = (vVar_30 / txt_4b0.WindowTitle)
            Else
                txt_4b0.Value = CStr(mField_19c)
            End If
            If 0x4f8dd4 = Left(txt_4b0.Value, 1) Then
                txt_4b0.Value = CStr(mField_1c0)
            Else
                txt_4b0.Value = CStr(0)
            End If
        End If
    End If
    mField_138 = 1
    Do
        mField_23e = 1
        Do
            If ctl_48c.Value <> " " Then
                If "-" = Left(ctl_48c.Value, 1) Then
                    txt_4b0.Value = Format(Val(txt_4b0.Value), "#0.00")
                Else
                    txt_4b0.Value = Format(Val(txt_4b0.Value), "#0.00")
                End If
                If 0x4f2078 = ctl_48c Then
                    txt_4b0.Value = Format(Val(txt_4b0.Value), "#0.00")
                End If
            End If
        Loop
    Loop
    txt_Value.Text = "0.00"
    mField_138 = 1
    Do
        txt_Value.Text = Format(0, "######0.00")
        txt_4b0.Value = Format(Val(txt_4b0.Value), "######0." & mField_26c)
    Loop
    sVar_58 = "msfAdj_LeaveCell"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdj1_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_25c = "INQ." Then
    Else
        If mField_f8 = 1 Then
        Else
            mField_f8 = 1
            mField_100 = ctl_494
            dtp_3c0.Value = ctl_494.Value
            CrystalReport_498.Value = vVar_68
            cbo_3bc.Text = ctl_494.Value
            cbo_3c4.Text = ctl_494.Value
        End If
        sVar_44 = "msfAdj1_Click"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdjL_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_25c = "INQ." Then
    Else
        If mField_fc = 1 Then
        Else
            mField_fc = 1
            mField_102 = ctl_48c
            dtp_3a0.Value = ctl_48c.Value
            CrystalReport_490.Value = vVar_68
            cbo_39c.Text = ctl_48c.Value
            cbo_3a4.Text = ctl_48c.Value
            txt_3b4.Text = ctl_48c.Value
            If ctl_48c.Value <> 0x502458 Then
                dtp_394.Value = "I - Inclusive"
            Else
                dtp_394.Value = "E - Exclusive"
            End If
            mField_8c.MoveFirst
            mField_8c.Find "name = '" & CrystalReport_490.Value & "'"
            If mField_8c.EOF Then
                MsgBox "Data Error", 64, "Message"
            Else
                sVar_44 = "msfAdjL_Click"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfLine_DblClick()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    cbo_line_roundoff.AddItem Me
    Me = 1
    mField_fe = txt_4b0
    CrystalReport_4b4.Value = vVar_68
    CrystalReport_4b8.Value = vVar_68
    cbo_tran_qty_418.Text = txt_4b0.Value
    cbo_tran_nos.Text = txt_4b0.Value
    cbo_tran_qty.Text = txt_4b0.Value
    If "" = Trim(txt_4b0.Value) Then
        dtp_40c.Value = "Qty."
    Else
        dtp_40c.Value = txt_4b0.Value
    End If
    cbo_srate.Text = txt_4b0.Value
    cbo_line_roundoff.Text = txt_4b0.Value
    cbo_404.Text = txt_4b0.Value
    cbo_400.Text = txt_4b0.Value
    cbo_3f4.Text = txt_4b0.Value
    cbo_3ec.Text = txt_4b0.Value
    cbo_3fc.Text = txt_4b0.Value
    Me = txt_4b0.Value
    cbo_srate.Text = txt_4b0.Value
    Me = txt_4b0.Value
    txt_438.Text = txt_4b0.Value
    sVar_44 = "msfLine_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_17b0b10(ByRef pArg1 As Variant)
    Dim vVar_54 As Variant
    Dim vVar_88 As Variant
    If pArg1 = 27 Then
        If ctl_488.Value <> 0 Then
            ctl_488.WindowTitle = 1
            If ctl_49c.WindowTitle <> 1 Then
            Else
                If mField_24e = 0 Then
                    Call Proc_0070dd40(ctl_32c, 4)
                    If pArg1 <> 46 Then
                        MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
                        If MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?" <> 6 Then
                            MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
                            Do
                                mField_e4 = "update chl " & "set status = 'O' " & "where chno = '" & _
                                    txt_4b0.Value & "' " & "  and line_no = " & CStr(Val(txt_4b0.Value))
                                gCon.Execute "update chl " & "set status = 'O' " & "where chno = '" & _
                                    txt_4b0.Value & "' " & "  and line_no = " & CStr(Val(txt_4b0.Value))
                                Do
                                    txt_4b0.Value = txt_4b0.Value
                                Loop
                            Loop
                            txt_4b0.WindowTitle = txt_4b0.WindowTitle
                        Else
                        End If
                        CrystalReport_4b4.Value = vVar_88
                        CrystalReport_4b8.Value = vVar_88
                        cbo_tran_qty_418.Text = ""
                        cbo_tran_nos.Text = ""
                        cbo_tran_qty.Text = ""
                        cbo_srate.Text = ""
                        cbo_line_roundoff.Text = ""
                        cbo_404.Text = ""
                        cbo_400.Text = ""
                        cbo_3fc.Text = ""
                        cbo_3f4.Text = ""
                        cbo_3ec.Text = ""
                        txt_id_no.Text = "0.00"
                        txt_tran_nos.Text = "0.00"
                        txt_Value.Text = "0.00"
                        Do
                            If 1 <= vVar_54 Then
                                txt_id_no.Text = Format(0, "#####0.000")
                                txt_tran_nos.Text = Format(0, "#####0.000")
                                txt_Value.Text = Format(0, "######0.00")
                            End If
                        Loop
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_017b2930()
    If mField_132 = 0 Then
        If mField_5c.RecordCount <= 0 Then
        Else
            mField_132 = 1
        End If
    End If
End Sub

Public Sub sstSel_Click()
    Dim sVar_60 As String
    Dim vVar_40 As Variant
    Dim vVar_50 As Variant
    mField_124 = 1
    ctl_4a8.WindowTitle = 2
    ctl_4a8.Value = "Gross Amount"
    ctl_4a8.Value = Format(Val(txt_Value.Text), "#######0.00")
    Do
        ctl_4a8.WindowTitle = ctl_49c.WindowTitle
        If ctl_49c.Value <> "+ Add" Then
            ctl_4a8.Value = ctl_49c.Value
        Else
            ctl_4a8.Value = ctl_49c.Value
        End If
        ctl_4a8.Value = ctl_49c.Value
    Loop
    Do
        If ctl_494.Value <> "- Less" Then
            ctl_4a8.WindowTitle = ctl_494.Value
            If ctl_494.Value <> "+ Add" Then
                ctl_4a8.Value = ctl_494.Value
            Else
                ctl_4a8.Value = ctl_494.Value
            End If
            ctl_4a8.Value = ctl_494.Value
        End If
    Loop
    ctl_4a8.WindowTitle = 8
    ctl_4a8.Value = "Net Amount"
    ctl_4a8.Value = Format(vVar_50, "#######0.00")
    ctl_4ac.WindowTitle = 5
    If 0x4f2078 = ctl_494 Then
        If Format(vVar_50, "#######0.00") <> ctl_494 Then
            ctl_49c.WindowTitle = ctl_49c.WindowTitle
            ctl_49c.Value = 0x5211d8
            Call Proc_00712ac0()
            ctl_49c.Value = "- Less"
            Call Proc_00712ac0()
            ctl_49c.Value = Format(vVar_50, "#######0.00")
            ctl_49c.Value = "+ Add"
            Call Proc_00712ac0()
            ctl_49c.Value = Format(vVar_50, "#######0.00")
            ctl_49c.Value = "ROUND OFF"
            ctl_49c.Value = "N"
            ctl_49c.Value = 0x5211d8
            ctl_49c.Value = txt_4b0.Value
            ctl_49c.Value = " "
            ctl_49c.Value = ""
            Call Proc_00712ac0()
        Else
            Do
                ctl_49c.Value = "N"
            Loop
        End If
    Else
    End If
    ctl_4ac.Value = "Gross Amount"
    ctl_4ac.Value = Format(Val(txt_Value.Text), "#######0.00")
    ctl_4ac.Value = "Total Add"
    ctl_4ac.Value = Format(((0 + Val(ctl_4a8.Value)) + ctl_4a8.Value), "#######0.00")
    ctl_4ac.Value = "Total Less"
    ctl_4ac.Value = Format(vVar_40, "#######0.00")
    ctl_4ac.Value = "Net Amount"
    ctl_4ac.Value = Format(vVar_50, "#######0.00")
    txt_388.Text = Format(vVar_50, "#######0.00")
    sVar_60 = "sstSel_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017b88b0()
    If "" = Trim(cbo_3d4) Then
        cbo_3d4.Text = "0.00"
    Else
    End If
    If IsNumeric(cbo_3d4) Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        If mField_194 = 0x4f792c Then
            cbo_3d4.Text = Format(Val(cbo_3d4.Text), "#####0.00")
            cbo_3dc.Text = CStr(Val(txt_id_no.Text))
        Else
            mField_8c.MoveFirst
            mField_8c.Find "name = '" & CrystalReport_4a0.Value & "'"
            cbo_3d4.Text = Format(Val(cbo_3d4.Text), "#0.00")
        End If
        cbo_3dc.Text = CStr(Val(cbo_3d4.Text))
    End If
End Sub

Public Sub txtAddPerL_Validate()
    Dim sVar_3c As String
    If "" = Trim(cbo_39c) Then
        cbo_39c.Text = "0.00"
    End If
    If IsNumeric(cbo_39c) Then
        MsgBox "Invalid Number", 64, "Message"
    End If
    cbo_39c.Text = Format(Val(cbo_39c.Text), "#0.00")
    cbo_3a4.Text = CStr(Val(txt_3ac.Text))
    If mField_fc = 1 Then
        txt_3ac.Text = CStr(Val(cbo_line_roundoff.Text))
        Do
            If 0x4f9a8c = Left(ctl_48c.Value, 1) Then
                txt_3ac.Text = CStr(Val(txt_3ac.Text))
            Else
                txt_3ac.Text = CStr(Val(txt_3ac.Text))
            End If
        Loop
    Else
        txt_3ac.Text = CStr(Val(cbo_line_roundoff.Text))
        Do
            If ctl_48c <= 0 Then
                If 0x4f9a8c = Left(ctl_48c.Value, 1) Then
                    txt_3ac.Text = CStr(Val(txt_3ac.Text))
                Else
                    txt_3ac.Text = CStr(Val(txt_3ac.Text))
                End If
            End If
        Loop
    End If
    cbo_3a4.Text = CStr(Val(txt_3ac.Text))
    If 0x511104 = cbo_39c Then
        cbo_3a4.Text = CStr(Val(ctl_48c.Value))
    Else
        cbo_3a4.Text = CStr(Val(txt_3ac.Text))
    End If
    sVar_3c = "txtAddPerL_Validate"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtAddal1_Lostfocus()
    Dim sVar_34 As String
    Dim vVar_f8 As Variant
    If mField_f8 = 1 Then
        ctl_494.Value = dtp_3c0.Value
        ctl_494.Value = CrystalReport_498.Value
        ctl_494.Value = cbo_3bc.Text
        ctl_494.Value = cbo_3c4.Text
        ctl_494.Value = CrystalReport_498.Value
        Do
            Do
                ctl_494.Value = ctl_494.Value
            Loop
        Loop
        ctl_494.WindowTitle = 8
    Else
        ctl_494.WindowTitle = cbo_3c4
        ctl_494.Value = Format(0, "JV")
        ctl_494.Value = dtp_3c0.Value
        ctl_494.Value = CrystalReport_498.Value
        ctl_494.Value = cbo_3bc.Text
        ctl_494.Value = cbo_3c4.Text
        ctl_494.Value = CrystalReport_498.Value
    End If
    CrystalReport_498.Value = vVar_f8
    cbo_3bc.Text = ""
    cbo_3c4.Text = ""
    txt_Name.Text = "0.00"
    Do
        If "-" = Left(Trim(ctl_494.Value), 1) Then
            If 0x4f9a8c = Left(Trim(ctl_494.Value), 1) Then
                txt_Name.Text = CStr(Val(cbo_3c4.Text))
            Else
                txt_Name.Text = CStr(Val(ctl_494.Value))
            End If
        End If
    Loop
    txt_Name.Text = Format(Val(txt_Name.Text), "#####0.00")
    sVar_34 = "txtAddal1_Lostfocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017c0700()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_uid)) Then
        If mField_25c = "Edit" Then
            mField_6c.Find "id_no = '" & cbo_uid.Text & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_25c = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Public Sub txtOthAmt_LostFocus()
    Dim sVar_34 As String
    If "" = Trim(cbo_404) Then
        cbo_404.Text = "0.00"
    End If
    cbo_tran_qty_418.Text = Format(Val(cbo_tran_qty_418.Text), "#####0.000")
    cbo_tran_nos.Text = Format(Val(cbo_tran_nos.Text), "#####0.000")
    If 0x4f8dd4 = Left(dtp_40c.Value, 1) Then
        cbo_line_roundoff.Text = Format(Left(dtp_40c.Value, 1), "######0.00")
        If txt_4b0.WindowTitle = 1000 Then
            If txt_4b0.WindowTitle = 1000 Then
                cbo_line_roundoff.Text = Format(txt_4b0.WindowTitle, "######0.00")
                If txt_4b0.WindowTitle = 1000 Then
                    If txt_4b0.WindowTitle = 1000 Then
                        cbo_line_roundoff.Text = Format(Val(cbo_line_roundoff.Text), "######0.00")
                        If mField_144 = "Y" Then
                            txt_3ac.Text = cbo_line_roundoff.Text
                            txt_3b0.Text = CStr(Me)
                            txt_3b0.Text = CStr(txt_4b0.WindowTitle)
                            Do
                                ctl_48c.Value = 350
                                ctl_48c.Value = 0
                            Loop
                        End If
                        sVar_34 = "txtOthAmt_LostFocus"
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017c4370()
    Dim vVar_94 As Variant
    If "" = Trim(cbo_404) Then
        cbo_404.Text = "0.00"
    Else
    End If
    cbo_tran_qty_418.Text = Format(Val(cbo_tran_qty_418.Text), "#####0.000")
    cbo_tran_nos.Text = Format(Val(cbo_tran_nos.Text), "#####0.000")
    If 0x4f8dd4 = Left(dtp_40c.Value, 1) Then
        If 0x4f2078 = mRsTemp!line_roundoff Then
            cbo_line_roundoff.Text = Format(Left(dtp_40c.Value, 1), "######0.00")
        Else
            cbo_line_roundoff.Text = Format(Val(cbo_tran_qty_418.Text), "######0.00")
        End If
    Else
        If 0x4f2078 = txt_4b0!line_roundoff Then
            cbo_line_roundoff.Text = Format(txt_4b0.WindowTitle, "######0.00")
        Else
            cbo_line_roundoff.Text = Format(Val(cbo_tran_nos.Text), "######0.00")
        End If
    End If
    cbo_line_roundoff.Text = Format(Val(cbo_404.Text), "######0.00")
    txt_3ac.Text = cbo_line_roundoff.Text
    If 1 = mField_e8 Then
        txt_3b0.Text = CStr(vVar_94)
    Else
        txt_3b0.Text = CStr(txt_4b0.WindowTitle)
    End If
    If Not (mField_98.RecordCount) Then
        mField_98.MoveFirst
        Do
            Do
                ctl_48c.WindowTitle = 0
                ctl_48c.Value = Format(mField_126, "JV")
                ctl_48c.Value = "+ Add"
                ctl_48c.Value = mField_98!Name
                If mField_98!Name = 8 Then
                    ctl_48c.Value = mField_98!Name
                    mField_30c = 65535
                Else
                    ctl_48c.Value = "N"
                End If
                ctl_48c.Value = "N"
                ctl_48c.Value = mField_98!Name
                ctl_48c.Value = 0
                ctl_48c.Value = "N"
                If mField_274 = "SL" Then
                    If "" = Trim("") Then
                        Do
                            ctl_48c.Value = " "
                        Loop
                        ctl_48c.Value = 0
                    End If
                End If
                ctl_48c.Value = 0
            Loop
        Loop
        Do
            If 1 <= ctl_48c Then
                If ctl_48c.Value <> txt_3b0.Text Then
                    ctl_48c.Value = 350
                Else
                    ctl_48c.Value = 0
                End If
            End If
        Loop
    End If
End Sub

Public Sub txtRate_Validate()
    Dim sVar_30 As String
    If "" = Trim(cbo_srate) Then
        cbo_srate.Text = "0.00"
    End If
    If IsNumeric(cbo_srate) Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        If txt_4b0.WindowTitle <> 1000 Then
            If mField_198 <> 1 Then
                MsgBox "Rate With Exclusive Excise ? " & txt_4b0.WindowTitle & "Yes  -  For Exclusive " & _
                    " No  -  For Inclusive", 36, "Rate Type"
                If MsgBox "Rate With Exclusive Excise ? " & txt_4b0.WindowTitle & "Yes  -  For Exclusive " & " No  -  For Inclusive", 36, "Rate Type" <> 7 Then
                    cbo_srate.Text = "Rate With Exclusive Excise ? " & txt_4b0.WindowTitle
                    mField_198 = 1
                End If
            Else
                cbo_srate.Text = "Rate With Exclusive Excise ? " & txt_4b0.WindowTitle
                mField_198 = 1
            End If
        Else
            If 1 <> 1 Then
            Else
                cbo_srate.Text = "Rate With Exclusive Excise ? " & txt_4b0.WindowTitle
                mField_198 = 1
            End If
        End If
        If mField_194 = 0x4f792c Then
            If 1 = 1 Then
                cbo_srate.Text = CStr(mField_19c)
            End If
            cbo_srate.Text = Format(Val(cbo_srate.Text), "######0." & mField_26c)
        Else
            cbo_srate.Text = Format(Val(cbo_srate.Text), "######0." & mField_26c)
        End If
        sVar_30 = "txtRate_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub PrintReport_17ca840()
    Dim rs_38 As ADODB.Recordset
    If Len(cbo_refno.Text) <> 9 Then
        cbo_refno.Text = Trim(cbo_refno)
        cbo_refno.Text = cbo_refno & Trim(cbo_refno)
    End If
    If mField_1cc <> 0x512028 Then
        mField_e4 = "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and refno = '" & _
            cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
    Else
        mField_e4 = "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and refno = '" & _
            cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' and  acc_Code = '" & _
            CrystalReport_47c.ReportFileName & "'"
    End If
    If "" <> Trim(cbo_refno.Text) Then
        Set rs_38 = New ADODB.Recordset
        MsgBox "Bill No. Already exist...", 0
    End If
End Sub

Public Sub txtValue_LostFocus()
    Dim sSqlQuery As String
    Dim sVar_54 As String
    Dim vVar_114 As Variant
    Dim vVar_154 As Variant
    Dim vVar_70 As Variant
    Dim vVar_80 As Variant
    If "" = Trim(cbo_line_roundoff) Then
        cbo_line_roundoff.Text = "N"
    End If
    cbo_3fc.AddItem cmd_3f8
    Me = 0
    txt_4b0.Value = CrystalReport_4b4.Value
    txt_4b0.Value = CrystalReport_4b8.Value
    txt_4b0.Value = cbo_tran_qty_418.Text
    txt_4b0.Value = cbo_tran_nos.Text
    txt_4b0.Value = cbo_tran_qty.Text
    txt_4b0.Value = dtp_40c.Value
    txt_4b0.Value = cbo_srate.Text
    txt_4b0.Value = cbo_line_roundoff.Text
    txt_4b0.Value = CrystalReport_4b4.Value
    txt_4b0.Value = txt_438.Text
    txt_4b0.Value = cbo_404.Text
    txt_4b0.Value = cbo_400.Text
    txt_4b0.Value = cbo_3f4.Text
    txt_4b0.Value = cbo_3ec.Text
    txt_4b0.Value = cbo_3fc.Text
    txt_4b0.Value = Me
    If "N" = vVar_70 Then
        txt_4b0.Value = cbo_srate.Text
    Else
        txt_4b0.Value = CStr(mField_2d8)
    End If
    txt_4b0.Value = Me
    txt_4b0.Value = CStr(txt_4b0)
    txt_4b0.Value = Me
    If mField_24c = 1 Then
        MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
    End If
    If 1 = 1 Then
        Do
            If "" <> Trim(txt_4b0.Value) Then
                Me = CStr(Val(txt_4b0.Value))
                gCon.Execute mField_e4
            End If
            Do
                txt_4b0.Value = txt_4b0.Value
            Loop
        Loop
        Me = (0 - 1)
        txt_4b0.WindowTitle = ((0 - 1) + 1)
    End If
    CrystalReport_4b4.Value = vVar_114
    CrystalReport_4b8.Value = vVar_114
    cbo_tran_qty_418.Text = ""
    cbo_tran_nos.Text = ""
    cbo_tran_qty.Text = ""
    cbo_srate.Text = ""
    cbo_line_roundoff.Text = ""
    cbo_404.Text = ""
    cbo_400.Text = ""
    cbo_3fc.Text = ""
    cbo_3f4.Text = ""
    cbo_3ec.Text = ""
    Me = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    mField_138 = 1
    Do
        txt_id_no.Text = Format(Val(txt_4b0.Value), "#####0.000")
        txt_tran_nos.Text = Format(Val(cbo_line_roundoff.Text), "#####0.000")
        txt_Value.Text = Format(0, "######0.00")
    Loop
    Me = ((0 - 1) + 1)
    txt_4b0.WindowTitle = (((0 - 1) + 1) + 1)
    txt_4b0.Value = CrystalReport_4b4.Value
    txt_4b0.Value = CrystalReport_4b8.Value
    txt_4b0.Value = cbo_tran_qty_418.Text
    txt_4b0.Value = cbo_tran_nos.Text
    txt_4b0.Value = cbo_tran_qty.Text
    txt_4b0.Value = dtp_40c.Value
    txt_4b0.Value = cbo_srate.Text
    txt_4b0.Value = cbo_line_roundoff.Text
    txt_4b0.Value = CrystalReport_4b4.Value
    txt_4b0.Value = txt_438.Text
    txt_4b0.Value = cbo_404.Text
    txt_4b0.Value = cbo_400.Text
    txt_4b0.Value = cbo_3f4.Text
    txt_4b0.Value = cbo_3ec.Text
    txt_4b0.Value = cbo_3fc.Text
    txt_4b0.Value = ((0 - 1) + 1)
    If "N" = txt_Value Then
        txt_4b0.Value = cbo_srate.Text
    Else
        txt_4b0.Value = CStr(mField_2d8)
    End If
    txt_4b0.Value = ((0 - 1) + 1)
    txt_4b0.Value = CStr(txt_4b0)
    txt_4b0.Value = ((0 - 1) + 1)
    CrystalReport_4b4.Value = vVar_114
    CrystalReport_4b8.Value = vVar_114
    cbo_tran_qty_418.Text = ""
    cbo_tran_nos.Text = ""
    cbo_tran_qty.Text = ""
    cbo_srate.Text = ""
    cbo_line_roundoff.Text = ""
    cbo_404.Text = ""
    cbo_400.Text = ""
    cbo_3fc.Text = ""
    cbo_3f4.Text = ""
    cbo_3ec.Text = ""
    Me = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    mField_138 = 1
    Do
        mField_138 = CrystalReport_4b8
        If CrystalReport_4b8 <= CrystalReport_4b8 Then
            txt_id_no.Text = Format(Val(cbo_line_roundoff.Text), "#####0.000")
            txt_tran_nos.Text = Format(0, "#####0.000")
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    Me = txt_438.Text
    txt_438.Text = ""
    If txt_4b0.WindowTitle <> 2 Then
        If mField_274 = "SL" Then
            Me = txt_Value
        Else
            Me = txt_Value
        End If
        If mField_300 = "" Then
            Me = " "
        End If
    End If
    Me = "select * from pthl_po " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & txt_Value & _
        "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "order by line"
    Call OpenRecordsetCon("select * from pthl_po " & "where bt = '" & mField_274 & "' " & _
        "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
        "order by line", "select * from pthl_po " & "where bt = '" & mField_274 & "' " & _
        "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
        "order by line", "select * from pthl_po " & "where bt = '" & mField_274 & "' " & _
        "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & _
        "order by line")
    ctl_49c.WindowTitle = 1
    Me = 0
    If mField_94.RecordCount > 0 Then
        mField_94.MoveFirst
    End If
    Me = (0 + 1)
    ctl_49c.WindowTitle = ((0 + 1) + 1)
    ctl_49c.Value = Format((0 + 1), "JV")
    ctl_49c.Value = IIf(0x4f9a8c = txt_Value, "+ Add", "- Less")
    ctl_49c.Value = txt_Value
    ctl_49c.Value = CStr(0)
    If mField_194 = 0x4f792c Then
        ctl_49c.Value = "N"
    Else
        If gAddon2 = txt_Value Then
            ctl_49c.Value = CStr(mField_148)
        End If
        If gAddon3 = txt_Value Then
            ctl_49c.Value = CStr(mField_158)
        End If
        If gAddon1 = txt_Value Then
            ctl_49c.Value = CStr(mField_150)
        End If
    End If
    ctl_49c.Value = "0.00"
    If txt_Value = vVar_154 Then
        ctl_49c.Value = CStr(mField_304)
    End If
    ctl_49c.Value = (0 + 1)
    If mField_b4.RecordCount > 0 Then
        mField_b4.MoveFirst
        mField_b4.Find "addons = " & txt_Value
        If Not mField_b4.EOF Then
            If mField_194 = 0x4f792c Then
                ctl_49c.Value = Format(txt_Value, "#####0.000")
                ctl_49c.Value = Format((0 * Val(txt_id_no.Text)), "#####0.00")
            Else
                ctl_49c.Value = Format(0, "##0.00")
                ctl_49c.Value = Format(((0 * Val(txt_Value.Text)) / 100), "#####0.00")
            End If
        End If
    End If
    If gAddon1 = vVar_80 Then
        If 0x4f9a8c = 0 Then
            If mField_194 = 0x4f792c Then
                ctl_49c.Value = 0
            Else
                ctl_49c.Value = 0
            End If
        Else
            If "-" = 0 Then
                If mField_194 = 0x4f792c Then
                    ctl_49c.Value = 0
                Else
                    ctl_49c.Value = 0
                End If
            End If
        End If
    Else
        If 0x4f9a8c = 0 Then
            ctl_49c.Value = 0
        Else
            If "-" = 0 Then
                ctl_49c.Value = 0
            End If
        End If
    End If
    ctl_49c.Value = 0
    If mField_274 = 0x51214c Then
        If mField_1cc = "Sales" Then
            ctl_49c.Value = ""
        Else
            ctl_49c.Value = ""
        End If
    Else
        If "03'" = 0 Then
            ctl_49c.Value = ""
        Else
            ctl_49c.Value = ""
        End If
    End If
    If "" = Trim(ctl_49c.Value) Then
        ctl_49c.Value = txt_4b0.Value
    End If
    mField_94.MoveNext
    sVar_54 = "txtValue_LostFocus"
    sSqlQuery = "where chno = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017dc330()
    cbo_line_roundoff.Text = CStr(Val(Trim(cbo_line_roundoff.Text)))
    If IsNumeric(cbo_line_roundoff) Then
    Else
        If mField_22c <> 0 Then
            If 0x4f8dd4 = Left(dtp_40c.Value, 1) Then
                cbo_srate.Text = CStr(Val(cbo_line_roundoff.Text))
            Else
                cbo_srate.Text = CStr(Val(cbo_line_roundoff.Text))
            End If
            cbo_3fc.Text = cbo_srate.Text
        End If
        If "N" = mField_7c!item_type Then
            cbo_srate.Text = cbo_line_roundoff.Text
        End If
    End If
End Sub

Private Sub AddRecord_17dcd80()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_e4 = "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "  and ser_val = '" & Format(ctl_358.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_358.Text, "yyyymm") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_358.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_e4 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_358.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_358.Text, "yymmdd") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_358.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_17debf0()
    Dim rs_38 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If cbo_no_1 <> 0 Then
            MsgBox "First Two Charecter [O-] Reserved For Op. Bills", 64, "Message"
        Else
            cbo_refno.Text = cbo_no_1.Text
            If mField_25c = 0x4f52a8 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                If cbo_no_1 <> 0 Then
                    cbo_no_1.Text = Trim(cbo_no_1)
                    cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
                End If
                mField_e4 = "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and vchno = '" & _
                    cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                    "order by bt,tran_type,vchno"
                Set rs_38 = New ADODB.Recordset
                rs_38.Open "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and vchno = '" & _
                    cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                    "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
                If Not (rs_38.RecordCount) Then
                    MsgBox "Voucher No Already Exist" & mRsTemp!tran_type & _
                        "Please Submit Another Voucher No ", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_a4 As Variant
    If mSql.RecordCount <= 0 Then
        MsgBox "Please Define Party type In A/c Master", 64, "No Party Define"
    End If
    mField_1d2 = 65535
    Me = ""
    txt_388.Text = "0.00"
    txt_id_no.Text = "0.000"
    txt_tran_nos.Text = "0.000"
    txt_Value.Text = "0.00"
    txt_Name.Text = "0.00"
    txt_428.Text = ""
    If Not (mSql.RecordCount) Then
        MsgBox "No Party / Bank / Cash Data Define" & "Please Define Party type In A/c Master" & _
            "First Define Party Data", 64, "Message"
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_4c.Requery
            mSql.Requery
            mField_54.Requery
            mField_48.Requery
            mRsAux.Requery
            CrystalReport_47c.Value = vVar_a4
            CrystalReport_47c.ReportFileName = "acc_code"
            CrystalReport_47c.Value = vVar_a4
        Else
            If mField_7c.RecordCount <= 0 Then
                MsgBox "No Item Data Define" & "First Define Item Data", 64, "Message"
                MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                    mField_7c.Requery
                    CrystalReport_4b4.Value = vVar_a4
                    CrystalReport_4b4.ReportFileName = "Itemcode"
                Else
                    If mField_88.RecordCount <= 0 Then
                        MsgBox "No Tax Code Data Define" & "First Define Tax Code", 64, "Message"
                    Else
                        sVar_24 = "00011000001"
                        Call Proc_00706fc0()
                        Me = CrystalReport_47c.Value
                        CrystalReport_47c.Value = vVar_a4
                        mField_140 = 1
                        txt_388.Text = "0.00"
                        ctl_488.WindowTitle = 0
                        Me = 0x4f52a8
                        Call Proc_00705630()
                        Me = ""
                        sVar_30 = "Add_Pro"
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017e19d0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_25c = "INQ."
    Call Proc_00705630()
    ctl_488.WindowTitle = 0
    mField_128 = 65535
    Call Proc_0070dd40(ctl_32c, 0)
    ctl_488.WindowTitle = 0
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_84 As Variant
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_24 = "00011000001"
        Call Proc_00706fc0()
        Me = "Edit"
        Call Proc_00705630()
        CrystalReport_470.Value = vVar_84
        If mField_22e = -1 Then
            mField_58.MoveFirst
            mField_58.Find "acc_code = '" & mField_230 & "'"
            If Not mField_58.EOF Then
            Else
                mField_58.MoveFirst
                mField_58.Find "acc_code = '" & mField_230 & "'"
            End If
        Else
        End If
        Me = 0
        sVar_30 = "Edit_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_017e2c20()
    Dim vVar_1c As Variant
    CrystalReport_468.Value = vVar_1c
    CrystalReport1.Value = vVar_1c
    mField_25c = "INQ."
    mField_6c.MoveFirst
End Sub

Private Sub SaveRecord_17e2e90()
    Dim sSqlQuery As String
    Dim sVar_1e8 As String
    Dim vVar_120 As Variant
    Dim vVar_70 As Variant
    MsgBox "Do You Want To Delete Current Record " & cbo_no_1 & vVar_70 & "Voucher No. :  " & _
        mField_6c!VchNo, 36, "Confirmation"
    mRs.BeginTrans
    gCon.BeginTrans
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'TAXINVNO'"
    If Not mRsCheck.EOF Then
        If mRsCheck!no_1 = Val(cbo_tax_inv_no.Text) Then
            mRsCheck!no_1 = (mRsCheck!no_1 - 1)
            mRsCheck.Update
        End If
    End If
    sVar_1e8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        If "00000" = Val(cbo_tax_inv_no.Text) Then
            If gVar_18931dc = 0x4f0e7c Then
                mField_e4 = vVar_120
                Call OpenRecordsetCon(mField_44, vVar_120, mRs)
                If mField_258 & Format((mRsCheck!no_1 + 1), "00000") = Val(Right(cbo_no_1, 4)) Then
                    If gVar_18931dc = "C" Then
                        mField_e4 = vVar_120
                        Call OpenRecordsetCon(mField_44, vVar_120, mRs)
                    End If
                End If
            End If
        End If
    End If
    mField_25c = "INQ."
    mField_6c.MoveLast
    mField_25c = "INQ."
    sSqlQuery = "select * from trantypeser "
    sSqlQuery = "where bt = '"
End Sub

Private Sub SaveRecord_17e4ee0()
    Dim sSqlQuery As String
    Dim sVar_34 As String
    Dim sVar_68 As String
    Dim vVar_150 As Variant
    Dim vVar_1cc As Variant
    Dim vVar_98 As Variant
    Dim vVar_9c As Variant
    Dim vVar_c0 As Variant
    Dim vVar_f4 As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_f4, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 10 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_no_1) <> 10 Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem vVar_98
        Do
            Do
                If mField_20e <> 10 Then
                    If 15 <> vVar_98.Value Then
                        MsgBox "Party Can Not Change If Bill Adjusted", 64, mField_210
                    End If
                    MsgBox "Bill already Adjusted For Rs. " & Format(mField_21c, "######0.00") & _
                        "Bill Value Less Then Adjusted Value Not Allowe", 80, "Bill Less Then Adjusted Value"
                End If
                If Len(vVar_98.Text) <> 8 Then
                    If Len(cbo_no_1.Text) <> 8 Then
                        MsgBox "Voucher No. Not Valid", 64, "Message"
                    End If
                End If
                If "" = Trim(CrystalReport_470.Value) <> 10 Then
                    MsgBox "Transaction Type Required", 64, "Message"
                Else
                    If "" = Trim(vVar_9c.Value) Then
                        MsgBox "Tax Code Required", 64, "Message"
                    End If
                End If
            Loop
            If "" = Trim(vVar_98.Value) <> 10 Then
                MsgBox "Book Name Required", 64, "Message"
            End If
        Loop
    End If
    MsgBox "All Item Not Connect With Same A/c ..Please Check Item", 64, "Message"
    mSql.MoveFirst
    mSql.Find 15 & CrystalReport_47c.Value & "'"
    CrystalReport_47c.Value = vVar_c0
    sVar_34 = mField_25c
    If mField_274 = "SL" Then
        If "" <> Trim(cbo_tax_inv_no.Text) Then
            mField_e4 = "Select * from pth_po " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & _
                "  and bt = '" & mField_274 & "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & " "
            Set mField_70 = New ADODB.Recordset
            mField_70.Open "Select * from pth_po " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & _
                "  and bt = '" & mField_274 & "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & " ", mRs, adOpenDynamic, adLockOptimistic
            If Not (mField_70.RecordCount) Then
                MsgBox "TAX Invoice No Already Exist" & mRsTemp!tran_type & _
                    "Please Submit Another TAX INVOICE No ", 64, "Duplicate TAX INVOICE"
            Else
                If ctl_488.Value <> 0 Then
                    mField_e4 = CrystalReport_47c
                    Set mField_70 = New ADODB.Recordset
                    mField_70.Open CrystalReport_47c, mRs, adOpenDynamic, adLockOptimistic
                    If Not (mField_70.RecordCount) Then
                        MsgBox "Excise PLA Voucher No Already Exist" & "Select * from pth_po " & _
                            "where TAX_INV_NO = '" & vVar_98.Text & "' " & "  and bt = '" & mField_274 & _
                            "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & cbo_no_1 & 13 & _
                            "Please Submit Another Voucher No ", 64, "Message"
                    End If
                End If
                mField_e4 = txt_4b0.Value
                Set mField_70 = New ADODB.Recordset
                mField_70.Open txt_4b0.Value, mRs, adOpenDynamic, adLockOptimistic
                If Not (mField_70.RecordCount) Then
                    MsgBox "Voucher No Already Exist" & mRsTemp!tran_type & _
                        "Please Submit Another Voucher No ", 64, "Message"
                End If
            End If
        End If
    End If
    If txt_4b0.Value <> 1 Then
        MsgBox "Please Enter Item Detail", 64, "Message"
    End If
    mRs.BeginTrans
    gCon.BeginTrans
    mField_e4 = vVar_1cc
    mRsCheck.Requery
    mRsCheck.MoveFirst
    mRsCheck.Find "Prog_name = '" & vVar_1cc & "'"
    mRsCheck!no_1 = Val(cbo_uid.Text)
    If cbo_tax_inv_no <> 0 Then
        If mField_274 = "SL" Then
            If 10 = 0 Then
                If "" > Val(Right(mRsTemp!tran_type, 5)) Then
                    mRsCheck!no_1 = Val(Right(mRsCheck, 5))
                End If
            End If
        End If
    End If
    mField_e4 = "tran_type = '" & mRsCheck & "'"
    mRsTemp.Requery
    mRsTemp.Find "tran_type = '" & mRsCheck & "'"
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
    If mField_25c = "Edit" Then
        mRs.BeginTrans
        gCon.BeginTrans
    End If
    sVar_68 = "11100111111"
    Call Proc_00706fc0()
    mRs.CommitTrans
    gCon.CommitTrans
    If mField_1cc = 0x512028 Then
        If mField_25c = 0x4f52a8 Then
            MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation"
            If MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation" <> 6 Then
                mField_14 = Left(txt_4b0.Value, 1)
                Call Proc_00706420()
                mField_18 = ctl_358.Value
                mField_25c = "INQ."
            Else
                If 0x529424 = Left(UCase(mField_25c), 3) Then
                    If mField_274 = "SL" Then
                        mRsTemp.MoveFirst
                        mRsTemp.Find "name = '" & vVar_98.Value & "'"
                        If mRsTemp.EOF = -1 Then
                            MsgBox "Invalid Transaction Type", 64, "Message"
                        End If
                        MsgBox "Do You Want To Print This BILL", 68, "Print BILL ?"
                    End If
                    If gVar_1893242 <> 0 Then
                        CrystalReport_470.Value = vVar_150
                        cbo_tran_type.Text = vVar_98.Text
                        cbo_refno.Text = vVar_98.Text
                        cbo_Name.Text = vVar_98.Text
                        CrystalReport_484.Value = vVar_150
                        CrystalReport_47c.Value = vVar_150
                        MsgBox "Data Saved", 0
                    Else
                        CrystalReport_4b4.Value = vVar_150
                        mField_25c = "INQ."
                        mField_6c.MoveFirst
                        mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
                        mField_6c.Find "vchno = '" & vVar_98.Text & "'"
                        Call Proc_00705630()
                        Call Proc_0070dd40(0, 0)
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "Select * from PTH_PO "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,tran_type,vchno"
End Sub

Private Sub QueryData_17ea8a0()
    Dim sVar_28 As String
    Dim vVar_1c0 As Variant
    Dim vVar_70 As Variant
    Dim vVar_80 As Variant
    If mField_6c.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    If mField_6c.EOF Then
        Call Proc_00707b50()
    End If
    mField_25c = "INQ."
    mField_4c.MoveFirst
    mField_4c.Find "acc_code = '" & mField_6c!acc_code & "'"
    If Not mField_4c.EOF Then
        CrystalReport_47c.Value = vVar_70
        txt_cl_bal.Text = Format(mField_4c!cl_bal, "#######0.00")
        txt_cl_dbcr.Text = IIf("C" = mField_4c!cl_dbcr, 0x51f400, 0x51f3f4)
    End If
    mRsTemp.MoveFirst
    mRsTemp.Find "tran_type = '" & mField_6c!tran_type & "'"
    If Not mRsTemp.EOF Then
        CrystalReport_470.Value = vVar_70
    End If
    mField_144 = "N"
    If mField_22e = -1 Then
        mField_230 = mRsTemp!acc_code
        If mRsTemp!acc_code = "" Then
            MsgBox "Pl. First Connect BOOK With A/c Code  Using Transaction Setup", 64, "Code Not Define"
        End If
    End If
    mField_194 = mRsTemp!addon_flag
    If mRsTemp!addon_flag = 0x4f792c Then
        mRsTemp!addon_flag.Text = "Rate"
    Else
        mRsTemp!addon_flag.Text = 0x503568
    End If
    ctl_49c.Value = mRsTemp!addon_flag.Text
    Do
        ctl_480.Value = ""
    Loop
    If Not (mField_68.RecordCount) Then
        Do
            If prg_addon_flag <= prg_addon_flag Then
                mField_68.Find "id_no = '" & ctl_480.WindowTitle & "'"
                If Not mRsTemp.EOF Then
                    If ctl_480.Value = "id_no = '" & ctl_480.WindowTitle Then
                        ctl_480.Value = ctl_480.Value
                    End If
                End If
            End If
        Loop
    End If
    cbo_uid.Text = ctl_480.Value
    cbo_no_1.Text = mField_6c!VchNo
    cbo_refno.Text = IIf("", "", mField_6c!refno)
    CrystalReport_484.Value = vVar_1c0
    If Not (mField_68.RecordCount) Then
        If Not (IsNull(mField_6c!refno)) Then
            CrystalReport_484.Value = vVar_80
        Else
        End If
    End If
    If Not (mField_64.RecordCount) Then
        If IsNull(mField_6c!agentcode) Then
            mField_64.MoveFirst
            mField_64.Find "agentcode = " & mField_6c!agentcode
        End If
    End If
    CrystalReport_474.Value = vVar_1c0
    If Not mField_64.EOF Then
        CrystalReport_474.Value = vVar_70
    End If
    If Not (mField_c4.RecordCount) Then
        mField_c4.MoveFirst
        mField_c4.Find "transportcode = " & CStr(Val(mField_6c!TransportCode))
    End If
    CrystalReport_478.Value = vVar_1c0
    If Not mField_c4.EOF Then
        CrystalReport_478.Value = vVar_70
    End If
    If Not (mField_9c.RecordCount) Then
        mField_9c.MoveFirst
        mField_9c.Find "id_no = '" & cbo_uid.Text & "'"
    End If
    If Not mField_9c.EOF Then
        cbo_Name.Text = CStr(Val(mField_9c!cr_day))
        cbo_tax_inv_no.Text = mField_9c!tax_inv_no
    End If
    mField_e4 = "select a.*,b.name,b.calc_on from pthl_po a, addons b " & "where a.bt = '" & mField_6c!bt & _
        "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    If 1 = mRsTemp!net_roundoff Then
        mField_e4 = "select a.*,b.name,b.calc_on from pthl_po a, addons b " & "where a.bt = '" & _
            mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
            "  and a.addons = b.addons " & "  and a.addons <> 99 "
    End If
    mField_e4 = "select a.*,b.name,b.calc_on from pthl_po a, addons b " & "where a.bt = '" & mField_6c!bt & _
        "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "  and a.addons <> 99 " & "order by line"
    Call OpenRecordsetCon(mField_a8, "select a.*,b.name,b.calc_on from pthl_po a, addons b " & _
        "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.addons = b.addons " & "  and a.addons <> 99 " & "order by line", mRs)
    mField_e4 = "select a.*,b.name," & _
        IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & _
        " AS ACC_CODE1,b.calc_on " & "from ptll_po a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "order by a.line_no,a.line"
    Call OpenRecordsetCon(mField_b0, "select a.*,b.name," & _
        IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & _
        " AS ACC_CODE1,b.calc_on " & "from ptll_po a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "order by a.line_no,a.line", mRs)
    mField_e4 = "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_b8, "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.addons = b.addons ", mRs)
    mField_e4 = "select a.*,b.name from ptl_po a, item b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"
    Call OpenRecordsetCon(mField_bc, "select a.*,b.name from ptl_po a, item b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.itemcode = b.itemcode " & "order by line_no", mRs)
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.000"
    txt_Value.Text = "0.00"
    Do
        txt_4b0.WindowTitle = ((0 + 1) + 1)
        txt_4b0.Value = mField_bc!Name
        txt_4b0.Value = mField_bc!UNIT
        txt_4b0.Value = Format(mField_bc!tran_qty, "#####0.000")
        txt_4b0.Value = Format(mField_bc!tran_nos, "#####0.000")
        txt_4b0.Value = Format(mField_bc!pcs, "#####0.000")
        If "N" = mField_bc!rate_per Then
            txt_4b0.Value = "Nos."
        Else
            txt_4b0.Value = "Qty."
        End If
        txt_4b0.Value = Format(mField_bc!unit_rate, "######0." & mField_26c)
        txt_4b0.Value = Format(mField_bc!Value, "######0.00")
        txt_4b0.Value = mField_bc!itemcode
        txt_4b0.Value = mField_bc!acc_code
        txt_4b0.Value = Format(mField_bc!OTHER_AMT, "######0.00")
        txt_4b0.Value = Format(mField_bc!other_rate, "######0.00")
        txt_4b0.Value = Format(mField_bc!gross_qty, "#####0.000")
        txt_4b0.Value = mField_bc!Naration
        txt_4b0.Value = Format(mField_bc!pur_rate, "#####0.000")
        txt_4b0.Value = mField_bc!remark1
        txt_4b0.Value = mField_bc!remark2
        txt_4b0.Value = mField_bc!entry_rate
        txt_4b0.Value = txt_4b0.Value
        txt_4b0.Value = mField_bc!chno
        txt_4b0.Value = CStr(Val(mField_bc!ch_line_no))
        txt_id_no.Text = Format((Val(txt_id_no.Text) + mField_bc!tran_qty), "#####0.000")
        txt_tran_nos.Text = Format((Val(txt_tran_nos.Text) + mField_bc!tran_nos), "#####0.000")
        txt_Value.Text = Format((Val(txt_Value.Text) + mField_bc!Value), "######0.00")
        mField_13c = mField_bc!acc_code
        mField_230 = mField_bc!acc_code
        mField_bc.MoveNext
    Loop
    If mField_22e <> 0 Then
        mField_58.MoveFirst
        If Not mField_bc.EOF Then
            txt_Name_44c.Text = mField_bc!Name
        End If
    End If
    ctl_49c.WindowTitle = 1
    Do
        If 0 > Left(mField_1cc, 1) Then
            ctl_49c.WindowTitle = ((0 + 1) + 1)
            ctl_49c.Value = Format((0 + 1), "JV")
            ctl_49c.Value = IIf(0x4f9a8c = mField_94!def_sign, "+ Add", "- Less")
            ctl_49c.Value = mField_94!Name
            ctl_49c.Value = CStr(0)
            ctl_49c.Value = mField_94!addons
            ctl_49c.Value = " "
            If mField_274 = 0x51214c Then
                ctl_49c.Value = mField_94!acc_code
            Else
                ctl_49c.Value = mField_94!acc_code_sl
            End If
            If "" = Trim(ctl_49c.Value) Then
                ctl_49c.Value = txt_4b0.Value
            End If
            ctl_49c.Value = mField_94!calc_on
        End If
        mField_94.MoveNext
    Loop
    Do
        ctl_49c.Value = Format(3!uom, "##0.00")
        ctl_49c.Value = Format((Val(ctl_49c.Value) + mField_a8!amount), "######0.00")
        ctl_49c.Value = " "
        ctl_49c.Value = IIf(0x4f9a8c = mField_a8!Type, "+ Add", "- Less")
        ctl_49c.Value = Format(mField_a8!ass_val, "#######0.00")
        ctl_49c.WindowTitle = (((0 + 1) + 1) + 1)
        ctl_49c.Value = Format(((0 + 1) + 1), "JV")
        ctl_49c.Value = IIf(0x4f9a8c = mField_a8!Type, "+ Add", "- Less")
        ctl_49c.Value = mField_a8!Name
        ctl_49c.Value = Format(mField_a8!uom, "##0.00")
        ctl_49c.Value = Format(mField_a8!amount, "######0.00")
        ctl_49c.Value = mField_a8!addons
        ctl_49c.Value = Format(mField_a8!ass_val, "#######0.00")
        ctl_49c.Value = mField_a8!calc_on
        ctl_49c.Value = mField_a8!acc_code
        If mField_234 = 0 Then
            If Not (mField_94.RecordCount) Then
                mField_94.MoveFirst
                mField_94.Find "addons = " & mField_a8!addons
                If "" = Trim(mField_94!acc_code) Then
                    ctl_49c.Value = mField_a8!acc_code
                Else
                    If mField_274 = 0x51214c Then
                        ctl_49c.Value = Trim(mField_94!acc_code_sl)
                    Else
                        If "03'" = mField_4c!acc_type Then
                            Do
                                ctl_49c.Value = Trim(mField_94!acc_code)
                            Loop
                            ctl_49c.Value = txt_4b0.Value
                        End If
                    End If
                End If
            End If
        End If
        If "" = Trim(ctl_49c.Value) Then
            ctl_49c.Value = txt_4b0.Value
        End If
        ctl_49c.Value = " "
        mField_a8.MoveNext
    Loop
    ctl_48c.WindowTitle = 0
    ctl_48c.Value = Format(mField_126, "JV")
    ctl_48c.Value = IIf(0x4f9a8c = mField_b0!Type, "+ Add", "- Less")
    ctl_48c.Value = mField_b0!Name
    ctl_48c.Value = Format(mField_b0!uom, "##0.00")
    ctl_48c.Value = Format(mField_b0!amount, "######0.00")
    ctl_48c.Value = mField_b0!addons
    If mField_234 <> 0 Then
    Else
        If "" <> Trim(mField_b0!acc_code1) Then
            ctl_48c.Value = mField_b0!acc_code1
        Else
            ctl_48c.Value = txt_4b0.Value
        End If
    End If
    ctl_48c.Value = mField_b0!Line_No
    ctl_48c.Value = IIf(8, "N", mField_b0!Line)
    ctl_48c.Value = mField_b0!exc_inc
    ctl_48c.Value = Format(mField_b0!ass_val, "#######0.00")
    ctl_48c.Value = mField_b0!calc_on
    mField_b0.MoveNext
    txt_Name.Text = "0.00"
    If Not mField_b8.EOF Then
        ctl_494.WindowTitle = 0
        ctl_494.Value = Format(mField_136, "JV")
        ctl_494.Value = IIf(0x4f9a8c = mField_b8!Type, "+ Add", "- Less")
        ctl_494.Value = mField_b8!Name
        ctl_494.Value = Format(mField_b8!uom, "##0.00")
        ctl_494.Value = Format(mField_b8!amount, "######0.00")
        ctl_494.Value = mField_b8!addons
        If 0x4f9a8c = Left(Trim(ctl_494.Value), 1) Then
        Else
            txt_Name.Text = CStr(Val(mRsTemp!line_addons_Disp))
        End If
        mField_b8.MoveNext
    End If
    txt_Name.Text = Format(Val(txt_Name.Text), "#####0.00")
    Call Proc_00707b50()
    MsgBox "Transection Type Not Define...", 64, "Message"
End Sub

Private Sub Proc_017fad70()
    Dim vVar_1c As Variant
    Call Proc_00705d30()
    txt_4b0.WindowTitle = 1
    ctl_49c.WindowTitle = 1
    ctl_48c.WindowTitle = 1
    ctl_494.WindowTitle = 1
    ctl_4a8.WindowTitle = 1
    ctl_4ac.WindowTitle = 1
    CrystalReport_4b4.Value = vVar_1c
End Sub

Private Sub AddRecord_17fafb0()
    Dim vVar_154 As Variant
    Dim vVar_1d8 As Variant
    Dim vVar_1f8 As Variant
    Dim vVar_d4 As Variant
    Dim vVar_d8 As Variant
    Dim vVar_e4 As Variant
    CrystalReport_47c.Value = vVar_1d8
    CrystalReport_47c.ReportFileName = "acc_code"
    mField_4c.MoveFirst
    MsgBox "Account Name Not Found In Master", 64, "Message"
    CrystalReport_47c.Value = vVar_d8
    If "" <> Trim(ctl_33c) Then
        If ('IAT', '__vbaVarDup') <> CrystalReport_47c!Name Then
            ctl_480.Value = CrystalReport_47c!Name
        End If
    End If
    If Not (mField_88.RecordCount) Then
        mField_88.MoveFirst
        mField_88.Find "name = '" & CrystalReport_47c!Name & "'"
    End If
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    CrystalReport_470.Value = vVar_d8
    mField_194 = mRsTemp!addon_flag
    If mRsTemp!addon_flag = 0x4f792c Then
    Else
        mRsTemp!addon_flag.Text = 0x503568
    End If
    ctl_49c.Value = mRsTemp!addon_flag.Text
    If 0x4f2078 = mRsTemp!net_roundoff Then
        ctl_4ac.Value = ""
    Else
        ctl_4ac.Value = mRsTemp!net_roundoff
    End If
    mField_6c.AddNew
    mField_6c!bt = CrystalReport_470
    mField_6c!id_no = cbo_uid.Text
    mField_6c!uid = mField_260
    mField_6c!VchNo = cbo_no_1.Text
    mField_6c!vchdate = ctl_358
    mField_6c!refno = cbo_refno.Text
    mField_6c!refdate = ctl_35c
    mField_6c!acc_code = cbo_refno.Text
    mField_6c!goodamt = Val(cbo_refno.Text)
    mField_6c!AddAmt = Val(cbo_refno.Text)
    mField_6c!lessamt = Val(cbo_refno.Text)
    mField_6c!NetAmt = Val(cbo_refno.Text)
    mField_6c!taxcode = mField_88!taxcode
    mField_6c!tran_type = mRsTemp!tran_type
    mField_6c!agentcode = CrystalReport_474!agentcode
    mField_6c!TransportCode = CrystalReport_478!TransportCode
    mField_6c!tran_qty = Val(txt_id_no.Text)
    mField_6c!tran_nos = Val(txt_tran_nos.Text)
    mField_6c!cr_day = Val(cbo_Name.Text)
    mField_6c!tax_inv_no = cbo_tax_inv_no.Text
    mField_6c!tax_inv_date = ctl_360
    mField_6c!Naration = cbo_tran_type.Text
    If ctl_49c <> 1 Then
        Do
            If 1 <= vVar_d4 Then
                If "" = Trim(vVar_1f8) Then
                    ctl_49c.Value = cbo_tran_type.Text
                End If
                mField_a0.AddNew
                mField_a0!bt = CrystalReport_470
                mField_a0!id_no = cbo_uid.Text
                mField_a0!uid = mField_260
                mField_a0!VchNo = cbo_no_1.Text
                mField_a0!Type = Left(cbo_no_1.Text, 1)
                mField_a0!addons = vVar_1f8
                If mRsTemp!addon_flag = 0x4f792c Then
                Else
                    mField_a0!uom = Val(vVar_1f8)
                End If
                mField_a0!amount = Val(vVar_1f8)
                mField_a0!acc_code = vVar_1f8
                mField_a0!tran_type = mRsTemp!tran_type
                mField_a0!Line = mRsTemp
                mField_a0!ass_val = Val(ctl_49c)
                mField_a0.Update
            End If
        Loop
    End If
    If mRsTemp!tran_type <> 1 Then
        Do
            If 1 <= vVar_d4 Then
                If "" <> Trim(vVar_1f8) Then
                    mField_b8.AddNew
                    mField_b8!bt = CrystalReport_470
                    mField_b8!id_no = cbo_uid.Text
                    mField_b8!uid = mField_260
                    mField_b8!VchNo = cbo_no_1.Text
                    mField_b8!Type = Left(cbo_no_1.Text, 1)
                    mField_b8!addons = vVar_1f8
                    mField_b8!uom = Val(vVar_1f8)
                    mField_b8!amount = Val(vVar_1f8)
                    mField_b8!tran_type = mRsTemp!tran_type
                    mField_b8.Update
                End If
            End If
        Loop
    End If
    If mRsTemp!tran_type <> 0 Then
        If Not (mField_c4.RecordCount) Then
            mField_c4.MoveFirst
            mField_c4.Find "Name = '" & mRsTemp!tran_type & "'"
        End If
        If Not mField_c4.EOF Then
            mField_6c!TransportCode = mField_c4!TransportCode
        End If
    End If
    mField_6c.Update
    Do
        If "" <> Trim(mField_c4!TransportCode) Then
            mField_68.AddNew
            mField_68!bt = CrystalReport_470
            mField_68!id_no = cbo_uid.Text
            mField_68!uid = mField_260
            mField_68!VchNo = cbo_no_1.Text
            mField_68!tran_type = mRsTemp!tran_type
            mField_68!remcode = ctl_480
            mField_68!remark = mRsTemp!tran_type
            mField_68.Update
        End If
    Loop
    Do
        mField_a4.AddNew
        mField_a4!Line_No = mField_a4
        mField_a4!bt = CrystalReport_470
        mField_a4!id_no = cbo_uid.Text
        mField_a4!uid = mField_260
        mField_a4!VchNo = cbo_no_1.Text
        mField_a4!itemcode = cbo_no_1.Text
        mField_a4!UNIT = cbo_no_1.Text
        mField_a4!tran_qty = cbo_no_1.Text
        mField_a4!tran_nos = Val(cbo_no_1.Text)
        mField_a4!pcs = cbo_no_1.Text
        mField_a4!rate_per = Left(cbo_no_1.Text, 1)
        mField_a4!unit_rate = cbo_no_1.Text
        mField_a4!Value = cbo_no_1.Text
        If 0 = mField_a4!Value Then
            mField_a4!Value = mField_a4!Value
        End If
        mField_a4!net_value = mField_a4!Value
        mField_a4!acc_code = mField_a4!Value
        mField_a4!tran_type = mRsTemp!tran_type
        mField_a4!OTHER_AMT = mRsTemp!tran_type
        mField_a4!other_rate = Val(mRsTemp!tran_type)
        mField_a4!gross_qty = Val(txt_4b0)
        mField_a4!Naration = txt_4b0
        mField_a4!pur_rate = Val(mRsTemp!tran_type)
        mField_a4!remark1 = txt_4b0
        mField_a4!remark2 = mRsTemp!tran_type
        mField_a4!entry_rate = mRsTemp!tran_type
        mField_a4!chno = mRsTemp!tran_type
        mField_a4!ch_line_no = Val(mRsTemp!tran_type)
        mField_a4.Update
        mField_7c.Requery
        mField_7c.MoveFirst
        mField_7c.Find "itemcode = " & mRsTemp!tran_type
    Loop
    Do
        If 1 <= vVar_e4 Then
            If Val(txt_Name.Text) <> mRsTemp!tran_type Then
                mField_e4 = IIf(0, IIf(0x4f9a8c = Left(Val(txt_Name.Text), 1), "C", "D"), IIf(0x4f9a8c = Left(vVar_154, 1), "D", "C"))
                If mField_27c = IIf(0, IIf(0x4f9a8c = Left(Val(txt_Name.Text), 1), "C", "D"), IIf(0x4f9a8c = Left(vVar_154, 1), "D", "C")) Then
                    ctl_49c.Value = "Y"
                Else
                    ctl_49c.Value = "Y"
                End If
            End If
        End If
    Loop
    Do
        mField_ac.AddNew
        mField_ac!bt = CrystalReport_470
        mField_ac!id_no = cbo_uid.Text
        mField_ac!uid = mField_260
        mField_ac!VchNo = cbo_no_1.Text
        mField_ac!Type = Left(cbo_no_1.Text, 1)
        mField_ac!addons = vVar_1f8
        mField_ac!uom = Val(vVar_1f8)
        mField_ac!amount = Val(vVar_1f8)
        mField_ac!tran_type = mRsTemp!tran_type
        mField_ac!Line_No = Val(ctl_48c)
        mField_ac!Line = mField_ac
        mField_ac!exc_inc = vVar_1f8
        mField_ac!ass_val = Val(vVar_1f8)
        mField_ac.Update
    Loop
    mRsTemp.MoveFirst
    mRsTemp.Find "tran_type = '" & mField_6c!tran_type & "'"
    CrystalReport_4c0.Value = vVar_d8
    mField_6c.Requery
    txt_Name.Text = "0.00"
End Sub

Private Sub Proc_01807820()
    txt_4b0.WindowTitle = 1
    mField_104 = 0
    Do
        txt_4b0.Value = 0.Text
    Loop
    txt_4b0.Value = "ITEM CODE"
    txt_4b0.Value = "ACC. CODE"
    txt_4b0.Value = "Other Amt"
    txt_4b0.Value = "Other Rate"
    txt_4b0.Value = "Gross Qty."
    txt_4b0.Value = "Narration"
    txt_4b0.Value = "Pur.Rate"
    txt_4b0.Value = "Size"
    txt_4b0.Value = "Description"
    txt_4b0.Value = "Entry Rate"
    txt_4b0.Value = "CH NO"
    txt_4b0.Value = "Ch Line"
    txt_4b0.Value = 0
    txt_4b0.Value = 1200
    txt_4b0.Value = 2000
    txt_4b0.Value = 1000
    ctl_49c.WindowTitle = 1
    mField_114 = 0
    Do
        ctl_49c.Value = 0.Text
    Loop
    ctl_49c.Value = "Addons"
    ctl_49c.Value = "Acc.Code"
    ctl_49c.Value = 0x543af0
    ctl_49c.Value = "UPDATEInEFF"
    ctl_49c.Value = "Ass.Val"
    ctl_49c.Value = "Cal.ON"
    ctl_49c.Value = 0
    ctl_49c.Value = 500
    ctl_49c.Value = 0
    ctl_494.WindowTitle = 1
    mField_114 = 0
    Do
        ctl_494.Value = 0.Text
    Loop
    ctl_494.Value = "Addons"
    ctl_494.Value = 0
    ctl_48c.WindowTitle = 1
    Do
        ctl_48c.Value = 0.Text
    Loop
    ctl_48c.Value = "Addons"
    ctl_48c.Value = "Acc.Code"
    ctl_48c.Value = "Line No"
    ctl_48c.Value = "Line "
    ctl_48c.Value = 0x569d5c
    ctl_48c.Value = "Ass.Val"
    ctl_48c.Value = "Cal.ON"
    ctl_48c.Value = 800
    ctl_48c.Value = 0
    ctl_48c.Value = 500
    ctl_4a8.WindowTitle = 1
    ctl_4a8.Value = "Description"
    ctl_4a8.Value = "Value"
    ctl_4a8.Value = "Addons"
    ctl_4a8.Value = 3000
    ctl_4a8.Value = 2000
    ctl_4ac.WindowTitle = 1
    ctl_4ac.Value = "Description"
    ctl_4ac.Value = "Value"
    ctl_4ac.Value = 3000
    ctl_4ac.Value = 2000
End Sub

Private Sub DeleteRecord_180a2d0()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_54 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_e4 As Variant
    mField_e4 = "select * from PTL_PO " & "where bt = '" & vVar_54 & "' " & "  and id_no = '" & vVar_a4 & "' "
    Set rs_30 = New ADODB.Recordset
    mField_e4 = "delete from ptll_po " & "where bt = '" & vVar_54 & "' " & "  and tran_type = '" & vVar_a4 & _
        "' " & "  and vchno = '" & vVar_e4 & "'"
End Sub

Private Sub Proc_0180c820()
    If CrystalReport_484.Value = 0 Then
        mField_88.MoveFirst
        mField_88.Find "name = '" & CrystalReport_484.Value & "'"
        If mField_88.EOF Then
            MsgBox "Tax Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub DeleteRecord_180cbb0()
    Dim rs_14 As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    Dim rs_50 As ADODB.Recordset
    Dim sSqlQuery As String
    mField_e4 = "delete from billprn"
    mField_e4 = "delete from billprnH"
    mField_e4 = "delete from billmp9"
    MsgBox "Invalid Transaction Type", 64, "Message"
    Do
        mField_194 = "Invalid Transaction Type"
        ctl_49c.Value = 0
        Call OpenRecordsetCon(rs_14, 8, 0)
        Call OpenRecordsetCon(rs_24, 8, 0)
        Call OpenRecordsetCon(rs_28, 8, 0)
        Set rs_34 = New ADODB.Recordset
        Set rs_20 = New ADODB.Recordset
        Set rs_30 = New ADODB.Recordset
        Do
            mField_e4 = "select * from infrem " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & _
                "' " & "  and vchno = '" & "' " & "order by remCode"
            Set rs_50 = New ADODB.Recordset
        Loop
    Loop
    sSqlQuery = "select * from billprn "
    sSqlQuery = "order by bt,tran_type,vchno"
    sSqlQuery = "select * from billprnH "
    sSqlQuery = "select * from billmp9 "
    sSqlQuery = "Select * from pth_po "
    sSqlQuery = "order by bt,vchno"
    sSqlQuery = "Select a.*,b.name from ptl_po a, item b "
    sSqlQuery = "order by bt,vchno,b.name "
    sSqlQuery = "Select a.*,b.name from pthl_po a, addons b "
End Sub

Private Sub QueryData_1812900()
    Dim vVar_88 As Variant
    mField_e4 = "select * from remmstP " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_60, "select * from remmstP " & "where bt = '" & mField_274 & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If 0x511ca0 = mRsTemp!tran_type Then
            If 1 = mRsTemp!tran_type Then
                CrystalReport_484.Value = vVar_88
            End If
            CrystalReport_484.Value = vVar_88
        End If
        If 1 = mRsTemp!tran_type Then
            CrystalReport_474.Value = vVar_88
        End If
        CrystalReport_474.Value = vVar_88
        If 1 = mRsTemp!tran_type Then
            If 1 = mRsTemp!tran_type Then
                mField_1d4 = 65535
            End If
            If 1 = mRsTemp!tran_type Then
                mField_1da = 65535
            End If
            If 1 = mRsTemp!tran_type Then
                mField_1dc = 65535
            Else
                If 1 = mRsTemp!tran_type Then
                    mField_1de = 65535
                Else
                    If 1 = mRsTemp!tran_type Then
                        mField_1e0 = 65535
                    Else
                        If 1 = mRsTemp!tran_type Then
                            mField_1e2 = 65535
                        Else
                            If 1 = mRsTemp!tran_type Then
                            Else
                                mField_1e6 = 65535
                                CrystalReport_478.Value = vVar_88
                                mField_1d6 = 65535
                                mField_1e8 = 65535
                                mField_208 = 65535
                                mField_20a = 65535
                                mField_20c = 65535
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Loop
End Sub

Private Sub QueryData_1816f60(ByRef pArg1 As Variant)
    Dim rs_38 As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_14 As Variant
    Dim vVar_e8 As Variant
    mField_e4 = "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & _
        "' " & "order by bt,vchno"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & _
        "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_e4 = "Select a.*,b.name,b.hsn_code " & "from ptl_po a, item b " & "where bt = '" & mField_274 & _
        "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name "
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "Select a.*,b.name,b.hsn_code " & "from ptl_po a, item b " & "where bt = '" & mField_274 & _
        "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    mField_e4 = "Select a.*,b.name from pthl_po a, addons b " & "where bt = '" & mField_274 & "' " & _
        "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "Select a.*,b.name from pthl_po a, addons b " & "where bt = '" & mField_274 & "' " & _
        "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    Do
        mField_e4 = "select * " & "from accmst " & "where acc_code = '" & rs_38!acc_code & "' "
        Call OpenRecordset(mField_2b8, "select * " & "from accmst " & "where acc_code = '" & rs_38!acc_code & "' ")
        mField_e4 = "select * " & "from addr " & "where acc_code = '" & rs_38!acc_code & "' "
        Call OpenRecordset(mField_c8, "select * " & "from addr " & "where acc_code = '" & rs_38!acc_code & "' ")
        If Not (mField_c8.RecordCount) Then
            mField_288 = 65535
        Else
        End If
        mField_138 = 1
        Do
            If mField_c8.RecordCount <= 10 Then
                mField_138 = 1
            End If
        Loop
        mField_e4 = "Select * from infrem " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & _
            "' " & "order by bt,vchno"
        Set rs_38 = New ADODB.Recordset
        rs_38.Open "Select * from infrem " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & _
            "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
        Do
            Do
                If Not rs_38.EOF Then
                    mField_29c = rs_38!remark
                End If
            Loop
        Loop
        rs_38.MoveFirst
        rs_38.Find "vchno = '" & rs_38!VchNo & "'"
        Do
            If rs_38!VchNo = rs_38!VchNo Then
                mField_284 = rs_38!Name
                Call Proc_00705520()
                mField_284 = vVar_14
                sVar_14 = "#####0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_284 = vVar_e8
                sVar_14 = "######0.000"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_284 = vVar_e8
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_284 = vVar_e8
                rs_38.MoveNext
            End If
        Loop
        If 0 > rs_38!goodamt Then
            mField_284 = ""
            Call Proc_00705520()
            mField_284 = rs_38!VchNo
            mField_284 = ""
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_284 = vVar_e8
        End If
        If Not (mField_c8.RecordCount) Then
            rs_38.Find "vchno = '" & rs_38!VchNo & "'"
            Do
                If Not rs_38.EOF Then
                    mField_284 = ""
                    Call Proc_00705520()
                    mField_284 = vVar_14
                    sVar_14 = "##0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_284 = rs_38!Type & " " & rs_38!uom & 0x506834
                    sVar_14 = "########0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_284 = vVar_e8
                End If
            Loop
        End If
        mField_284 = ""
        Call Proc_00705520()
        mField_284 = vVar_e8
        mField_284 = ""
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_284 = vVar_e8
        rs_38.MoveNext
    Loop
End Sub

Private Sub Proc_01819d80()
    Dim vVar_11c As Variant
    Dim vVar_14 As Variant
    mField_284 = mField_2b8!Name
    Call Proc_00705520()
    mField_284 = vVar_11c
    mField_284 = IIf(mField_288, mField_c8!address_1, "")
    Call Proc_00705520()
    mField_284 = vVar_11c
    mField_284 = IIf(mField_288, mField_c8!address_2, "")
    Call Proc_00705520()
    mField_284 = vVar_14
    mField_284 = IIf(mField_288, mField_c8!address_3, "")
    Call Proc_00705520()
    mField_284 = vVar_11c
    mField_284 = IIf(mField_288, mField_c8!City, "")
    Call Proc_00705520()
    mField_284 = "ReMark-1  " & mField_4
    mField_284 = IIf(mField_288, mField_c8!State, "") & " " & IIf(mField_288, mField_c8!Pin, "")
    Call Proc_00705520()
    mField_284 = "ReMark-2  " & mField_8
End Sub

Private Sub Proc_0181b310()
    Dim vVar_1d8 As Variant
    Dim vVar_8c As Variant
    Do
        If 1 <= txt_4b0.Value Then
            If ctl_49c.Value <> "" Then
                ctl_49c.Value = 0x4f05d0
            End If
            If ctl_49c.Value <> 0x4f05d0 Then
                ctl_49c.Value = CStr(0)
            Else
                ctl_49c.Value = ctl_49c.Value
            End If
            If ctl_49c.Value <> 0x502458 Then
                ctl_49c.Value = 0
            Else
            End If
        End If
    Loop
    txt_Value.Text = "N"
    Do
        If 1 <= vVar_8c Then
            txt_4b0.Value = 0
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    txt_Value.Text = "N"
    Do
        If 1 <= txt_4b0.Value Then
            txt_4b0.Value = Format(0, "######0.00")
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    txt_Value.Text = CStr(0)
    Do
        If 1 <= vVar_1d8 Then
            mField_23e = 1
            Do
                If ctl_48c.Value <> " " Then
                    txt_4b0.Value = Format(Val(ctl_48c.Value), "#0.00")
                    If 0x4f2078 = mRsTemp!line_roundoff Then
                        txt_4b0.Value = Format(Val(ctl_48c.Value), "#0.00")
                    End If
                End If
                mField_23e = 1
            Loop
            txt_4b0.Value = CStr(Val(ctl_49c.Value))
            txt_Value.Text = Format(Val(txt_4b0.Value), "######0.00")
        End If
    Loop
End Sub
