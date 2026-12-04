VERSION 5.00
Begin VB.Form frmPurchaseNew
   Caption         =   "frmPurchaseNew"
   Begin VB.Label lbl_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin VB.CommandButton cmd_304
   End
   Begin VB.CommandButton cmd_308
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin VB.Label lbl_318
   End
   Begin VB.CommandButton cmd_340
   End
   Begin VB.ComboBox cbo_348
   End
   Begin VB.ComboBox cbo_350
   End
   Begin VB.CommandButton cmd_35c
   End
   Begin VB.Label lbl_360
   End
   Begin VB.CommandButton cmd_368
   End
   Begin VB.TextBox txt_374
   End
   Begin VB.TextBox txt_378
   End
   Begin VB.TextBox txt_37c
   End
   Begin VB.TextBox txt_380
   End
   Begin VB.TextBox txt_384
   End
   Begin VB.TextBox txt_388
   End
   Begin VB.Label lbl_398
   End
   Begin VB.Label lbl_39c
   End
   Begin VB.ComboBox cbo_refnoP
   End
   Begin VB.Label lbl_3a8
   End
   Begin VB.CommandButton cmd_3b0
   End
   Begin MSComCtl2.DTPicker dtp_PayMode
   End
   Begin MSComctlLib.ListView lvw_3b8
   End
   Begin VB.ComboBox cbo_tran_type
   End
   Begin VB.ComboBox cbo_tax_inv_no
   End
   Begin VB.CommandButton cmd_3c4
   End
   Begin VB.ComboBox cbo_cr_day
   End
   Begin VB.ComboBox cbo_uid
   End
   Begin VB.ComboBox cbo_uid_3d4
   End
   Begin VB.ComboBox cbo_refno
   End
   Begin VB.TextBox txt_3e8
   End
   Begin VB.TextBox txt_3f4
   End
   Begin VB.TextBox txt_3f8
   End
   Begin VB.TextBox txt_3fc
   End
   Begin VB.TextBox txt_tran_amt
   End
   Begin VB.TextBox txt_414
   End
   Begin VB.CommandButton cmd_418
   End
   Begin VB.ComboBox cbo_41c
   End
   Begin VB.ComboBox cbo_420
   End
   Begin VB.ComboBox cbo_424
   End
   Begin VB.CommandButton cmd_428
   End
   Begin MSComCtl2.DTPicker dtp_42c
   End
   Begin VB.ComboBox cbo_434
   End
   Begin MSComCtl2.DTPicker dtp_438
   End
   Begin VB.ComboBox cbo_43c
   End
   Begin MSComctlLib.ProgressBar prg_addon_flag
   End
   Begin VB.TextBox txt_444
   End
   Begin VB.TextBox txt_448
   End
   Begin VB.TextBox txt_44c
   End
   Begin VB.ComboBox cbo_454
   End
   Begin MSComCtl2.DTPicker dtp_458
   End
   Begin VB.ComboBox cbo_45c
   End
   Begin MSComctlLib.ProgressBar prg_460
   End
   Begin VB.ComboBox cbo_46c
   End
   Begin MSComCtl2.DTPicker dtp_470
   End
   Begin VB.ComboBox cbo_474
   End
   Begin MSComCtl2.DTPicker dtp_478
   End
   Begin VB.CommandButton cmd_480
   End
   Begin VB.ComboBox cbo_484
   End
   Begin VB.CommandButton cmd_488
   End
   Begin VB.ComboBox cbo_48c
   End
   Begin VB.ComboBox cbo_tran_amt
   End
   Begin MSComCtl2.DTPicker dtp_494
   End
   Begin VB.ComboBox cbo_tran_nos
   End
   Begin VB.ComboBox cbo_tran_qty
   End
   Begin VB.ComboBox cbo_tran_qty_4a0
   End
   Begin VB.ComboBox cbo_line_roundoff
   End
   Begin VB.ComboBox cbo_unit_rate
   End
   Begin VB.TextBox txt_tran_nos
   End
   Begin VB.TextBox txt_4b0
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_4bc
   End
   Begin VB.TextBox txt_4c0
   End
   Begin VB.TextBox txt_Value
   End
   Begin VB.TextBox txt_id_no
   End
   Begin MSComctlLib.ProgressBar prg_4cc
   End
   Begin VB.TextBox txt_Name_4d4
   End
   Begin VB.TextBox txt_4d8
   End
   Begin VB.TextBox txt_4e0
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_4fc
   End
   Begin Crystal.CrystalReport CrystalReport_500
   End
   Begin Crystal.CrystalReport CrystalReport_50c
   End
   Begin Crystal.CrystalReport CrystalReport_510
   End
   Begin Crystal.CrystalReport CrystalReport_514
   End
   Begin Crystal.CrystalReport CrystalReport_518
   End
   Begin Crystal.CrystalReport CrystalReport_51c
   End
   Begin Crystal.CrystalReport CrystalReport_520
   End
   Begin VB.CommandButton cmd_524
   End
   Begin Crystal.CrystalReport CrystalReport_528
   End
   Begin Crystal.CrystalReport CrystalReport_534
   End
   Begin Crystal.CrystalReport CrystalReport_53c
   End
   Begin Crystal.CrystalReport CrystalReport_544
   End
   Begin VB.TextBox txt_554
   End
   Begin Crystal.CrystalReport CrystalReport_558
   End
   Begin Crystal.CrystalReport CrystalReport_55c
   End
   Begin Crystal.CrystalReport CrystalReport_564
   End
End
Attribute VB_Name = "frmPurchaseNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseNew (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm)
' SQL/ADO Procs : 76 (Total Procedures in Binary: 187)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_10c As Variant
Private mField_110 As Variant
Private mField_114 As Variant
Private mField_118 As Variant
Private mField_128 As Variant
Private mField_12a As Variant
Private mField_12c As Variant
Private mField_12e As Variant
Private mField_130 As Variant
Private mField_132 As Variant
Private mField_134 As Variant
Private mField_144 As Variant
Private mField_154 As Variant
Private mField_156 As Variant
Private mField_158 As Variant
Private mField_160 As Variant
Private mField_162 As Variant
Private mField_164 As Variant
Private mField_166 As Variant
Private mField_168 As Variant
Private mField_16a As Variant
Private mField_16c As Variant
Private mField_170 As Variant
Private mField_174 As Variant
Private mField_178 As Variant
Private mField_17c As Variant
Private mField_180 As Variant
Private mField_184 As Variant
Private mField_188 As Variant
Private mField_18c As Variant
Private mField_190 As Variant
Private mField_192 As Variant
Private mField_194 As Variant
Private mField_198 As Variant
Private mField_19c As Variant
Private mField_1a4 As Variant
Private mField_1a8 As Variant
Private mField_1ac As Variant
Private mField_1c0 As Variant
Private mField_1c4 As Variant
Private mField_1c8 As Variant
Private mField_1cc As Variant
Private mField_1d0 As Variant
Private mField_1d4 As Variant
Private mField_1e4 As Variant
Private mField_1e8 As Variant
Private mField_1f4 As Variant
Private mField_1fc As Variant
Private mField_200 As Variant
Private mField_204 As Variant
Private mField_206 As Variant
Private mField_208 As Variant
Private mField_20a As Variant
Private mField_20c As Variant
Private mField_20e As Variant
Private mField_210 As Variant
Private mField_212 As Variant
Private mField_214 As Variant
Private mField_216 As Variant
Private mField_218 As Variant
Private mField_21a As Variant
Private mField_21c As Variant
Private mField_230 As Variant
Private mField_23c As Variant
Private mField_23e As Variant
Private mField_240 As Variant
Private mField_244 As Variant
Private mField_250 As Variant
Private mField_254 As Variant
Private mField_260 As Variant
Private mField_262 As Variant
Private mField_264 As Variant
Private mField_268 As Variant
Private mField_26c As Variant
Private mField_270 As Variant
Private mField_272 As Variant
Private mField_274 As Variant
Private mField_27c As Variant
Private mField_280 As Variant
Private mField_284 As Variant
Private mField_286 As Variant
Private mField_288 As Variant
Private mField_290 As Variant
Private mField_294 As Variant
Private mField_298 As Variant
Private mField_29c As Variant
Private mField_2a0 As Variant
Private mField_2a4 As Variant
Private mField_2a8 As Variant
Private mField_2ac As Variant
Private mField_2b0 As Variant
Private mField_2b4 As Variant
Private mField_2b8 As Variant
Private mField_2ba As Variant
Private mField_2bc As Variant
Private mField_2c0 As Variant
Private mField_2d4 As Variant
Private mField_2f0 As Variant
Private mField_2f4 As Variant
Private mField_2f8 As Variant
Private mField_2fc As Variant
Private mField_300 As Variant
Private mField_304 As Variant
Private mField_308 As Variant
Private mField_30c As Variant
Private mField_310 As Variant
Private mField_314 As Variant
Private mField_318 As Variant
Private mField_31c As Variant
Private mField_320 As Variant
Private mField_324 As Variant
Private mField_328 As Variant
Private mField_32c As Variant
Private mField_330 As Variant
Private mField_338 As Variant
Private mField_33c As Variant
Private mField_340 As Variant
Private mField_344 As Variant
Private mField_348 As Variant
Private mField_34a As Variant
Private mField_34c As Variant
Private mField_354 As Variant
Private mField_35c As Variant
Private mField_360 As Variant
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
Private mField_cc As Variant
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

Private Sub Proc_014317b0()
    If mField_4c.RecordCount > 0 Then
        mField_4c.MoveFirst
    End If
End Sub

Private Sub PrintReport_1432100()
    Dim vVar_20 As Variant
    Dim vVar_40 As Variant
    CrystalReport_520.Value = vVar_40
    CrystalReport_520.ReportFileName = "acc_code"
    If mField_294 = 0x4f52a8 Then
        CrystalReport_520.Value = vVar_20
    End If
    mField_114 = "select * from addr "
    Call OpenRecordset(mField_ec, "select * from addr ")
End Sub

Private Sub QueryData_1432450()
    If cbo_tran_type <> 0 Then
        cbo_tran_type.Text = ""
    End If
    If cbo_cr_day <> 0 Then
        cbo_cr_day.Text = "N"
    End If
    If mField_294 = 0x4f52a8 Then
        mField_114 = "select * from addr " & "where acc_code = '" & cbo_cr_day!acc_code & "'"
        Call OpenRecordset(mField_ec, "select * from addr " & "where acc_code = '" & cbo_cr_day!acc_code & "'")
        If Not (mField_ec.RecordCount) Then
            cbo_cr_day.Text = CStr(Val(mField_ec!cr_day))
        End If
    End If
End Sub

Private Sub Proc_01432a30()
    Dim vVar_58 As Variant
    If 0 <> "Cash" Then
        If mField_54 < 0 Then
            Do
                Do
                    Do
                        MsgBox "Please Select Account Name From List", 64, "Message"
                    Loop
                Loop
            Loop
            If "Y" = Trim(CrystalReport_520.Value) Then
                MsgBox "Do Not Use Account Master ..Account Lock ", 64, "Message"
            Else
                If CrystalReport_518.Value <> 0 Then
                    CrystalReport_518.Value = vVar_58
                End If
                mField_350 = CrystalReport_518.Value
                CrystalReport_520.Value = vVar_58
                mField_358 = Trim("")
                If "" = Trim("") Then
                    MsgBox "GST No. Not Define", 0
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_01434fa0()
    If dtp_470 = 0 Then
        If "-" <> Left(dtp_470.Value, 1) Then
            MsgBox "Please Select From List", 64, "Message"
        End If
    End If
End Sub

Public Sub cboAddIE_LostFocus()
    Dim sVar_34 As String
    Dim vVar_88 As Variant
    If mField_128 = 1 Then
        ctl_540.Value = dtp_470.Value
        ctl_540.Value = CrystalReport_544.Value
        ctl_540.Value = cbo_46c.Text
        ctl_540.Value = cbo_474.Text
        ctl_540.Value = CrystalReport_544.Value
        If "" = Trim(txt_4bc.Text) Then
            ctl_540.Value = txt_554.Value
        Else
            ctl_540.Value = txt_4bc.Text
        End If
        ctl_540.Value = Left(dtp_478.Value, 1)
        Do
            Do
                ctl_540.Value = ctl_540.Value
            Loop
        Loop
        ctl_540.WindowTitle = ctl_540.WindowTitle
        Me = ctl_540.WindowTitle
    Else
        Me = (ctl_540.WindowTitle + 1)
        ctl_540.WindowTitle = ((ctl_540.WindowTitle + 1) + 1)
        ctl_540.Value = Format((ctl_540.WindowTitle + 1), "JV")
        ctl_540.Value = dtp_470.Value
        ctl_540.Value = CrystalReport_544.Value
        ctl_540.Value = cbo_46c.Text
        ctl_540.Value = cbo_474.Text
        ctl_540.Value = CrystalReport_544.Value
        If "" = Trim(txt_4bc.Text) Then
            ctl_540.Value = txt_554.Value
        Else
            ctl_540.Value = txt_4bc.Text
        End If
        ctl_540.Value = Left(dtp_478.Value, 1)
    End If
    CrystalReport_544.Value = vVar_88
    cbo_46c.Text = ""
    cbo_474.Text = ""
    txt_4bc.Text = ""
    sVar_34 = "cboAddIE_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01438370()
    If " " <> Left(dtp_478.Value, 1) Then
        MsgBox "Pl. select from List", 64, "Message"
    End If
End Sub

Private Sub PrintReport_1438930()
    Dim vVar_48 As Variant
    If Not ("" = Trim(CrystalReport_544.Value)) Then
        CrystalReport_544.ReportFileName = "addons"
        mField_90.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
        CrystalReport_544.Value = vVar_48
        Do
            If CrystalReport_544.Value <> ctl_540.Value Then
                If mField_128 = 1 Then
                Else
                    MsgBox "Addons Already Present", 64, "Message"
                End If
            End If
        Loop
        MsgBox "Addons Already Present", 64, "Message"
    End If
End Sub

Private Sub Proc_01439dd0()
    If Not ("" = Trim(CrystalReport_53c.Value)) Then
        mField_94.MoveFirst
        mField_94.Find "name = '" & CrystalReport_53c.Value & "'"
        If mField_94.EOF Then
            MsgBox "Other Addons Not Found In Master", 64, "Message"
        Else
        End If
    End If
    MsgBox "Addons Already Present", 64, "Message"
End Sub

Private Sub Proc_0143a490()
    If Not ("" = Trim(CrystalReport_534.Value)) Then
        mField_90.MoveFirst
        MsgBox "Addons Not Found In Master", 64, "Message"
    End If
    MsgBox "Addons Already Present", 64, "Message"
End Sub

Private Sub PrintReport_143ba90(ByRef pArg1 As Variant)
    Dim rs_24 As ADODB.Recordset
    Dim vVar_74 As Variant
    Dim vVar_78 As Variant
    If pArg1 = 122 Then
        If mField_34a = 0 Then
            mField_114 = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
            mField_34a = 65535
        Else
            If "CREDIT NOTE" = UCase(gDefaultTranType) Then
                mField_114 = "Select * from accmst " & "where final_grp = 'A000000004' " & _
                    "  and grp_flag <> 'Y' " & "order by name"
            Else
                mField_114 = vVar_74 & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & _
                    "order by name"
            End If
        End If
        Set rs_24 = New ADODB.Recordset
        rs_24.Open vVar_74 & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & _
            "order by name", mRs, adOpenDynamic, adLockOptimistic
        mField_114 = CrystalReport_510.Value
        CrystalReport_510.Value = vVar_78
        CrystalReport_510.ReportFileName = "Acc_code"
        CrystalReport_510.Value = vVar_78
    End If
End Sub

Private Sub Proc_0143c2c0()
    Dim vVar_40 As Variant
    Dim vVar_50 As Variant
    mField_58.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    CrystalReport_510.Value = vVar_40
    CrystalReport_510.Value = vVar_50
    mField_264 = mField_58!acc_code
End Sub

Private Sub QueryData_143cba0()
    Dim vVar_118 As Variant
    Dim vVar_60 As Variant
    Dim vVar_70 As Variant
    Dim vVar_90 As Variant
    CrystalReport_55c.Value = vVar_90
    mField_328 = 0 = mField_118
    mField_32c = ""
    mField_114 = ""
    mField_168 = 1
    Do
        If -1 <= -1 Then
            If txt_554.Value <> "" Then
                mField_114 = "(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
                    CStr(Val(txt_554.Value)) & ") OR "
            End If
        End If
    Loop
    If "" <> Trim("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ") Then
        mField_114 = Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR "))
    End If
    mField_32c = Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
        ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
        ") OR "))
    mField_330 = New Object
    If mField_35c = "D" Then
        mField_114 = "select * from chh " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' "
        Call OpenRecordset(mField_fc, "select * from chh " & "where chno = '" & Left("(b.chno = '" & _
            txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ")) & "' ")
        If CrystalReport_518.Value <> 0 Then
            If 0 <> mField_fc!agentcode Then
                mField_64.MoveFirst
                CrystalReport_518.Value = vVar_60
            End If
        End If
        mField_114 = "select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = " & _
            CStr("select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = ") & _
            " "
        Call OpenRecordset(mField_fc, "select * from chl " & "where chno = '" & Left("(b.chno = '" & _
            txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = " & CStr("select * from chl " & _
            "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = ") & " ")
        If Not (mField_fc.RecordCount) Then
            MsgBox "Invalid Challan No / Line", 64, "Message"
        Else
            mField_7c.MoveFirst
            mField_7c.Find "itemcode = " & mField_fc!itemcode
            CrystalReport_558.Value = vVar_70
            CrystalReport_558.Value = vVar_60
            CrystalReport_55c.Value = vVar_70
            cbo_tran_nos.Text = mField_fc!tran_nos
            cbo_tran_qty_4a0.Text = mField_fc!tran_qty
            cbo_tran_qty.Text = CStr(Val(mField_fc!tran_qty))
            dtp_494.Value = vVar_118
            CrystalReport_55c.Value = vVar_90
            cbo_unit_rate.AddItem 500
        End If
    End If
    If mField_35c = 0x4f557c Then
        mField_114 = "select * from PTH_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' "
        Call OpenRecordset(mField_fc, "select * from PTH_PO " & "where vchno = '" & Left("(b.chno = '" & _
            txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' ")
        If CrystalReport_518.Value <> 0 Then
            If 0 <> mField_fc!agentcode Then
                mField_64.MoveFirst
                CrystalReport_518.Value = vVar_60
            End If
        End If
        mField_114 = "select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & _
            "  and line_no = " & CStr("select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & _
            txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & "  and line_no = ") & " "
        Call OpenRecordset(mField_fc, "select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & _
            txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & _
            ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & _
            CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & "  and line_no = " & _
            CStr("select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & _
            "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & _
            "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & _
            "  and line_no = ") & " ")
        If Not (mField_fc.RecordCount) Then
            MsgBox "Invalid Challan No / Line", 64, "Message"
        Else
            mField_7c.MoveFirst
            mField_7c.Find "itemcode = " & 8!itemcode
            CrystalReport_558.Value = vVar_70
            CrystalReport_558.Value = vVar_60
            CrystalReport_55c.Value = vVar_70
            cbo_tran_nos.Text = (mField_fc!tran_nos - mField_fc!Rec_Qty)
            cbo_tran_qty_4a0.Text = mField_fc!tran_qty
            cbo_tran_qty.Text = CStr(Val(mField_fc!tran_qty))
            cbo_unit_rate.Text = mField_fc!unit_rate
            dtp_494.Value = vVar_118
            cbo_unit_rate.Text = mField_fc!unit_rate
            cbo_tran_nos.AddItem -1
            CrystalReport_558.Value = vVar_90
        End If
    End If
End Sub

Private Sub Proc_01440400()
    Dim vVar_18 As Variant
    Dim vVar_44 As Variant
    Dim vVar_74 As Variant
    Dim vVar_c4 As Variant
    Dim vVar_c8 As Variant
    If mField_23c <> 0 Then
        mField_2f4 = 0
        mField_2f8 = 0
    Else
    End If
    If "N" = mField_7c!item_type Then
        cbo_tran_qty.Text = "0.00"
        cbo_tran_nos.Text = "1.00"
        cbo_tran_qty_4a0.Text = "1.00"
        dtp_494.Value = vVar_18
        cbo_48c.Text = "0.00"
        cbo_420.Text = "0.00"
        cbo_424.Text = "0.00"
        cbo_41c.Text = "N"
        cbo_unit_rate.Text = "0.00"
        cbo_line_roundoff.AddItem vVar_c4
    End If
    cbo_tran_qty.Text = 0x4f2078
    dtp_494.Value = vVar_c8
    dtp_494.Value = vVar_c4
    If mField_294 = 0x4f52a8 Then
        cbo_tran_nos.Text = CStr(1)
        cbo_tran_qty_4a0.Text = CStr(1)
    End If
    If mField_20e <> 0 Then
        If CrystalReport_55c.Value = 0 Then
            cbo_484.AddItem cmd_480
            If mField_2ac = "PU" Then
                If mField_21c <> 0 Then
                    CrystalReport1.Value = vVar_74
                    Do
                        If ctl_32c <= ctl_32c Then
                            CrystalReport1.Value = vVar_44
                        End If
                    Loop
                End If
            End If
        End If
    End If
    If gVar_189328c <> 0 Then
        cbo_tran_qty.Text = "1.00"
        cbo_tran_nos.Text = CStr(Val(mField_7c!defa_qty))
        cbo_tran_qty_4a0.Text = CStr(Val(mField_7c!defa_qty))
        dtp_494.Value = -1
        cbo_48c.Text = "0.00"
        cbo_420.Text = "0.00"
        cbo_424.Text = "0.00"
        cbo_41c.Text = "N"
        cbo_unit_rate.Text = CStr(Val(mField_7c!srate))
        cbo_line_roundoff.Text = CStr(Val(CStr(0)))
        CrystalReport_558.Value = vVar_74
    End If
End Sub

Private Sub QueryData_1442910()
    Dim rs_18 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_78 As Variant
    Dim vVar_88 As Variant
    Dim vVar_f8 As Variant
    If mField_294 = "INQ." Then
        CrystalReport_558.Value = vVar_f8
    End If
    If gVar_189328c <> 0 Then
        Do
            MsgBox "InValid BARCODE", 64, "Invalid BARCODE"
            Do
                CrystalReport_558.Value = vVar_88
            Loop
            If 1 <> mField_118 Then
                If mField_32c = "" Then
                    CrystalReport_55c.Value = vVar_78
                End If
                If mField_354 = 1 Then
                    If mField_358 = "" Then
                        mField_114 = "select * from priselist " & "where bt = '" & mField_2ac & "' " & _
                            "  and acc_code = '" & mField_350 & "' " & "  and itemcode = " & _
                            CrystalReport_558.Value & " "
                    Else
                        mField_114 = "select a.* from priselist a, accmst b " & "where a.bt = '" & _
                            mField_2ac & "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & _
                            mField_358 & "' " & "  and itemcode = " & CrystalReport_558.Value & " " & _
                            "order by format(lstdate,'yyyymmdd')"
                    End If
                    Call OpenRecordsetCon(rs_18, "select a.* from priselist a, accmst b " & "where a.bt = '" & _
                        mField_2ac & "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & _
                        mField_358 & "' " & "  and itemcode = " & CrystalReport_558.Value & " " & _
                        "order by format(lstdate,'yyyymmdd')", mRs)
                    Set rs_18 = New ADODB.Recordset
                End If
            End If
        Loop
    End If
    If "" <> Trim(mField_16c) Then
        If mField_16c <> CrystalReport_558.Value Then
            MsgBox "Privious Item A/c Not Match With Currwnt A/c" & Trim(mField_16c) & _
                "Do You Want To Continue ? ", 36, "A/c Mismatch"
        End If
    End If
    mField_114 = "select * from catmast where catno = "
    Call OpenRecordsetCon(mField_80, "select * from catmast where catno = ", gCon)
    sSqlQuery = "select a.vchdate,b.unit_rate "
    sSqlQuery = "where a.bt = b.bt "
    sSqlQuery = "order by a.vchdate"
End Sub

Public Sub cboLineIE_LostFocus()
    Dim sVar_34 As String
    Dim vVar_88 As Variant
    ctl_530.Value = dtp_438.Value
    ctl_530.Value = CrystalReport_534.Value
    ctl_530.Value = cbo_434.Text
    ctl_530.Value = cbo_43c.Text
    ctl_530.Value = CrystalReport_534.Value
    If "" = Trim(txt_44c.Text) Then
        ctl_530.Value = txt_4c0.Text
    Else
        ctl_530.Value = txt_44c.Text
    End If
    ctl_530.Value = txt_448.Text
    ctl_530.Value = "N"
    ctl_530.Value = Left(dtp_42c.Value, 1)
    If ctl_530.Value <> 0x502458 Then
        ctl_530.Value = " "
    End If
    Do
        Do
            ctl_530.Value = ctl_530.Value
        Loop
    Loop
    ctl_530.WindowTitle = 8
    Do
        If ctl_530 <= ctl_530 Then
            If ctl_530.Value <> txt_448.Text Then
                ctl_530.Value = 350
            Else
                ctl_530.Value = 0
            End If
        End If
    Loop
    ctl_530.WindowTitle = 0
    ctl_530.Value = Format(0, "JV")
    ctl_530.Value = dtp_438.Value
    ctl_530.Value = CrystalReport_534.Value
    ctl_530.Value = cbo_434.Text
    ctl_530.Value = cbo_43c.Text
    ctl_530.Value = CrystalReport_534.Value
    If "" = Trim(txt_44c.Text) Then
        ctl_530.Value = txt_4c0.Text
    Else
        ctl_530.Value = txt_44c.Text
    End If
    ctl_530.Value = txt_448.Text
    ctl_530.Value = "N"
    ctl_530.Value = Left(dtp_42c.Value, 1)
    CrystalReport_534.Value = vVar_88
    cbo_434.Text = ""
    cbo_43c.Text = ""
    txt_44c.Text = ""
    txt_444.Text = cbo_line_roundoff.Text
    Do
        If ctl_530.Value <> txt_448.Text Then
            If 0x4f9a8c = Left(ctl_530.Value, 1) Then
                txt_444.Text = CStr(Val(cbo_43c.Text))
            Else
                txt_444.Text = CStr(Val(ctl_530.Value))
            End If
        End If
    Loop
    sVar_34 = "cboLineIE_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub PrintReport_14498f0()
    Dim vVar_30 As Variant
    CrystalReport_520.Value = vVar_30
    CrystalReport_520.ReportFileName = "acc_code"
End Sub

Private Sub PrintReport_1449bc0()
    Dim vVar_50 As Variant
    If "" = Trim(dtp_PayMode.Value) Then
    Else
        mField_114 = CrystalReport_520.Value
        CrystalReport_520.Value = vVar_50
        CrystalReport_520.ReportFileName = "acc_code"
        If mField_294 = 0x4f52a8 Then
            CrystalReport_520.Value = vVar_50
        End If
    End If
End Sub

Private Sub PrintReport_144a130()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_3c As Variant
    Dim vVar_4c As Variant
    Dim vVar_5c As Variant
    If mField_294 = 0x4f52a8 Then
        cbo_uid_3d4.Text = GetSeries()
        mField_280 = Trim(mRsCheck!Series)
    Else
    End If
    If mField_262 = -1 Then
        If mField_20c = 0 Then
            mField_114 = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
            Set rs_20 = New ADODB.Recordset
            rs_20.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "order by name", mRs, adOpenDynamic, adLockOptimistic
            CrystalReport_510.Value = vVar_5c
            CrystalReport_510.ReportFileName = "Acc_code"
        End If
        rs_20.MoveFirst
        CrystalReport_510.Value = vVar_3c
        CrystalReport_510.Value = vVar_4c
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
    mRsTemp.Find "name = '" & CrystalReport_514.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
    Me = "Y"
    Me = "N"
    If 3 = vVar_48 Then
        mField_20c = 65535
    End If
    If 1 = vVar_40 Then
        dtp_PayMode.Value = "Cash"
    Else
        If 2 = vVar_40 Then
            dtp_PayMode.Value = "Credit"
        End If
    End If
    Me = ""
    mField_168 = 1
    Do
        Me = mField_308 & "'" & Mid(vVar_40, vVar_68, 2) & "',"
    Loop
    Me = Left(mField_308 & "'" & Mid(vVar_40, vVar_68, 2) & "',", Len(mField_308))
    Me = "select * from addons " & "where format(addons,'00') in (" & mField_308 & ") " & "order by disp_sr"
    Me = "select * from addons " & "where addons = -1 " & "order by disp_sr"
    Call OpenRecordset("select * from addons " & "where addons = -1 " & _
        "order by disp_sr", "select * from addons " & "where addons = -1 " & "order by disp_sr")
    If mField_262 = -1 Then
        If "" = vVar_40 Then
            MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
        Else
            If mField_294 = "Edit" Then
            Else
                Me = vVar_40
            End If
            Me = vVar_40
            If mField_1c8 = 0x4f792c Then
                vVar_40.Text = "Rate"
            Else
                vVar_40.Text = 0x503568
            End If
            ctl_540.Value = vVar_40.Text
            If mField_294 <> "Edit" Then
                Me = "select * from remmstP " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & _
                    vVar_40 & "' " & "order by remcode"
                Call OpenRecordsetCon("select * from remmstP " & "where bt = '" & mField_2ac & "' " & _
                    "  and tran_type = '" & vVar_40 & "' " & "order by remcode", "select * from remmstP " & _
                    "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & "' " & _
                    "order by remcode", "select * from remmstP " & "where bt = '" & mField_2ac & "' " & _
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
    mRsTemp.Find "name = '" & CrystalReport_564.Value & "'"
    If mRsTemp.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        Me = vVar_40
        If mField_1c8 = 0x4f792c Then
            vVar_40.Text = "Rate"
        Else
            vVar_40.Text = 0x503568
        End If
        ctl_540.Value = vVar_40.Text
        If gVar_18931d8 = 1 Then
            Me = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & _
                "' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & _
                "order by bt,tran_type,vchno"
        Else
            Me = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & _
                "' " & "order by bt,tran_type,vchno"
        End If
        Set rs_3c = New ADODB.Recordset
        mField_70.Open mField_114, 28, adOpenDynamic, adLockOptimistic
        sVar_30 = "cboTranTypeFind_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0144eb60()
    If CrystalReport_55c.Value = 0 Then
        If Not ("" = Trim(CrystalReport_558.Value)) Then
            mField_88.MoveFirst
            mField_88.Find "unit = '" & CrystalReport_55c.Value & "'"
            If mField_88.EOF Then
                MsgBox "Unit Not Found In Master", 64, "Message"
            End If
        End If
    End If
End Sub

Private Sub Proc_0144f0a0()
    Dim vVar_94 As Variant
    If "" = Trim(ctl_560) Then
        CrystalReport_564.Value = vVar_94
    Else
        mField_6c.Find "tran_type = '" & ctl_560!tran_type & "'"
        mField_6c.Find "vchno = '" & ctl_560.Value & "'"
        If mField_6c.EOF = -1 Then
            mField_6c.MoveFirst
            mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
            mField_6c.Find "vchno = '" & ctl_560.Value & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "Voucher Not Found", 64, "Message"
                Do
                    Do
                        CrystalReport_564.Value = vVar_94
                        ctl_52c.WindowTitle = 0
                        Call Proc_0070dd40(ctl_394, 0)
                    Loop
                Loop
            End If
        End If
    End If
End Sub

Private Sub QueryData_1450140()
    mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If CrystalReport_4fc.Value <> "" Then
        mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport_4fc.Value & "' "
    End If
    If CrystalReport_500.Value <> "" Then
        mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_500.Value & "' "
    End If
    If cbo_350.Text <> "" Then
        mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_500.Value & "' " & "  and trim(vchno) = '" & cbo_350.Text & "' "
    End If
    If cbo_348.Text <> "" Then
        mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
            mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & _
            CrystalReport_500.Value & "' " & "  and trim(vchno) = '" & cbo_350.Text & "' " & _
            "  and trim(refno) = '" & cbo_348.Text & "' "
    End If
    mField_114 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_500.Value & "' " & "  and trim(vchno) = '" & cbo_350.Text & "' " & _
        "  and trim(refno) = '" & cbo_348.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"
    Call OpenRecordset(mField_10c, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & _
        "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & _
        mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & _
        CrystalReport_500.Value & "' " & "  and trim(vchno) = '" & cbo_350.Text & "' " & _
        "  and trim(refno) = '" & cbo_348.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno")
End Sub

Private Sub QueryData_1451590()
    Dim rs_28 As ADODB.Recordset
    mField_114 = "select * from lrh " & "where bt = 'PU' " & "  and close_flag <> 'C'"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from lrh " & "where bt = 'PU' " & _
        "  and close_flag <> 'C'", mRs, adOpenDynamic, adLockOptimistic
    If rs_28.RecordCount <= 0 Then
        MsgBox "NO LR Pending", 64, "Message"
    End If
    ctl_4ec.WindowTitle = 0
    ctl_4ec.Value = 1500
    ctl_4ec.Value = 1200
    ctl_4ec.Value = 2000
    ctl_4ec.Value = 0
    ctl_4ec.Value = 2000
    Do
        If Not mField_f4.EOF Then
            If Not (mField_f8.RecordCount) Then
                mField_f8.MoveFirst
            End If
        End If
        If -1 = 0 Then
            ctl_4ec.WindowTitle = ctl_4ec.WindowTitle
            ctl_4ec.Value = mField_f4!lr_no
            ctl_4ec.Value = mField_f4!lr_date
            ctl_4ec.Value = mField_f4!Name
            ctl_4ec.Value = mField_f4!rem_1
            ctl_4ec.Value = mField_f4!rem_2
            ctl_4ec.Value = mField_f4!rem_3
        End If
        mField_f4.MoveNext
    Loop
    MsgBox "NO LR Pending", 64, "Message"
End Sub

Public Sub cmdPrintBill_Click()
    Dim sVar_30 As String
    Dim sVar_34 As String
    Dim sVar_3c As String
    Dim sVar_40 As String
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim vVar_110 As Variant
    Dim vVar_34 As Variant
    Dim vVar_50 As Variant
    Dim vVar_64 As Variant
    If gDefaultTranType = "Sales" Then
        ctl_364.Text = txt_tran_amt.Text
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "series = 'BILL'"
    mRsCheck.MoveFirst
    mRsCheck.Find "series = 'BILL'"
    sVar_30 = "Bill.rpt"
    sVar_54 = 0
    sVar_50 = 0
    sVar_4c = 0
    CrystalReport_50c.DataFiles(vVar_50) = gDataPath & "Accurate.mdb"
    If "PU" = vVar_64 Then
        CrystalReport_50c.ReportFileName = App.Path & "\Reports\" & Trim("") & ".rpt"
    Else
        CrystalReport_50c.ReportFileName = App.Path & "\Reports\BILL_CN.RPT"
    End If
    CrystalReport_50c.Value = gConStr
    CrystalReport_50c.UserName = "admin"
    CrystalReport_50c.Password = App.Path & "\Reports\BILL_CN.RPT" & gDbPassword
    CrystalReport_50c.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_50c.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_50c.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_50c.Value = "mBankAcNo =  '" & CStr(0xdfb74900) & "'"
    CrystalReport_50c.Value = "mBankIFSC =  '" & "FDRL0002195" & "'"
    CrystalReport_50c.Destination = 1
    CrystalReport_50c.Destination = 0
    Do
        If CrystalReport_50c <= CrystalReport_50c.Value Then
            Me = CrystalReport_50c.Value
            CrystalReport_50c.Value = vVar_110
            CrystalReport_50c.DataFiles(Me) = gDataPath & "Accurate.mdb"
            CrystalReport_50c.Value = gConStr
            CrystalReport_50c.UserName = "admin"
            CrystalReport_50c.Password = gDataPath & "Accurate.mdb" & gDbPassword
        End If
    Loop
    CrystalReport_50c.Action = 1
    MsgBox "Print Bill / Challan ?" & gDataPath & "Accurate.mdb" & "YES - BILL" & _
        "NO - CHALLAN", 35, "Bill / Challan Print"
    If mField_2ac = "SL" Then
        sVar_34 = 0x5067c0
        Call GetPrintSetup()
        Me = 0x5067c0
        If Me <= 101 Then
            If Me <> 101 Then
                If Me <> 0 Then
                    If Me <> 1 Then
                        If Me <> 2 Then
                            Call Proc_0099a130()
                            sVar_3c = 0
                            Call Proc_009afd90()
                        Else
                            sVar_3c = 0
                            Call Proc_009bcfb0()
                            sVar_3c = 0
                            Call Proc_009cd920()
                            sVar_3c = 0
                            Call Proc_009e3830()
                            sVar_3c = 0
                            Call Proc_009ec210()
                            sVar_3c = 0
                            Call Proc_009f7980()
                        End If
                    End If
                End If
            End If
        End If
    Else
        sVar_34 = 0x506610
        Call GetPrintSetup()
        Me = vVar_34
        If Me <= 101 Then
            If Me <> 101 Then
                If Me <> 0 Then
                    If Me <> 1 Then
                        If Me <> 2 Then
                            Call Proc_009b65c0()
                        Else
                            Call Proc_009b65c0()
                            sVar_3c = 0
                            Call Proc_009d87d0()
                            Call Proc_009b65c0()
                        End If
                    End If
                End If
            End If
        End If
    End If
    sVar_34 = 0x53d04c
    Call GetPrintSetup()
    Me = vVar_34
    If Me <> 0 Then
        If Me <> 1 Then
            If Me <> 2 Then
                Call Proc_009a4850()
                Call Proc_009ab800()
            Else
                Call Proc_009ab800()
                Call Proc_009a4850()
            End If
        End If
    End If
    Call Proc_00999cc0()
    sVar_40 = "cmdPrintBill_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_014573d0()
    Dim vVar_2c As Variant
    Dim vVar_40 As Variant
    If Not ("" = Trim(ctl_31c.Text)) Then
        ctl_4f0.WindowTitle = ctl_4f0.WindowTitle
        ctl_4f0.Value = 0x5041f8
        Do
            ctl_4f0.Value = CStr(vVar_2c)
            ctl_4f0.Value = ctl_31c.Text
            ctl_4f0.Value = ctl_320.Text
            ctl_4f0.Value = CrystalReport1.Value
        Loop
        Do
            If CrystalReport1.Value <= vVar_40 Then
                Do
                    If mField_274 <= 0 Then
                        ctl_4f0.Value = ctl_4f0
                    End If
                Loop
            End If
        Loop
    End If
    ctl_4f0.WindowTitle = ctl_4f0
    ctl_4f0.Value = 0x5041f8
    ctl_4f0.Value = ctl_324.Text
    ctl_4f0.Value = ctl_328.Text
    ctl_4f0.Value = ctl_32c.Text
End Sub

Private Sub Proc_01458fb0()
    Dim vVar_24 As Variant
    If mField_10c.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "tran_type = '" & vVar_24 & "'"
        If mRsTemp.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub QueryData_14598a0()
    Dim vVar_4c As Variant
    Dim vVar_5c As Variant
    Dim vVar_7c As Variant
    mField_114 = ""
    mField_168 = 1
    Do
        If Me <= Me Then
            If txt_554.Value <> "" Then
                mField_114 = "Sauda.SaudaDocNo = " & txt_554.Value & " or "
            End If
            mField_168 = 1
        End If
    Loop
    If "" <> Trim("Sauda.SaudaDocNo = " & txt_554.Value & " or ") Then
        mField_114 = Left("Sauda.SaudaDocNo = " & txt_554.Value & " or ", Len("Sauda.SaudaDocNo = " & _
            txt_554.Value & " or "))
    End If
    mField_338 = CStr(Val(Left("Sauda.SaudaDocNo = " & txt_554.Value & " or ", Len("Sauda.SaudaDocNo = " & _
        txt_554.Value & " or "))))
    mField_34c = 65535
    mField_114 = "select * from sauda " & "where saudadocno = " & CStr(Val(Left("Sauda.SaudaDocNo = " & _
        txt_554.Value & " or ", Len("Sauda.SaudaDocNo = " & txt_554.Value & " or "))))
    Call OpenRecordset(mField_100, "select * from sauda " & "where saudadocno = " & _
        CStr(Val(Left("Sauda.SaudaDocNo = " & txt_554.Value & " or ", Len("Sauda.SaudaDocNo = " & _
        txt_554.Value & " or ")))))
    If 0 <> mField_100!agentcode Then
        CrystalReport_518.Value = vVar_4c
    End If
    MsgBox "Invalid Sauda No", 64, "Message"
    CrystalReport_558.Value = vVar_5c
    CrystalReport_558.Value = vVar_4c
    CrystalReport_55c.Value = vVar_5c
    CrystalReport_558.Value = vVar_7c
End Sub

Private Sub Proc_0145b100()
    Dim vVar_108 As Variant
    If mField_294 <> "INQ." Then
        txt_388.Text = CStr(0)
        txt_384.Text = CStr(0)
        txt_380.Text = CStr(0)
        Do
            If ctl_508.Value <> txt_37c.Text Then
                ctl_508.Value = "C"
            End If
        Loop
        Do
            If 1 <= 0 Then
                ctl_508.WindowTitle = ctl_508.WindowTitle
                ctl_508.Value = ctl_504.Value
                txt_388.Text = Format(Val(ctl_504.Value), "###0.000")
                txt_384.Text = Format(Val(ctl_504.Value), "###0.000")
                txt_380.Text = Format(Val(ctl_504.Value), "###0.000")
            End If
        Loop
    End If
    txt_374.Text = Format(Val(txt_384.Text), "###0.000")
    cbo_tran_qty_4a0.Text = txt_388.Text
    cbo_tran_qty_4a0.AddItem vVar_108
End Sub

Private Sub QueryData_145ce00()
    Dim vVar_5c As Variant
    If "Y" <> mRsTemp!type_flag Then
        MsgBox "Outside Entry Not Allowed In A/c", 64, "Message"
    Else
        mField_308 = ""
        mField_168 = 1
        Do
            If 1 <= vVar_5c Then
                mField_308 = "'" & Mid(mRsTemp!line_addons, 1, 2) & "',"
            End If
        Loop
    End If
    mField_308 = Left("'" & Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & _
        "',"))
    mField_114 = "select * from addons " & "where format(addons,'00') in (" & Left("'" & _
        Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & "',")) & ") " & _
        "order by disp_sr"
    mField_114 = "select * from addons " & "where addons = -1 " & "order by disp_sr"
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
    If mField_2ac = "SL" Then
        If pArg1 = 121 Then
            If gVar_189328c = -1 Then
                MsgBox "Bar Code System  OFF ", 36, "OFF Barcode"
            Else
                MsgBox "Bar Code System  ON ", 36, "ON Barcode"
            End If
        End If
    End If
    If mField_294 = "INQ." Then
        mField_286 = 65535
    End If
    If 0x1893184 = txt_554 Then
        Me = 0
    End If
    If "CBOITEM" = UCase(ctl_3ac) Then
        mField_7c.MoveFirst
        mField_7c.Find "name = '" & CrystalReport_558.Value & "'"
        mField_4c.MoveFirst
        If mField_2ac = "SL" Then
            mField_4c.Find "acc_code = '" & IIf(0, vVar_44, vVar_50) & "'"
        Else
            mField_4c.Find "acc_code = '" & IIf(0, 0, 0) & "'"
        End If
    End If
    If "CBOADDNAME" = UCase(mField_4c) Then
        mField_90.MoveFirst
        mField_90.Find "name = '" & CrystalReport_544.Value & "'"
        mField_4c.MoveFirst
        If mField_2ac = "SL" Then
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
        CrystalReport_520.Value = vVar_e4
        CrystalReport_520.ReportFileName = "acc_code"
        mField_90.Requery
        CrystalReport_544.Value = vVar_e4
        CrystalReport_544.ReportFileName = "addons"
        mField_8c.Requery
        CrystalReport_528.Value = vVar_e4
        CrystalReport_528.ReportFileName = "TaxCode"
        mField_88.Requery
        CrystalReport_55c.Value = vVar_e4
        CrystalReport_55c.ReportFileName = "Unit"
        mField_7c.Requery
        CrystalReport_558.Value = vVar_e4
        CrystalReport_558.ReportFileName = "Itemcode"
        mField_64.Requery
        CrystalReport_518.Value = vVar_e4
        CrystalReport_518.ReportFileName = "Agentcode"
        mField_e8.Requery
        CrystalReport_51c.Value = vVar_e4
        CrystalReport_51c.ReportFileName = "Transportcode"
        mField_94.Requery
        CrystalReport_53c.Value = vVar_e4
        CrystalReport_53c.ReportFileName = "addons"
    End If
    If "CBOBOOKAC" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            Call Proc_00708900()
        End If
    End If
    If "CBOADDNAME" = UCase(CrystalReport_520.Value) Then
        MsgBox "Do You Want To Add New Addons ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Addons ?", 36, "Selection" <> 6 Then
            mField_90.Requery
            CrystalReport_544.Value = vVar_e4
            CrystalReport_544.ReportFileName = "addons"
        End If
    End If
    If "CBOADDNAME1" = UCase(0) Then
        MsgBox "Do You Want To Add New Other Addons ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Other Addons ?", 36, "Selection" <> 6 Then
            mField_94.Requery
            CrystalReport_53c.Value = vVar_e4
            CrystalReport_53c.ReportFileName = "addons"
        End If
    End If
    If "CBOTAXCODE" = UCase(0) Then
        MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Tax Code ?", 36, "Selection" <> 6 Then
            mField_8c.Requery
            CrystalReport_528.Value = vVar_e4
            CrystalReport_528.ReportFileName = "TaxCode"
        End If
    End If
    If "CBOUNIT" = UCase(0) Then
        MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Unit Code ?", 36, "Selection" <> 6 Then
            mField_88.Requery
            CrystalReport_55c.Value = vVar_e4
            CrystalReport_55c.ReportFileName = "Unit"
        End If
    End If
    If "CBOITEM" = UCase(0) Then
        mField_204 = 65535
        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
            Call Proc_00708900()
            mField_7c.Requery
            CrystalReport_558.Value = vVar_e4
            CrystalReport_558.ReportFileName = "Itemcode"
        End If
    End If
    If "CBOAGENT" = UCase(0) Then
        MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
            mField_64.Requery
            CrystalReport_518.Value = vVar_e4
            CrystalReport_518.ReportFileName = "Agentcode"
        Else
            If "CBOTRANSPORT" = UCase(CrystalReport_518) Then
                MsgBox "Do You Want To Add New Transport Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Transport Master ?", 36, "Selection" <> 6 Then
                    mField_e8.Requery
                    CrystalReport_51c.Value = vVar_e4
                    CrystalReport_51c.ReportFileName = "transportcode"
                Else
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                        If cmd_340 <> 0 Then
                        Else
                            Call Proc_007074d0()
                            mField_204 = 65535
                            Call Proc_007074d0()
                        End If
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                        If Me <> 0 Then
                        Else
                            ctl_364.Text = txt_tran_amt.Text
                            MsgBox "Do You Want To Open " & CrystalReport_564.Value & _
                                "AUTO EDIT ?", 36, "OPEN AUTO ADD ?"
                            MsgBox "First GO TO First Record Of BOOK" & CrystalReport_564.Value & _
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
    Dim sVar_208 As String
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_12c As Variant
    Dim vVar_134 As Variant
    Dim vVar_2c As Variant
    Dim vVar_40 As Variant
    Dim vVar_48 As Variant
    Dim vVar_5c As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = 0x4f557c
    Set rs_3c = New ADODB.Recordset
    Me = "select * from addr "
    Call OpenRecordset("select * from addr ", "select * from addr ")
    Me = ""
    mField_158 = 65535
    If mField_1c8 = 0x4f792c Then
        vVar_40.Text = "Rate"
    End If
    Me = gDefaultTranType
    sVar_208 = mField_200
    If mField_200 = "Sales" Then
        Me = "SL"
        Me = "C"
        Me = "D"
        Me = 0x51214c
    Else
        If mField_200 = "Purchase" Then
            Me = "PU"
            Me = "D"
            Me = "C"
            Me = 0x511af4
        Else
            If mField_200 = "Debit Note" Then
                Me = "CN"
                Me = 0x51214c
                Me = "C"
                Me = "D"
            Else
                If mField_200 = "Credit Note" Then
                    Me = "DN"
                    Me = 0x51214c
                    Me = "D"
                    Me = "C"
                End If
            End If
        End If
    End If
    Call CheckUserFormRights()
    mField_208 = 65535
    mField_20e = 65535
    mField_21c = 65535
    mField_20a = 65535
    mField_212 = 65535
    mField_210 = 65535
    mField_214 = 65535
    mField_216 = 65535
    mField_218 = 65535
    mField_21a = 65535
    mField_164 = 65535
    If mField_2ac = "SL" Then
        txt_414.Text = IIf(0, 0x51f3f4, 0x51f400)
    Else
        txt_414.Text = IIf(0, 0x51f400, 0x51f3f4)
    End If
    If mField_2ac = "PU" Then
        txt_3f8.Text = "BILL Date '"
    End If
    Me = "select * from addons " & "where trim(fieldname) = 'GVAT'"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_114, mField_200 & "  Maintanence                   For [WEAVERS]", mField_200 & _
        "  Maintanence", lbl_3a8
    Me = "select * from addons " & "where trim(name) = 'GVAT'"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_114, vVar_40, vVar_2c, Me
    Me = "select * from control"
    Set rs_3c = New ADODB.Recordset
    mRsCheck.Open mField_114, 0x428cb6, adOpenDynamic, adLockOptimistic
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'PRISELST'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 52
        mRsCheck!Series = 84
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'PRISELST'"
    End If
    If "Y" = vVar_40 Then
        mField_354 = 1
    End If
    If mField_2ac = "SL" Then
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'BARCODE'"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'RATEDEC'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 260
        mRsCheck!Series = 292
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'RATEDEC'"
    End If
    Me = Trim(vVar_40)
    Me = "Bill.rpt"
    mRsCheck.MoveFirst
    mRsCheck.Find "Series = 'BILL'"
    If Not mRsCheck.EOF Then
        Me = Trim(0) & ".rpt"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'PUITVAL'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 488
        mRsCheck!Series = 520
        mRsCheck!no_1 = 552
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'PUITVAL'"
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'TAKADET'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 696
        mRsCheck!Series = 728
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'TAKADET'"
    End If
    If 0x4f2078 = 0 Then
        mField_272 = 65535
    Else
    End If
    If mField_2ac = "PU" Then
        If mField_2ac = "SL" Then
            Me = "SAUDASL"
        Else
            Me = "SAUDAPU"
        End If
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = '" & mField_114 & "'"
        If mRsCheck.EOF Then
            mRsCheck.AddNew
            mRsCheck!prog_name = 864
            mRsCheck!Series = 896
            mRsCheck.Update
            mRsCheck.Requery
            mRsCheck.MoveFirst
            mRsCheck.Find "prog_name = '" & mField_114 & "'"
        End If
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'AD-AC-IN'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 1024
        mRsCheck!Series = 1056
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'AD-AC-IN'"
    End If
    If 0x4f783c = 0 Then
        mField_268 = 65535
    Else
    End If
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'IT-AC-IN'"
    If mRsCheck.EOF Then
        mRsCheck.AddNew
        mRsCheck!prog_name = 1200
        mRsCheck!Series = 1232
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.MoveFirst
        mRsCheck.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = 0 Then
        mField_262 = 65535
    Else
    End If
    Me = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_4c.Open mField_114, 1316, adOpenDynamic, adLockOptimistic
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'CALC-RATE'"
    If Not mRsCheck.EOF Then
        If "Y" = 0 Then
            mField_260 = 65535
        Else
        End If
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'LINE-ADDON'"
    If Not mRsCheck.EOF Then
        If 0 > 0 Then
            Me = "Y"
        Else
            Me = "N"
        End If
    Else
        mRsCheck.AddNew
        mRsCheck!prog_name = 1436
        mRsCheck!Series = 1468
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
        mRsCheck!prog_name = 1644
        mRsCheck!Series = 1676
        mRsCheck.Update
        mRsCheck.Requery
        mRsCheck.Find "prog_name = 'TAXINVNO'"
        Me = Trim("")
    End If
    Me = ""
    mRsCheck.MoveFirst
    mRsCheck.Find "prog_name = 'EXCPLA'"
    If Not mRsCheck.EOF Then
        Me = Format(vVar_48, "000000000")
    End If
    Me = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and id_no < '9000000000' " & _
        "order by bt,tran_type,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_6c.Open mField_114, 1824, adOpenDynamic, adLockOptimistic
    Me = "Select * from infrem " & "where bt = '" & mField_2ac & "' " & "order by bt,tran_type,vchno,remcode"
    Set rs_3c = New ADODB.Recordset
    mField_68.Open mField_114, vVar_134, vVar_12c, adLockOptimistic
    Me = "Select * from eff " & "where bt = '" & mField_2ac & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_74.Open mField_114, 1884, adOpenDynamic, adLockOptimistic
    Me = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_3c = New ADODB.Recordset
    mRsAux.Open mField_114, 1916, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_48.Open mField_114, 1948, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & _
        "order by name"
    Set rs_3c = New ADODB.Recordset
    mField_54.Open mField_114, 1980, adOpenDynamic, adLockOptimistic
    Me = "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & _
        "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & _
        "order by name"
    If mField_2ac = "SL" Then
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
    mSql.Open mField_114, 2012, adOpenDynamic, adLockOptimistic
    CrystalReport_520.Value = vVar_12c
    CrystalReport_520.ReportFileName = "acc_code"
    CrystalReport_520.Value = vVar_12c
    If "CREDIT NOTE" = UCase(gDefaultTranType) Then
        Me = "Select * from accmst " & "where final_grp = 'A000000004' " & "  and grp_flag <> 'Y' " & _
            "order by name"
    Else
        Me = "Select * from accmst " & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & _
            "order by name"
    End If
    Set rs_3c = New ADODB.Recordset
    mField_58.Open mField_114, 8, "", vVar_12c
    If mField_262 = -1 Then
        CrystalReport_510.Value = vVar_12c
        CrystalReport_510.ReportFileName = "Acc_code"
    Else
    End If
    Me = "Select * from trantype " & "where bt = '" & mField_2ac & "' " & "order by bt,name"
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open mField_114, -1, adOpenStatic, 8
    CrystalReport_514.Value = vVar_12c
    CrystalReport_514.ReportFileName = 0x4f783c
    If mRsTemp.RecordCount = 1 Then
        CrystalReport_514.Value = vVar_5c
    End If
    CrystalReport_564.Value = vVar_12c
    CrystalReport_564.ReportFileName = 0x4f783c
    CrystalReport_4fc.Value = vVar_12c
    CrystalReport_4fc.ReportFileName = "tran_type"
    CrystalReport_500.Value = vVar_12c
    CrystalReport_500.ReportFileName = "Acc_code"
    Me = "select * from item " & "where isnull(status) or status = 1 " & "order by name"
    Call OpenRecordsetCon("select * from item " & "where isnull(status) or status = 1 " & _
        "order by name", "select * from item " & "where isnull(status) or status = 1 " & _
        "order by name", gCon)
    CrystalReport_558.Value = vVar_12c
    CrystalReport_558.ReportFileName = "Itemcode"
    CrystalReport_558.Value = vVar_12c
    Me = "select * from agentmst order by name"
    Call OpenRecordsetCon("select * from agentmst order by name", "select * from agentmst order by name", gCon)
    CrystalReport_518.Value = vVar_12c
    CrystalReport_518.ReportFileName = "Agentcode"
    Me = "select * from Transport order by name"
    Call OpenRecordsetCon("select * from Transport order by name", "select * from Transport order by name", gCon)
    CrystalReport_51c.Value = vVar_12c
    CrystalReport_51c.ReportFileName = "Transportcode"
    Me = "select * from Transport order by name"
    Call OpenRecordsetCon("select * from Transport order by name", "select * from Transport order by name", gCon)
    CrystalReport1.Value = vVar_12c
    CrystalReport1.ReportFileName = "Transportcode"
    Me = "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon("select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & _
        "order by doc_no,tran_type", "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & _
        "order by doc_no,tran_type", "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & _
        "order by doc_no,tran_type")
    Me = "select * from unitmst order by Unit"
    Call OpenRecordsetCon("select * from unitmst order by Unit", "select * from unitmst order by Unit", gCon)
    CrystalReport_55c.Value = vVar_12c
    Me = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon("select * from taxcode order by taxcode", "select * from taxcode order by taxcode", gCon)
    CrystalReport_528.Value = vVar_12c
    CrystalReport_528.ReportFileName = "Taxcode"
    CrystalReport_528.Value = vVar_12c
    Me = "update addons " & "set acc_code = '' " & "where len(acc_code) < 8"
    gCon.Execute mField_114
    Me = "update addons " & "set acc_code_sl = '' " & "where len(acc_code_sl) < 8"
    gCon.Execute mField_114
    Me = "select * from AddOns where addons = 99"
    Call OpenRecordsetCon("select * from AddOns where addons = 99", "select * from AddOns where addons = 99", gCon)
    If mField_98.RecordCount <= 0 Then
        mField_98.AddNew
        mField_98!addons = ""
        mField_98!Name = vVar_12c
        mField_98!sys_flag = vVar_12c
        mField_98!disp_sr = vVar_12c
        mField_98!FieldName = vVar_12c
        mField_98.Update
    End If
    Me = "select * from AddOns order by disp_sr"
    Call OpenRecordsetCon("select * from AddOns order by disp_sr", "select * from AddOns order by disp_sr", gCon)
    Me = "select * from AddOns order by name"
    Call OpenRecordsetCon("select * from AddOns order by name", "select * from AddOns order by name", gCon)
    CrystalReport_544.Value = vVar_12c
    CrystalReport_544.ReportFileName = "addons"
    CrystalReport_544.Value = vVar_12c
    CrystalReport_534.Value = vVar_12c
    CrystalReport_534.ReportFileName = "addons"
    CrystalReport_534.Value = vVar_12c
    Me = "select * from AddOns1 order by name"
    Call OpenRecordsetCon("select * from AddOns1 order by name", "select * from AddOns1 order by name", gCon)
    CrystalReport_53c.Value = vVar_12c
    CrystalReport_53c.ReportFileName = "addons"
    CrystalReport_53c.Value = vVar_12c
    Me = "Select * from PTH " & "where bt = '" & mField_2ac & "' " & "order by vchno"
    Set rs_3c = New ADODB.Recordset
    mField_a0.Open mField_114, vVar_134, vVar_12c, "addons"
    Me = "Select * from PTHL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_a4.Open mField_114, "addons", "Name", vVar_12c
    Me = "Select * from PTHL1 " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_bc.Open mField_114, vVar_12c, adOpenDynamic, adLockOptimistic
    Me = "Select * from PTL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno,line_no"
    Set rs_3c = New ADODB.Recordset
    mField_a8.Open mField_114, 2148, adOpenDynamic, adLockOptimistic
    Me = "Select * from PTLL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno,line_no,line"
    Set rs_3c = New ADODB.Recordset
    mField_b0.Open mField_114, 2180, adOpenDynamic, adLockOptimistic
    Me = "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & mField_2ac & "' "
    Call OpenRecordsetCon("select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_2ac & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_2ac & "' ", "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & _
        mField_2ac & "' ")
    If mField_cc.RecordCount <= 0 Then
        ctl_52c.Value = 0
    End If
    If mField_200 = "Purchase" Then
        ctl_52c.Value = 0
    End If
    If mField_6c.RecordCount > 0 Then
        mField_6c.MoveLast
    Else
        Me = "select * from takadet where bt = '~'"
        Call OpenRecordset("select * from takadet where bt = '~'", "select * from takadet where bt = '~'")
    End If
    Me = "INQ."
    Call Proc_00705630()
    cmd_524.Value = vVar_12c
    If mField_6c.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    Me = 0
    mField_158 = 65535
    ctl_4e8.Value = 1500
    ctl_4e8.Value = 3500
    ctl_4e8.Value = "LR NO"
    ctl_4e8.Value = "LR DATE"
    ctl_4e8.Value = "Transport"
    ctl_4e8.Value = "Remark-1"
    ctl_4e8.Value = "Remark-2"
    ctl_4e8.Value = "Remark-3"
    ctl_4e8.Value = "Status"
    If -1 = 0x1893138 Then
        CrystalReport_564.Value = vVar_12c
    End If
    sVar_30 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01472c70()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
End Sub

Private Sub Proc_01473150()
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
    If mField_294 = "INQ." Then
    Else
        If mField_128 = 1 Then
        Else
            mField_128 = 1
            mField_12a = ctl_540
            dtp_470.Value = ctl_540.Value
            CrystalReport_544.Value = vVar_68
            cbo_46c.Text = ctl_540.Value
            cbo_474.Text = ctl_540.Value
            If ctl_540.Value <> 0x502458 Then
                dtp_478.Value = "I - Inclusive"
            Else
                dtp_478.Value = "E - Exclusive"
            End If
            txt_4bc.Text = ctl_540.Value
            If ctl_540.Value <> 0x502458 Then
                dtp_478.Value = "I - Inclusive"
            Else
                dtp_478.Value = "E - Exclusive"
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
    If ctl_540.Value <> 7 Then
        If ctl_540.Value <> 0x502458 Then
            ctl_540.Value = CStr(0)
        End If
        If ctl_540.Value <> " " Then
            ctl_540.Value = CStr(0)
        End If
    End If
    txt_Value.Text = "N"
    mField_168 = 1
    Do
        txt_Value.Text = Format(0, "######0.00")
    Loop
    mField_168 = 1
    Do
        mField_168 = txt_554.Value
        mField_90.MoveFirst
        mField_90.Find "Addons = " & CStr(Val(ctl_540.Value))
        If 0x4f9a8c = Left(ctl_540.Value, 1) Then
            If mField_1c8 = 0x4f792c Then
                ctl_540.Value = Format(Val(ctl_540.Value), "#####0.00")
            Else
                If 0x4f05d0 = txt_554 Then
                    ctl_540.Value = Format(Val(txt_Value.Text), "#####0.00")
                Else
                    If 0x5699c0 = txt_554 Then
                        ctl_540.Value = Format(Val(ctl_540.Value), "#####0.00")
                    Else
                        ctl_540.Value = Format(Val(ctl_540.Value), "#####0.00")
                    End If
                End If
            End If
        Else
            If "-" = Left(ctl_540.Value, 1) Then
                If mField_1c8 = 0x4f792c Then
                    ctl_540.Value = Format(Val(ctl_540.Value), "#####0.00")
                Else
                    If 0x4f05d0 = txt_554 Then
                        ctl_540.Value = Format(Val(txt_Value.Text), "#####0.00")
                    Else
                        ctl_540.Value = Format(Val(ctl_540.Value), "#####0.00")
                    End If
                End If
            End If
        End If
    Loop
    mField_168 = 1
    Do
        If 0x4f8dd4 = Left(txt_554.Value, 1) Then
            txt_554.Value = CStr(Val(ctl_540.Value))
        Else
            txt_554.Value = CStr(0)
        End If
        If 0x4f2078 = txt_554 Then
            txt_554.Value = Format(CStr(0), "#0.00")
        End If
    Loop
    If txt_554.WindowTitle <> 1 Then
        If txt_554.WindowTitle <> 2 Then
            mField_168 = 1
        Else
            If 0x4f2078 = txt_554 Then
                txt_554.Value = (vVar_30 / txt_554.WindowTitle)
            Else
                txt_554.Value = CStr(mField_1d0)
            End If
            If 0x4f8dd4 = Left(txt_554.Value, 1) Then
                txt_554.Value = CStr(mField_1f4)
            Else
                txt_554.Value = CStr(0)
            End If
        End If
    End If
    mField_168 = 1
    Do
        mField_274 = 1
        Do
            If ctl_530.Value <> " " Then
                If "-" = Left(ctl_530.Value, 1) Then
                    txt_554.Value = Format(Val(txt_554.Value), "#0.00")
                Else
                    txt_554.Value = Format(Val(txt_554.Value), "#0.00")
                End If
                If 0x4f2078 = ctl_530 Then
                    txt_554.Value = Format(Val(txt_554.Value), "#0.00")
                End If
            End If
        Loop
    Loop
    txt_Value.Text = "0.00"
    mField_168 = 1
    Do
        txt_Value.Text = Format(0, "######0.00")
        txt_554.Value = Format(Val(txt_554.Value), "######0." & mField_2a4)
    Loop
    sVar_58 = "msfAdj_LeaveCell"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub msfAdj1_Click()
    Dim sVar_44 As String
    Dim vVar_68 As Variant
    If mField_294 = "INQ." Then
    Else
        If mField_128 = 1 Then
        Else
            mField_128 = 1
            mField_130 = ctl_538
            dtp_458.Value = ctl_538.Value
            CrystalReport_53c.Value = vVar_68
            cbo_454.Text = ctl_538.Value
            cbo_45c.Text = ctl_538.Value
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
    If mField_294 = "INQ." Then
    Else
        If mField_12c = 1 Then
        Else
            mField_12c = 1
            mField_132 = ctl_530
            dtp_438.Value = ctl_530.Value
            CrystalReport_534.Value = vVar_68
            cbo_434.Text = ctl_530.Value
            cbo_43c.Text = ctl_530.Value
            txt_44c.Text = ctl_530.Value
            If ctl_530.Value <> 0x502458 Then
                dtp_42c.Value = "I - Inclusive"
            Else
                dtp_42c.Value = "E - Exclusive"
            End If
            mField_90.MoveFirst
            mField_90.Find "name = '" & CrystalReport_534.Value & "'"
            If mField_90.EOF Then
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
    mField_12e = txt_554
    CrystalReport_558.Value = vVar_68
    CrystalReport_55c.Value = vVar_68
    cbo_tran_qty_4a0.Text = txt_554.Value
    cbo_tran_nos.Text = txt_554.Value
    cbo_tran_qty.Text = txt_554.Value
    If "" = Trim(txt_554.Value) Then
        dtp_494.Value = "Qty."
    Else
        dtp_494.Value = txt_554.Value
    End If
    cbo_unit_rate.Text = txt_554.Value
    cbo_line_roundoff.Text = txt_554.Value
    cbo_424.Text = txt_554.Value
    cbo_420.Text = txt_554.Value
    cbo_48c.Text = txt_554.Value
    cbo_484.Text = txt_554.Value
    cbo_41c.Text = txt_554.Value
    Me = txt_554.Value
    cbo_unit_rate.Text = txt_554.Value
    Me = txt_554.Value
    txt_4c0.Text = txt_554.Value
    sVar_44 = "msfLine_DblClick"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_1485eb0(ByRef pArg1 As Variant)
    Dim vVar_1a4 As Variant
    Dim vVar_1ac As Variant
    Dim vVar_60 As Variant
    If pArg1 = 27 Then
        If ctl_52c.Value <> 0 Then
            ctl_52c.WindowTitle = 1
        End If
        Call Proc_0070dd40(ctl_394, 4)
    End If
    MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
    If mField_284 = 1 Then
        MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
    End If
    If 1 = 1 Then
        ctl_4e4.WindowTitle = 0
        Do
            If 1 <= dtp_470 Then
                ctl_4e4.WindowTitle = ctl_4e4.WindowTitle
                Do
                    ctl_4e4.Value = ctl_530.Value
                Loop
                ctl_4e4.Value = CStr(Val(ctl_4e4.Value))
            End If
        Loop
    End If
    ctl_530.WindowTitle = 1
    Do
        ctl_530.WindowTitle = ctl_530.WindowTitle
        Do
            ctl_530.Value = ctl_4e4.Value
        Loop
    Loop
    Do
        If ctl_530.WindowTitle <= vVar_1ac Then
            If "" <> Trim(txt_554.Value) Then
                If mField_35c = "D" Then
                    mField_114 = "update chl " & "set status = 'O' " & "where chno = '" & txt_554.Value & _
                        "' " & "  and line_no = " & CStr(Val(txt_554.Value))
                    gCon.Execute "update chl " & "set status = 'O' " & "where chno = '" & txt_554.Value & _
                        "' " & "  and line_no = " & CStr(Val(txt_554.Value))
                End If
                If mField_35c = 0x4f557c Then
                    mField_114 = "update ptl_po " & "set rec_qty = rec_qty - " & mField_a8!tran_qty & ", " & _
                        "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & _
                        "where bt = '" & mField_360 & "' " & "  and id_no = '" & txt_554.Value & "' " & _
                        "  and itemcode = " & txt_554.Value & " "
                    gCon.Execute "update ptl_po " & "set rec_qty = rec_qty - " & mField_a8!tran_qty & ", " & _
                        "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & _
                        "where bt = '" & mField_360 & "' " & "  and id_no = '" & txt_554.Value & "' " & _
                        "  and itemcode = " & txt_554.Value & " "
                End If
            End If
            Do
                txt_554.Value = txt_554.Value
            Loop
        End If
    Loop
    txt_554.WindowTitle = txt_554.WindowTitle
    CrystalReport_558.Value = vVar_1a4
    CrystalReport_55c.Value = vVar_1a4
    cbo_tran_qty_4a0.Text = ""
    cbo_tran_nos.Text = ""
    cbo_tran_qty.Text = ""
    cbo_unit_rate.Text = ""
    cbo_line_roundoff.Text = ""
    cbo_424.Text = ""
    cbo_420.Text = ""
    cbo_41c.Text = ""
    cbo_48c.Text = ""
    cbo_484.Text = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    Do
        If 1 <= vVar_60 Then
            txt_id_no.Text = Format(Val(ctl_530.Value), "#####0.000")
            txt_tran_nos.Text = Format(0, "#####0.000")
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
End Sub

Private Sub Proc_01489920()
    If mField_162 = 0 Then
        If mField_5c.RecordCount <= 0 Then
        Else
            mField_162 = 1
        End If
    End If
End Sub

Public Sub msfTaka_KeyDown(ByRef pArg1 As Variant)
    Dim sVar_34 As String
    If ctl_504.Value <> 2 Then
        ctl_504.Value = Format(Val(ctl_504.Value), "####0.000")
        ctl_504.Value = CStr(0)
        ctl_504.Value = Format(Val(ctl_504.Value), "###0.000")
        ctl_504.Value = CStr(0)
    End If
    If pArg1 = 13 Then
        If ctl_504.Value <> 2 Then
            If ctl_504.Value <> ctl_504.WindowTitle Then
            Else
                txt_388.Text = CStr(0)
                txt_384.Text = CStr(0)
                txt_380.Text = CStr(0)
                Do
                    txt_388.Text = Format(Val(txt_388.Text), "###0.000")
                    txt_384.Text = Format(Val(txt_384.Text), "###0.000")
                    txt_380.Text = Format(Val(txt_380.Text), "###0.000")
                Loop
                txt_374.Text = Format(Val(txt_384.Text), "###0.000")
                sVar_34 = "msfTaka_KeyDown"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub sstSel_Click()
    Dim sVar_60 As String
    Dim vVar_40 As Variant
    Dim vVar_50 As Variant
    mField_154 = 1
    ctl_54c.WindowTitle = 2
    ctl_54c.Value = "Gross Amount"
    ctl_54c.Value = Format(Val(txt_Value.Text), "#######0.00")
    Do
        ctl_54c.WindowTitle = ctl_540.WindowTitle
        If ctl_540.Value <> "+ Add" Then
            ctl_54c.Value = ctl_540.Value
        Else
            ctl_54c.Value = ctl_540.Value
        End If
        ctl_54c.Value = ctl_540.Value
    Loop
    Do
        If ctl_538.Value <> "- Less" Then
            ctl_54c.WindowTitle = ctl_538.Value
            If ctl_538.Value <> "+ Add" Then
                ctl_54c.Value = ctl_538.Value
            Else
                ctl_54c.Value = ctl_538.Value
            End If
            ctl_54c.Value = ctl_538.Value
        End If
    Loop
    ctl_54c.WindowTitle = 8
    ctl_54c.Value = "Net Amount"
    ctl_54c.Value = Format(vVar_50, "#######0.00")
    ctl_550.WindowTitle = 5
    If 0x4f2078 = ctl_538 Then
        If Format(vVar_50, "#######0.00") <> ctl_538 Then
            ctl_540.WindowTitle = ctl_540.WindowTitle
            ctl_540.Value = 0x5211d8
            Call Proc_00712ac0()
            ctl_540.Value = "- Less"
            Call Proc_00712ac0()
            ctl_540.Value = Format(vVar_50, "#######0.00")
            ctl_540.Value = "+ Add"
            Call Proc_00712ac0()
            ctl_540.Value = Format(vVar_50, "#######0.00")
            ctl_540.Value = "ROUND OFF"
            ctl_540.Value = "N"
            ctl_540.Value = 0x5211d8
            ctl_540.Value = txt_554.Value
            ctl_540.Value = " "
            ctl_540.Value = ""
            Call Proc_00712ac0()
        Else
            Do
                ctl_540.Value = "N"
            Loop
        End If
    Else
    End If
    ctl_550.Value = "Gross Amount"
    ctl_550.Value = Format(Val(txt_Value.Text), "#######0.00")
    ctl_550.Value = "Total Add"
    ctl_550.Value = Format(((0 + Val(ctl_54c.Value)) + ctl_54c.Value), "#######0.00")
    ctl_550.Value = "Total Less"
    ctl_550.Value = Format(vVar_40, "#######0.00")
    ctl_550.Value = "Net Amount"
    ctl_550.Value = Format(vVar_50, "#######0.00")
    txt_tran_amt.Text = Format(vVar_50, "#######0.00")
    sVar_60 = "sstSel_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01493f90()
    If "" = Trim(cbo_46c) Then
        cbo_46c.Text = "0.00"
    Else
    End If
    If IsNumeric(cbo_46c) Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        If mField_1c8 = 0x4f792c Then
            cbo_46c.Text = Format(Val(cbo_46c.Text), "#####0.00")
            cbo_474.Text = CStr(Val(txt_id_no.Text))
        Else
            mField_90.MoveFirst
            mField_90.Find "name = '" & CrystalReport_544.Value & "'"
            cbo_46c.Text = Format(Val(cbo_46c.Text), "#0.00")
        End If
        cbo_474.Text = CStr(Val(cbo_46c.Text))
    End If
End Sub

Public Sub txtAddPerL_Validate()
    Dim sVar_3c As String
    If "" = Trim(cbo_434) Then
        cbo_434.Text = "0.00"
    End If
    If IsNumeric(cbo_434) Then
        MsgBox "Invalid Number", 64, "Message"
    End If
    cbo_434.Text = Format(Val(cbo_434.Text), "#0.00")
    cbo_43c.Text = CStr(Val(txt_444.Text))
    If mField_12c = 1 Then
        txt_444.Text = CStr(Val(cbo_line_roundoff.Text))
        Do
            If 0x4f9a8c = Left(ctl_530.Value, 1) Then
                txt_444.Text = CStr(Val(txt_444.Text))
            Else
                txt_444.Text = CStr(Val(txt_444.Text))
            End If
        Loop
    Else
        txt_444.Text = CStr(Val(cbo_line_roundoff.Text))
        Do
            If ctl_530 <= 0 Then
                If 0x4f9a8c = Left(ctl_530.Value, 1) Then
                    txt_444.Text = CStr(Val(txt_444.Text))
                Else
                    txt_444.Text = CStr(Val(txt_444.Text))
                End If
            End If
        Loop
    End If
    cbo_43c.Text = CStr(Val(txt_444.Text))
    If 0x511104 = cbo_434 Then
        cbo_43c.Text = CStr(Val(ctl_530.Value))
    Else
        cbo_43c.Text = CStr(Val(txt_444.Text))
    End If
    sVar_3c = "txtAddPerL_Validate"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtAddal1_Lostfocus()
    Dim sVar_34 As String
    Dim vVar_f8 As Variant
    If mField_128 = 1 Then
        ctl_538.Value = dtp_458.Value
        ctl_538.Value = CrystalReport_53c.Value
        ctl_538.Value = cbo_454.Text
        ctl_538.Value = cbo_45c.Text
        ctl_538.Value = CrystalReport_53c.Value
        Do
            Do
                ctl_538.Value = ctl_538.Value
            Loop
        Loop
        ctl_538.WindowTitle = 8
    Else
        ctl_538.WindowTitle = cbo_45c
        ctl_538.Value = Format(0, "JV")
        ctl_538.Value = dtp_458.Value
        ctl_538.Value = CrystalReport_53c.Value
        ctl_538.Value = cbo_454.Text
        ctl_538.Value = cbo_45c.Text
        ctl_538.Value = CrystalReport_53c.Value
    End If
    CrystalReport_53c.Value = vVar_f8
    cbo_454.Text = ""
    cbo_45c.Text = ""
    txt_Name.Text = "0.00"
    Do
        If "-" = Left(Trim(ctl_538.Value), 1) Then
            If 0x4f9a8c = Left(Trim(ctl_538.Value), 1) Then
                txt_Name.Text = CStr(Val(cbo_45c.Text))
            Else
                txt_Name.Text = CStr(Val(ctl_538.Value))
            End If
        End If
    Loop
    txt_Name.Text = Format(Val(txt_Name.Text), "#####0.00")
    sVar_34 = "txtAddal1_Lostfocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0149bde0()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_uid_3d4)) Then
        If mField_294 = "Edit" Then
            mField_6c.Find "id_no = '" & cbo_uid_3d4.Text & "'"
            If mField_6c.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_294 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Public Sub txtNos_LostFocus()
    Dim sVar_34 As String
    Dim vVar_6c As Variant
    Dim vVar_7c As Variant
    txt_378.Text = CStr(mField_198)
    txt_37c.Text = CStr(txt_554.WindowTitle)
    ctl_504.Value = 0x543560
    ctl_504.Value = "Meters"
    ctl_504.Value = "Weigki Kgs"
    ctl_504.Value = "Wgt. Veri."
    ctl_504.Value = "Item-Line"
    ctl_504.Value = "Weight/Mtr"
    ctl_504.Value = 800
    ctl_504.Value = 1200
    ctl_504.Value = 0
    ctl_504.Value = 1200
    ctl_504.WindowTitle = 0
    Do
        If ctl_504 <= ctl_504 Then
            ctl_504.Value = Format(vVar_7c, "JV")
            ctl_504.Value = CStr(0)
            ctl_504.Value = txt_37c.Text
        End If
    Loop
    Me = "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & "  and id_no = '" & _
        cbo_uid_3d4.Text & "'  and line_no = " & CStr(Val(txt_37c.Text)) & " " & "order by line"
    Call OpenRecordsetCon("select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "'  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "'  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "'  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line")
    Do
        If Not mField_e0.EOF Then
            If mField_e0 <> ctl_504.WindowTitle Then
                ctl_504.Value = Format(cbo_uid_3d4, "####0.00")
                ctl_504.Value = Format(0, "####0.000")
                ctl_504.Value = Format(Val(ctl_504.Value), "####0.000")
                If 0 > 0 Then
                    ctl_504.Value = Format((0 / vVar_6c), "###0.000")
                End If
            End If
            mField_e0.MoveNext
        End If
    Loop
    txt_37c.Text = CStr(txt_554.Value)
    Me = "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & "  and id_no = '" & _
        cbo_uid_3d4.Text & "' " & "  and line_no = " & CStr(Val(txt_37c.Text)) & " " & "order by line"
    Call OpenRecordsetCon("select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "' " & "  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "' " & "  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line", "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and id_no = '" & cbo_uid_3d4.Text & "' " & "  and line_no = " & CStr(Val(txt_37c.Text)) & " " & _
        "order by line")
    ctl_504.Value = 0x543560
    ctl_504.Value = "Meters"
    ctl_504.Value = "Weigki Kgs"
    ctl_504.Value = "Wgt. Veri."
    ctl_504.Value = "Item-Line"
    ctl_504.Value = "Weight/Mtr"
    ctl_504.Value = 800
    ctl_504.Value = 1200
    ctl_504.Value = 0
    ctl_504.Value = 1200
    ctl_504.WindowTitle = 0
    Do
        If Not mField_e0.EOF Then
            If mField_e0 <= mField_e0.RecordCount Then
                ctl_504.Value = Format(mField_e0, "JV")
                ctl_504.Value = Format(cbo_uid_3d4, "####0.00")
                ctl_504.Value = Format(0, "####0.000")
                ctl_504.Value = Format(Val(ctl_504.Value), "####0.000")
                ctl_504.Value = txt_37c.Text
                If 0 > 0 Then
                    ctl_504.Value = Format((0 / vVar_6c), "###0.000")
                End If
            End If
            mField_e0.MoveNext
        End If
    Loop
    sVar_34 = "txtNos_LostFocus"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub txtOthAmt_LostFocus()
    Dim sVar_34 As String
    If "" = Trim(cbo_424) Then
        cbo_424.Text = "0.00"
    End If
    cbo_tran_qty_4a0.Text = Format(Val(cbo_tran_qty_4a0.Text), "#####0.000")
    cbo_tran_nos.Text = Format(Val(cbo_tran_nos.Text), "#####0.000")
    If 0x4f8dd4 = Left(dtp_494.Value, 1) Then
        cbo_line_roundoff.Text = Format(Left(dtp_494.Value, 1), "######0.00")
        If txt_554.WindowTitle = 1000 Then
            If txt_554.WindowTitle = 1000 Then
                cbo_line_roundoff.Text = Format(txt_554.WindowTitle, "######0.00")
                If txt_554.WindowTitle = 1000 Then
                    If txt_554.WindowTitle = 1000 Then
                        cbo_line_roundoff.Text = Format(Val(cbo_line_roundoff.Text), "######0.00")
                        If mField_174 = "Y" Then
                            txt_444.Text = cbo_line_roundoff.Text
                            txt_448.Text = CStr(Me)
                            txt_448.Text = CStr(txt_554.WindowTitle)
                            Do
                                ctl_530.Value = 350
                                ctl_530.Value = 0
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

Private Sub Proc_014a50a0()
    Dim vVar_94 As Variant
    If "" = Trim(cbo_424) Then
        cbo_424.Text = "0.00"
    Else
    End If
    cbo_tran_qty_4a0.Text = Format(Val(cbo_tran_qty_4a0.Text), "#####0.000")
    cbo_tran_nos.Text = Format(Val(cbo_tran_nos.Text), "#####0.000")
    If 0x4f8dd4 = Left(dtp_494.Value, 1) Then
        If 0x4f2078 = mRsTemp!line_roundoff Then
            cbo_line_roundoff.Text = Format(Left(dtp_494.Value, 1), "######0.00")
        Else
            cbo_line_roundoff.Text = Format(Val(cbo_tran_qty_4a0.Text), "######0.00")
        End If
    Else
        If 0x4f2078 = txt_554!line_roundoff Then
            cbo_line_roundoff.Text = Format(txt_554.WindowTitle, "######0.00")
        Else
            cbo_line_roundoff.Text = Format(Val(cbo_tran_nos.Text), "######0.00")
        End If
    End If
    cbo_line_roundoff.Text = Format(Val(cbo_424.Text), "######0.00")
    txt_444.Text = cbo_line_roundoff.Text
    If 1 = mField_118 Then
        txt_448.Text = CStr(vVar_94)
    Else
        txt_448.Text = CStr(txt_554.WindowTitle)
    End If
    If Not (mField_9c.RecordCount) Then
        mField_9c.MoveFirst
        Do
            Do
                ctl_530.WindowTitle = 0
                ctl_530.Value = Format(mField_156, "JV")
                ctl_530.Value = "+ Add"
                ctl_530.Value = mField_9c!Name
                If mField_9c!Name = 8 Then
                    ctl_530.Value = mField_9c!Name
                    mField_348 = 65535
                Else
                    ctl_530.Value = "N"
                End If
                ctl_530.Value = "N"
                ctl_530.Value = mField_9c!Name
                ctl_530.Value = 0
                ctl_530.Value = "N"
                If mField_2ac = "SL" Then
                    If "" = Trim("") Then
                        Do
                            ctl_530.Value = " "
                        Loop
                        ctl_530.Value = 0
                    End If
                End If
                ctl_530.Value = 0
            Loop
        Loop
        Do
            If 1 <= ctl_530 Then
                If ctl_530.Value <> txt_448.Text Then
                    ctl_530.Value = 350
                Else
                    ctl_530.Value = 0
                End If
            End If
        Loop
    End If
End Sub

Private Sub Proc_014a93b0()
    If "" = Trim(cbo_tran_qty_4a0) Then
        cbo_tran_qty_4a0.Text = "0.00"
    End If
    If cbo_tran_qty_4a0 <> 0 Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        cbo_tran_qty_4a0.Text = Format(Val(cbo_tran_qty_4a0.Text), "#####0.000")
        If 1 <> mField_118 Then
            cbo_48c.Text = Format(Val(cbo_tran_qty_4a0.Text), "#####0.000")
        End If
        If 0x529424 = UCase(mField_294) Then
            If gDefaultTranType = "Purchase" Then
                If gVar_189328c = 0 Then
                    MsgBox "Stoc Less Then Sales...Want To Sale IT ?", 36, "STOCK LESS THEN SALES"
                    If MsgBox "Stoc Less Then Sales...Want To Sale IT ?", 36, "STOCK LESS THEN SALES" <> 7 Then
                    Else
                        If gDefaultTranType = "Purchase" Then
                            MsgBox "MAX. LEVEL REACH", 64, "Message"
                        End If
                        If gDefaultTranType = "Sales" Then
                            MsgBox "MIN. LEVEL REACH", 64, "Message"
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Public Sub txtRate_Validate()
    Dim sVar_30 As String
    If "" = Trim(cbo_unit_rate) Then
        cbo_unit_rate.Text = "0.00"
    End If
    If IsNumeric(cbo_unit_rate) Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        If txt_554.WindowTitle <> 1000 Then
            If mField_1cc <> 1 Then
                MsgBox "Rate With Exclusive Excise ? " & txt_554.WindowTitle & "Yes  -  For Exclusive " & _
                    " No  -  For Inclusive", 36, "Rate Type"
                If MsgBox "Rate With Exclusive Excise ? " & txt_554.WindowTitle & "Yes  -  For Exclusive " & " No  -  For Inclusive", 36, "Rate Type" <> 7 Then
                    cbo_unit_rate.Text = "Rate With Exclusive Excise ? " & txt_554.WindowTitle
                    mField_1cc = 1
                End If
            Else
                cbo_unit_rate.Text = "Rate With Exclusive Excise ? " & txt_554.WindowTitle
                mField_1cc = 1
            End If
        Else
            If 1 <> 1 Then
            Else
                cbo_unit_rate.Text = "Rate With Exclusive Excise ? " & txt_554.WindowTitle
                mField_1cc = 1
            End If
        End If
        If mField_1c8 = 0x4f792c Then
            If 1 = 1 Then
                cbo_unit_rate.Text = CStr(mField_1d0)
            End If
            cbo_unit_rate.Text = Format(Val(cbo_unit_rate.Text), "######0." & mField_2a4)
        Else
            cbo_unit_rate.Text = Format(Val(cbo_unit_rate.Text), "######0." & mField_2a4)
        End If
        sVar_30 = "txtRate_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub PrintReport_14ac010()
    Dim rs_38 As ADODB.Recordset
    If Len(cbo_refno.Text) <> 9 Then
        cbo_refno.Text = Trim(cbo_refno)
        cbo_refno.Text = cbo_refno & Trim(cbo_refno)
    End If
    If mField_200 <> "Purchase" Then
        mField_114 = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and refno = '" & _
            cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
    Else
        mField_114 = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and refno = '" & _
            cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' and  acc_Code = '" & _
            CrystalReport_520.ReportFileName & "'"
    End If
    If "" <> Trim(cbo_refno.Text) Then
        Set rs_38 = New ADODB.Recordset
        MsgBox "Bill No. Already exist...", 0
    End If
End Sub

Public Sub txtValue_LostFocus()
    Dim sSqlQuery As String
    Dim sVar_54 As String
    Dim vVar_140 As Variant
    Dim vVar_180 As Variant
    Dim vVar_9c As Variant
    Dim vVar_ac As Variant
    If "" = Trim(cbo_line_roundoff) Then
        cbo_line_roundoff.Text = "N"
    End If
    cbo_41c.AddItem cmd_418
    Me = 0
    txt_554.Value = CrystalReport_558.Value
    txt_554.Value = CrystalReport_55c.Value
    txt_554.Value = cbo_tran_qty_4a0.Text
    txt_554.Value = cbo_tran_nos.Text
    txt_554.Value = cbo_tran_qty.Text
    txt_554.Value = dtp_494.Value
    txt_554.Value = cbo_unit_rate.Text
    txt_554.Value = cbo_line_roundoff.Text
    txt_554.Value = CrystalReport_558.Value
    txt_554.Value = txt_4c0.Text
    txt_554.Value = cbo_424.Text
    txt_554.Value = cbo_420.Text
    txt_554.Value = cbo_48c.Text
    txt_554.Value = cbo_484.Text
    txt_554.Value = cbo_41c.Text
    txt_554.Value = Me
    If "N" = vVar_9c Then
        txt_554.Value = cbo_unit_rate.Text
    Else
        txt_554.Value = CStr(mField_310)
    End If
    txt_554.Value = Me
    txt_554.Value = CStr(txt_554)
    txt_554.Value = Me
    If mField_284 = 1 Then
        MsgBox "Do You Want To Delete This LINE ?", 36, "Delete LINE ?"
    End If
    If 1 = 1 Then
        Do
            If "" <> Trim(txt_554.Value) Then
                If mField_35c = "D" Then
                    Me = CStr(Val(txt_554.Value))
                    gCon.Execute mField_114
                End If
                If mField_35c = 0x4f557c Then
                    Me = txt_554.Value & " "
                    gCon.Execute mField_114
                End If
            End If
            Do
                txt_554.Value = txt_554.Value
            Loop
        Loop
        Me = (0 - 1)
        txt_554.WindowTitle = ((0 - 1) + 1)
    End If
    CrystalReport_558.Value = vVar_140
    CrystalReport_55c.Value = vVar_140
    cbo_tran_qty_4a0.Text = ""
    cbo_tran_nos.Text = ""
    cbo_tran_qty.Text = ""
    cbo_unit_rate.Text = ""
    cbo_line_roundoff.Text = ""
    cbo_424.Text = ""
    cbo_420.Text = ""
    cbo_41c.Text = ""
    cbo_48c.Text = ""
    cbo_484.Text = ""
    Me = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    mField_168 = 1
    Do
        txt_id_no.Text = Format(Val(txt_554.Value), "#####0.000")
        txt_tran_nos.Text = Format(Val(cbo_line_roundoff.Text), "#####0.000")
        txt_Value.Text = Format(0, "######0.00")
    Loop
    Me = ((0 - 1) + 1)
    txt_554.WindowTitle = (((0 - 1) + 1) + 1)
    txt_554.Value = CrystalReport_558.Value
    txt_554.Value = CrystalReport_55c.Value
    txt_554.Value = cbo_tran_qty_4a0.Text
    txt_554.Value = cbo_tran_nos.Text
    txt_554.Value = cbo_tran_qty.Text
    txt_554.Value = dtp_494.Value
    txt_554.Value = cbo_unit_rate.Text
    txt_554.Value = cbo_line_roundoff.Text
    txt_554.Value = CrystalReport_558.Value
    txt_554.Value = txt_4c0.Text
    txt_554.Value = cbo_424.Text
    txt_554.Value = cbo_420.Text
    txt_554.Value = cbo_48c.Text
    txt_554.Value = cbo_484.Text
    txt_554.Value = cbo_41c.Text
    txt_554.Value = ((0 - 1) + 1)
    If "N" = txt_Value Then
        txt_554.Value = cbo_unit_rate.Text
    Else
        txt_554.Value = CStr(mField_310)
    End If
    txt_554.Value = ((0 - 1) + 1)
    txt_554.Value = CStr(txt_554)
    txt_554.Value = ((0 - 1) + 1)
    CrystalReport_558.Value = vVar_140
    CrystalReport_55c.Value = vVar_140
    cbo_tran_qty_4a0.Text = ""
    cbo_tran_nos.Text = ""
    cbo_tran_qty.Text = ""
    cbo_unit_rate.Text = ""
    cbo_line_roundoff.Text = ""
    cbo_424.Text = ""
    cbo_420.Text = ""
    cbo_41c.Text = ""
    cbo_48c.Text = ""
    cbo_484.Text = ""
    Me = ""
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.00"
    txt_Value.Text = "0.00"
    mField_168 = 1
    Do
        mField_168 = CrystalReport_55c
        If CrystalReport_55c <= CrystalReport_55c Then
            txt_id_no.Text = Format(Val(cbo_line_roundoff.Text), "#####0.000")
            txt_tran_nos.Text = Format(0, "#####0.000")
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    Me = txt_4c0.Text
    txt_4c0.Text = ""
    If txt_554.WindowTitle <> 2 Then
        If mField_2ac = "SL" Then
            Me = txt_Value
        Else
            Me = txt_Value
        End If
        If mField_33c = "" Then
            Me = " "
        End If
    End If
    Me = "select * from pthl " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & txt_Value & _
        "' " & "  and vchno = '" & cbo_uid.Text & "' " & "order by line"
    Call OpenRecordsetCon("select * from pthl " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & _
        txt_Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "order by line", "select * from pthl " & _
        "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & _
        cbo_uid.Text & "' " & "order by line", "select * from pthl " & "where bt = '" & mField_2ac & "' " & _
        "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & _
        "order by line")
    ctl_540.WindowTitle = 1
    Me = 0
    If mField_98.RecordCount > 0 Then
        mField_98.MoveFirst
    End If
    Me = (0 + 1)
    ctl_540.WindowTitle = ((0 + 1) + 1)
    ctl_540.Value = Format((0 + 1), "JV")
    ctl_540.Value = IIf(0x4f9a8c = txt_Value, "+ Add", "- Less")
    ctl_540.Value = txt_Value
    ctl_540.Value = CStr(0)
    If mField_1c8 = 0x4f792c Then
        ctl_540.Value = "N"
    Else
        If gAddon2 = txt_Value Then
            ctl_540.Value = CStr(mField_178)
        End If
        If gAddon3 = txt_Value Then
            ctl_540.Value = CStr(mField_188)
        End If
        If gAddon1 = txt_Value Then
            ctl_540.Value = CStr(mField_180)
        End If
    End If
    ctl_540.Value = "0.00"
    If txt_Value = vVar_180 Then
        ctl_540.Value = CStr(mField_340)
    End If
    ctl_540.Value = (0 + 1)
    If mField_b8.RecordCount > 0 Then
        mField_b8.MoveFirst
        mField_b8.Find "addons = " & txt_Value
        If Not mField_b8.EOF Then
            If mField_1c8 = 0x4f792c Then
                ctl_540.Value = Format(txt_Value, "#####0.000")
                ctl_540.Value = Format((0 * Val(txt_id_no.Text)), "#####0.00")
            Else
                ctl_540.Value = Format(0, "##0.00")
                ctl_540.Value = Format(((0 * Val(txt_Value.Text)) / 100), "#####0.00")
            End If
        End If
    End If
    If gAddon1 = vVar_ac Then
        If 0x4f9a8c = 0 Then
            If mField_1c8 = 0x4f792c Then
                ctl_540.Value = 0
            Else
                ctl_540.Value = 0
            End If
        Else
            If "-" = 0 Then
                If mField_1c8 = 0x4f792c Then
                    ctl_540.Value = 0
                Else
                    ctl_540.Value = 0
                End If
            End If
        End If
    Else
        If 0x4f9a8c = 0 Then
            ctl_540.Value = 0
        Else
            If "-" = 0 Then
                ctl_540.Value = 0
            End If
        End If
    End If
    ctl_540.Value = 0
    If mField_2ac = "SL" Then
        If mField_200 = "Sales" Then
            ctl_540.Value = ""
        Else
            ctl_540.Value = ""
        End If
    Else
        If "03'" = 0 Then
            ctl_540.Value = ""
        Else
            ctl_540.Value = ""
        End If
    End If
    If "" = Trim(ctl_540.Value) Then
        ctl_540.Value = txt_554.Value
    End If
    mField_98.MoveNext
    sVar_54 = "txtValue_LostFocus"
    sSqlQuery = "where chno = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_014bf370()
    cbo_line_roundoff.Text = CStr(Val(Trim(cbo_line_roundoff.Text)))
    If IsNumeric(cbo_line_roundoff) Then
    Else
        If mField_260 <> 0 Then
            If 0x4f8dd4 = Left(dtp_494.Value, 1) Then
                cbo_unit_rate.Text = CStr(Val(cbo_line_roundoff.Text))
            Else
                cbo_unit_rate.Text = CStr(Val(cbo_line_roundoff.Text))
            End If
            cbo_41c.Text = cbo_unit_rate.Text
        End If
        If "N" = mField_7c!item_type Then
            cbo_unit_rate.Text = cbo_line_roundoff.Text
        End If
    End If
End Sub

Private Sub AddRecord_14bfdc0()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_uid.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_uid.Text = Trim(cbo_uid) & mField_280
        cbo_uid.Text = cbo_uid & Trim(cbo_uid)
    End If
    mField_114 = "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "  and ser_val = '" & Format(ctl_3dc.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3dc.Text, "yyyymm") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_3dc.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_114 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3dc.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_3dc.Text, "yymmdd") & "'", mRs)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_3dc.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_14c1c50()
    Dim rs_38 As ADODB.Recordset
    If Not ("" = Trim(cbo_uid)) Then
        cbo_uid.Text = UCase(cbo_uid)
        If cbo_uid <> 0 Then
            MsgBox "First Two Charecter [O-] Reserved For Op. Bills", 64, "Message"
        Else
            cbo_refno.Text = cbo_uid.Text
            If mField_294 = 0x4f52a8 Then
                cbo_uid.Text = Trim(cbo_uid)
                If cbo_uid <> 0 Then
                    cbo_uid.Text = Trim(cbo_uid)
                    cbo_uid.Text = cbo_uid & Trim(cbo_uid)
                End If
                mField_114 = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & _
                    cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
                    "order by bt,tran_type,vchno"
                Set rs_38 = New ADODB.Recordset
                rs_38.Open "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & _
                    cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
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
    mField_206 = 65535
    Me = ""
    txt_tran_amt.Text = "0.00"
    txt_id_no.Text = "0.000"
    txt_tran_nos.Text = "0.000"
    txt_Value.Text = "0.00"
    txt_Name.Text = "0.00"
    txt_4b0.Text = ""
    ctl_4f0.WindowTitle = 0
    ctl_508.WindowTitle = 0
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
            CrystalReport_520.Value = vVar_a4
            CrystalReport_520.ReportFileName = "acc_code"
            CrystalReport_520.Value = vVar_a4
        Else
            If mField_7c.RecordCount <= 0 Then
                MsgBox "No Item Data Define" & "First Define Item Data", 64, "Message"
                MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                    mField_7c.Requery
                    CrystalReport_558.Value = vVar_a4
                    CrystalReport_558.ReportFileName = "Itemcode"
                Else
                    If mField_8c.RecordCount <= 0 Then
                        MsgBox "No Tax Code Data Define" & "First Define Tax Code", 64, "Message"
                    Else
                        sVar_24 = "00011000001"
                        Call Proc_00706fc0()
                        Me = CrystalReport_520.Value
                        CrystalReport_520.Value = vVar_a4
                        mField_170 = 1
                        txt_tran_amt.Text = "0.00"
                        ctl_52c.WindowTitle = 0
                        Me = 0x4f52a8
                        Call Proc_00705630()
                        cmd_524.Value = vVar_a4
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

Private Sub Proc_014c4d00()
    Dim sVar_14 As String
    Dim vVar_20 As Variant
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_294 = "INQ."
    Call Proc_00705630()
    cmd_524.Value = vVar_20
    ctl_52c.WindowTitle = 0
    mField_158 = 65535
    Call Proc_0070dd40(ctl_394, 0)
    ctl_52c.WindowTitle = 0
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_4c As Variant
    Dim vVar_54 As Variant
    Dim vVar_68 As Variant
    Dim vVar_78 As Variant
    Dim vVar_84 As Variant
    Dim vVar_c8 As Variant
    If "" = Trim(cbo_uid) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    End If
    If "SA" <> Trim(vVar_84) Then
        If "" <> Trim(vVar_4c) Then
            MsgBox "GST Already taken On " & Format(vVar_4c, "dd/mm/yyyy"), 0
        End If
    End If
    Me = "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & _
        cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "
    Call OpenRecordsetCon("select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ", "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
        "  and adj_amt > 0 ")
    If mField_c8.RecordCount > 0 Then
        Me = "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & _
            cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"
        Call OpenRecordsetCon("select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & _
            "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & _
            "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate", "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & _
            "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & _
            "order by our_vchdate")
        Me = ""
        Do
            If Not mField_e4.EOF Then
                Me = cbo_uid & "'"
                mField_e4.MoveNext
            End If
        Loop
    End If
    mField_240 = 65535
    Me = CrystalReport_520.Value
    MsgBox "Bill - Bill Adj. Data Found", 64, "Message"
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Me = "Edit"
    Call Proc_00705630()
    cmd_524.Value = vVar_c8
    CrystalReport_514.Value = vVar_c8
    If mField_262 = -1 Then
        mField_58.MoveFirst
        mField_58.Find "acc_code = '" & mField_264 & "'"
        If Not mField_58.EOF Then
            CrystalReport_510.Value = vVar_68
            CrystalReport_510.Value = vVar_78
        Else
            mField_58.MoveFirst
            mField_58.Find "acc_code = '" & mField_264 & "'"
            If Not mField_58.EOF Then
                CrystalReport_510.Value = vVar_68
                CrystalReport_510.Value = vVar_78
            End If
        End If
    Else
    End If
    Me = 0
    sVar_30 = "Edit_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_014c7fe0()
    Dim vVar_1c As Variant
    CrystalReport_500.Value = vVar_1c
    CrystalReport_4fc.Value = vVar_1c
    mField_294 = "INQ."
    mField_6c.MoveFirst
End Sub

Private Sub SaveRecord_14c8250()
    Dim sSqlQuery As String
    Dim sVar_1f4 As String
    Dim vVar_dc As Variant
    mField_114 = "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & _
        "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 "
    Call OpenRecordsetCon(mField_c8, "select * from billhist " & "where bt = '" & CrystalReport_514.Value & _
        "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & _
        "  and adj_amt > 0 ", mRs)
    If Not (mField_c8.RecordCount) Then
        mField_114 = "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & _
            "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
        Call OpenRecordsetCon(mField_e4, "select * from payhist " & "where bt2 = '" & _
            CrystalReport_514.Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & _
            mRsTemp!tran_type & "' ", mRs)
        mField_114 = ""
        Do
            If Not mField_e4.EOF Then
                mField_114 = mField_e4!our_vchno & "'"
                mField_e4.MoveNext
            End If
        Loop
    End If
    MsgBox "Please First Delete Data " & mField_e4!our_vchno & "From Bill To Bill Adjustment" & _
        "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & _
        cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "For Vch No  :  " & cbo_uid.Text & _
        vVar_dc & "Receipt No : " & mField_e4!our_vchno & "'", 64, "Bill 2 Bill Entry Found"
    MsgBox "Do You Want To Delete Current Record " & mField_e4!our_vchno & "Please First Delete Data " & _
        mField_e4!our_vchno & "From Bill To Bill Adjustment" & "Voucher No. :  " & _
        mField_6c!VchNo, 36, "Confirmation"
    mRsCheck.Find "prog_name = 'TAXINVNO'"
    If Not mRsCheck.EOF Then
        If mRsCheck!no_1 = Val(cbo_tax_inv_no.Text) Then
            mRsCheck!no_1 = (mRsCheck!no_1 - 1)
            mRsCheck.Update
        End If
    End If
    sVar_1f4 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        If "00000" = Val(cbo_tax_inv_no.Text) Then
            If gVar_18931dc = 0x4f0e7c Then
                Call OpenRecordsetCon(mField_44, "", mRs)
                If Not (mField_c8.RecordCount) Then
                    If mField_290 & Format(mField_288, "00000") = Val(Right(cbo_uid, 4)) Then
                        If gVar_18931dc = "C" Then
                            Call OpenRecordsetCon(mField_44, "", mRs)
                        End If
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "select * from trantypeser "
End Sub

Private Sub Proc_014caa50()
    mField_294 = "INQ."
    mField_6c.MoveLast
    mField_294 = "INQ."
End Sub

Private Sub SaveRecord_14cac00()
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
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_uid) Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_uid.AddItem vVar_98
        Do
            Do
                If mField_240 <> 0 Then
                    If 15 <> CrystalReport_520.Value Then
                        MsgBox "Party Can Not Change If Bill Adjusted", 64, mField_244
                    End If
                    MsgBox "Bill already Adjusted For Rs. " & Format(mField_250, "######0.00") & _
                        "Bill Value Less Then Adjusted Value Not Allowe", 80, "Bill Less Then Adjusted Value"
                End If
                If Len(cbo_uid.Text) <> 8 Then
                    If Len(cbo_uid.Text) <> 8 Then
                        MsgBox "Voucher No. Not Valid", 64, "Message"
                        cbo_uid.AddItem vVar_98
                    End If
                End If
                If "" = Trim(CrystalReport_514.Value) Then
                    MsgBox CrystalReport_514.Value, 64, CrystalReport_514.Value
                    Do
                        Do
                            If "" = Trim(CrystalReport_528.Value) Then
                                MsgBox CrystalReport_528.Value, 64, CrystalReport_528.Value
                            End If
                        Loop
                        If "" = Trim(CrystalReport_520.Value) Then
                            MsgBox CrystalReport_520.Value, 64, CrystalReport_520.Value
                        End If
                    Loop
                End If
                MsgBox "All Item Not Connect With Same A/c ..Please Check Item", 64, "Message"
                If vVar_98.Value <> "Cash" Then
                    mField_54.MoveFirst
                    mField_54.Find 15 & CrystalReport_520.Value & "'"
                Else
                    mSql.MoveFirst
                    mSql.Find 15 & CrystalReport_520.Value & "'"
                End If
                CrystalReport_520.Value = vVar_c0
                sVar_34 = mField_294
                If mField_2ac = "SL" Then
                    If "" <> Trim(cbo_tax_inv_no.Text) Then
                        mField_114 = "Select * from pth " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & _
                            "  and bt = '" & mField_2ac & "' " & "  and NOT (vchno = '" & vVar_9c.Text & _
                            "' " & "  and tran_type = '" & mRsTemp!tran_type & " "
                        Set mField_70 = New ADODB.Recordset
                        mField_70.Open "Select * from pth " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & _
                            "  and bt = '" & mField_2ac & "' " & "  and NOT (vchno = '" & vVar_9c.Text & _
                            "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                            " ", mRs, adOpenDynamic, adLockOptimistic
                        If Not (mField_70.RecordCount) Then
                            MsgBox "TAX Invoice No Already Exist" & mRsTemp!tran_type & _
                                "Please Submit Another TAX INVOICE No ", 64, "Duplicate TAX INVOICE"
                        Else
                            If ctl_52c.Value <> 0 Then
                                mField_114 = CrystalReport_520
                                Set mField_70 = New ADODB.Recordset
                                mField_70.Open CrystalReport_520, mRs, adOpenDynamic, adLockOptimistic
                                If Not (mField_70.RecordCount) Then
                                    MsgBox "Excise PLA Voucher No Already Exist" & "Select * from pth " & _
                                        "where TAX_INV_NO = '" & vVar_98.Text & "' " & "  and bt = '" & _
                                        mField_2ac & "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & _
                                        cbo_uid & 13 & "Please Submit Another Voucher No ", 64, "Message"
                                End If
                            End If
                        End If
                    End If
                End If
            Loop
        Loop
    End If
    mField_114 = 0x80020004
    Set mField_70 = New ADODB.Recordset
    mField_70.Open "", mRs, adOpenDynamic, adLockOptimistic
    If Not (mField_70.RecordCount) Then
        MsgBox "Voucher No Already Exist" & mRsTemp!tran_type & "Please Submit Another Voucher No ", 64, "Message"
    End If
    If txt_554.Value <> 1 Then
        MsgBox "Please Enter Item Detail", 64, "Message"
    End If
    mRs.BeginTrans
    gCon.BeginTrans
    mField_114 = vVar_1cc
    mRsCheck.Requery
    mRsCheck.MoveFirst
    mRsCheck.Find "Prog_name = '" & vVar_1cc & "'"
    mRsCheck!no_1 = Val(cbo_uid_3d4.Text)
    If cbo_tax_inv_no <> 0 Then
        If mField_2ac = "SL" Then
            If "" > Val(Right(mRsTemp!tran_type, 5)) Then
                mRsCheck!no_1 = Val(Right(mRsCheck, 5))
            End If
        End If
    End If
    mField_114 = "tran_type = '" & mRsCheck & "'"
    mRsTemp.Requery
    mRsTemp.Find "tran_type = '" & mRsCheck & "'"
    If gVar_18931dc = "Y" Then
        If mRsTemp!no_1 > Val(cbo_uid.Text) Then
            mRsTemp!no_1 = Val(cbo_uid.Text)
        End If
    Else
        If mField_44!no_1 > Val(Mid(mRsTemp!no_1, 7, 4)) Then
            mField_44!no_1 = Val(Mid(mField_44, 7, 4))
        End If
        mField_44.Update
    End If
    If mField_294 = "Edit" Then
        mRs.BeginTrans
        gCon.BeginTrans
    End If
    sVar_68 = "11100111111"
    Call Proc_00706fc0()
    mRs.CommitTrans
    gCon.CommitTrans
    If mField_200 = "Purchase" Then
        If mField_294 = 0x4f52a8 Then
            MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation"
            If MsgBox "CONTINUE FOR ISSUE TO MILL ENTRY ? ", 36, "Confirmation" <> 6 Then
                mField_14 = Left(txt_554.Value, 1)
                Call Proc_00706420()
                mField_18 = ctl_3dc.Value
                mField_294 = "INQ."
            Else
                If 0x529424 = Left(UCase(mField_294), 3) Then
                    If mField_2ac = "SL" Then
                        mRsTemp.MoveFirst
                        mRsTemp.Find "name = '" & vVar_98.Value & "'"
                        If mRsTemp.EOF = -1 Then
                            MsgBox "Invalid Transaction Type", 64, "Message"
                        End If
                        MsgBox "Do You Want To Print This BILL", 68, "Print BILL ?"
                    End If
                    If gVar_1893242 <> 0 Then
                        CrystalReport_514.Value = vVar_150
                        cbo_tran_type.Text = vVar_98.Text
                        cbo_refno.Text = vVar_98.Text
                        cbo_cr_day.Text = vVar_98.Text
                        CrystalReport_528.Value = vVar_150
                        CrystalReport_520.Value = vVar_150
                        dtp_PayMode.Value = dtp_PayMode
                        MsgBox "Data Saved", 0
                    Else
                        CrystalReport_558.Value = vVar_150
                        mField_294 = "INQ."
                        mField_6c.MoveFirst
                        mField_6c.Find "tran_type = '" & mRsTemp!tran_type & "'"
                        mField_6c.Find "vchno = '" & vVar_98.Text & "'"
                        Call Proc_00705630()
                        cmd_524.Value = vVar_150
                        Call Proc_0070dd40(0, 0)
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "Select * from inf "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,tran_type,vchno"
End Sub

Private Sub QueryData_14d0980()
    Dim rs_40 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_28 As String
    Dim vVar_12c As Variant
    Dim vVar_1c0 As Variant
    Dim vVar_6c As Variant
    Dim vVar_70 As Variant
    Dim vVar_80 As Variant
    Dim vVar_ec As Variant
    sVar_28 = "10000000001"
    Call Proc_00706fc0()
    Do
        Call Proc_00707b50()
    Loop
    mField_294 = "INQ."
    CrystalReport_520.Value = vVar_70
    CrystalReport_514.Value = vVar_70
    mField_174 = "N"
    If mField_262 = -1 Then
        If "" = "" Then
            MsgBox "Pl. First Connect BOOK With A/c Code  Using Transaction Setup", 64, "Code Not Define"
        End If
    End If
    mField_1c8 = "Pl. First Connect BOOK With A/c Code  Using Transaction Setup"
    ctl_540.Value = "Pl. First Connect BOOK With A/c Code  Using Transaction Setup"
    Do
        cmd_524.Value = ""
    Loop
    Do
        mField_68.Find "id_no = '" & cmd_524.WindowTitle & "'"
        If cmd_524.Value = "id_no = '" & cmd_524.WindowTitle Then
            cmd_524.Value = cmd_524.Value
        End If
    Loop
    cbo_uid_3d4.Text = cmd_524.Value
    cbo_uid.Text = mField_6c!VchNo
    cbo_refno.Text = IIf("", "", mField_6c!refno)
    cbo_tran_type.Text = mField_6c!Naration
    CrystalReport_528.Value = vVar_1c0
    If Not (mField_8c.RecordCount) Then
        mField_8c.MoveFirst
        If Not (IsNull(mField_6c!refno)) Then
            CrystalReport_528.Value = vVar_80
        Else
        End If
    End If
    If Not (mField_64.RecordCount) Then
        If IsNull(mField_6c!agentcode) Then
            mField_64.MoveFirst
            mField_64.Find "agentcode = " & mField_6c!agentcode
        End If
    End If
    CrystalReport_518.Value = vVar_1c0
    If Not mField_64.EOF Then
        CrystalReport_518.Value = vVar_70
    End If
    If Not (mField_e8.RecordCount) Then
        mField_e8.MoveFirst
        mField_e8.Find "transportcode = " & CStr(Val(mField_6c!TransportCode))
    End If
    CrystalReport_51c.Value = vVar_1c0
    If Not mField_e8.EOF Then
        CrystalReport_51c.Value = vVar_70
    End If
    mField_a0.MoveFirst
    If Not mField_e8.EOF Then
        dtp_PayMode.Value = cbo_uid_3d4
        cbo_cr_day.Text = CStr(Val(mField_a0!cr_day))
        cbo_tax_inv_no.Text = mField_a0!tax_inv_no
        cbo_refnoP.Text = mField_a0!refnoP
    End If
    mField_114 = "Select * from ExcPla " & "where bt = '" & mField_a0!bt & "' " & "  and vchno = '" & _
        mField_6c!VchNo & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_6c!tran_type & _
        "' " & "order by bt,vchno"
    Set rs_40 = New ADODB.Recordset
    rs_40.Open "Select * from ExcPla " & "where bt = '" & mField_a0!bt & "' " & "  and vchno = '" & _
        mField_6c!VchNo & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_6c!tran_type & _
        "' " & "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_40.RecordCount) Then
        cbo_tran_amt.Text = Format(rs_40!tran_amt, "########0.00")
    End If
    mField_114 = "select a.*,b.name,b.calc_on from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & _
        "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    If 1 = mRsTemp!net_roundoff Then
        mField_114 = "select a.*,b.name,b.calc_on from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & _
            "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
            "  and a.addons <> 99 "
    End If
    mField_114 = "select a.*,b.name,b.calc_on from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & _
        "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "  and a.addons <> 99 " & "order by line"
    Call OpenRecordsetCon(mField_ac, "select a.*,b.name,b.calc_on from pthl a, addons b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "  and a.addons <> 99 " & "order by line", mRs)
    mField_114 = "select a.*,b.name," & _
        IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & _
        " AS ACC_CODE1,b.calc_on " & "from ptll a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "order by a.line_no,a.line"
    Call OpenRecordsetCon(mField_b4, "select a.*,b.name," & _
        IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & _
        " AS ACC_CODE1,b.calc_on " & "from ptll a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & _
        "order by a.line_no,a.line", mRs)
    mField_114 = "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "
    Call OpenRecordsetCon(mField_c0, "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.addons = b.addons ", mRs)
    mField_114 = "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & "  and id_no = '" & _
        mField_6c!id_no & "' " & "order by line_no,line"
    Call OpenRecordsetCon(mField_e0, "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & _
        "  and id_no = '" & mField_6c!id_no & "' " & "order by line_no,line", mRs)
    ctl_508.WindowTitle = 0
    ctl_508.WindowTitle = 1
    ctl_504.WindowTitle = 1
    ctl_504.Value = 0x543560
    ctl_504.Value = "Meters"
    ctl_504.Value = "Weigki Kgs"
    ctl_504.Value = "Wgt. Veri."
    ctl_504.Value = "Item-Line"
    ctl_504.Value = "Weight/Mtr"
    ctl_504.Value = 800
    ctl_504.Value = 1200
    ctl_504.Value = 0
    ctl_504.Value = 1200
    Do
        If Not mField_e0.EOF Then
            If 1 <= mField_e0!Line_No Then
                ctl_504.WindowTitle = ctl_504.WindowTitle
                ctl_504.Value = Format(mField_168, "JV")
                ctl_504.Value = Format(mField_e0!mtrs, "####0.00")
                ctl_504.Value = Format(mField_e0!Weight, "####0.000")
                ctl_504.Value = Format(mField_e0!Wgt_ver, "####0.000")
            End If
            ctl_508.WindowTitle = ctl_508.WindowTitle
            ctl_508.Value = Format(mField_168, "JV")
            ctl_508.Value = Format(mField_e0!mtrs, "####0.00")
            ctl_508.Value = Format(mField_e0!Weight, "####0.000")
            ctl_508.Value = Format(mField_e0!Wgt_ver, "####0.000")
            ctl_508.Value = mField_e0!Line_No
            If 0 > mField_e0!mtrs Then
                ctl_508.Value = Format((mField_e0!Weight / mField_e0!mtrs), "###0.000")
            End If
            mField_e0.MoveNext
        End If
    Loop
    mField_114 = "select a.*,b.name from ptl a, item b " & "where a.bt = '" & mField_6c!bt & "' " & _
        "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"
    Call OpenRecordsetCon(mField_c4, "select a.*,b.name from ptl a, item b " & "where a.bt = '" & _
        mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & _
        "  and a.itemcode = b.itemcode " & "order by line_no", mRs)
    txt_id_no.Text = "0.00"
    txt_tran_nos.Text = "0.000"
    txt_Value.Text = "0.00"
    Do
        txt_554.WindowTitle = ((0 + 1) + 1)
        txt_554.Value = mField_c4!Name
        txt_554.Value = mField_c4!UNIT
        txt_554.Value = Format(mField_c4!tran_qty, "#####0.000")
        txt_554.Value = Format(mField_c4!tran_nos, "#####0.000")
        txt_554.Value = Format(mField_c4!pcs, "#####0.000")
        If "N" = mField_c4!rate_per Then
            txt_554.Value = "Nos."
        Else
            txt_554.Value = "Qty."
        End If
        txt_554.Value = Format(mField_c4!unit_rate, "######0." & mField_2a4)
        txt_554.Value = Format(mField_c4!Value, "######0.00")
        txt_554.Value = mField_c4!itemcode
        txt_554.Value = mField_c4!acc_code
        txt_554.Value = Format(mField_c4!OTHER_AMT, "######0.00")
        txt_554.Value = Format(mField_c4!other_rate, "######0.00")
        txt_554.Value = Format(mField_c4!gross_qty, "#####0.000")
        txt_554.Value = mField_c4!Naration
        txt_554.Value = Format(mField_c4!pur_rate, "#####0.000")
        txt_554.Value = mField_c4!remark1
        txt_554.Value = mField_c4!remark2
        txt_554.Value = mField_c4!entry_rate
        txt_554.Value = txt_554.Value
        txt_554.Value = mField_c4!chno
        txt_554.Value = CStr(Val(mField_c4!ch_line_no))
        txt_554.Value = mField_c4!ID_NO1
        txt_id_no.Text = Format((Val(txt_id_no.Text) + mField_c4!tran_qty), "#####0.000")
        txt_tran_nos.Text = Format((Val(txt_tran_nos.Text) + mField_c4!tran_nos), "#####0.000")
        txt_Value.Text = Format((Val(txt_Value.Text) + mField_c4!Value), "######0.00")
        mField_16c = mField_c4!acc_code
        mField_264 = mField_c4!acc_code
        mField_c4.MoveNext
    Loop
    If mField_262 <> 0 Then
        mField_58.MoveFirst
        If Not mField_c4.EOF Then
            CrystalReport_510.Value = vVar_70
            CrystalReport_510.Value = vVar_80
            txt_Name_4d4.Text = mField_58!Name
        Else
            CrystalReport_510.Value = vVar_1c0
        End If
    End If
    ctl_540.WindowTitle = 1
    Do
        If Not mField_98.EOF Then
            If 0 > Left(mField_200, 1) Then
                ctl_540.WindowTitle = ((0 + 1) + 1)
                ctl_540.Value = mField_98!acc_code_sl
                If "" = Trim(ctl_540.Value) Then
                    ctl_540.Value = txt_554.Value
                End If
                ctl_540.Value = mField_98!calc_on
            End If
            mField_98.MoveNext
        End If
    Loop
    ctl_540.Value = Format(mField_ac!uom, "##0.00")
    ctl_540.Value = Format((Val(ctl_540.Value) + mField_ac!amount), "######0.00")
    ctl_540.Value = " "
    ctl_540.Value = IIf(0x4f9a8c = mField_ac!Type, "+ Add", "- Less")
    ctl_540.Value = Format(mField_ac!ass_val, "#######0.00")
    ctl_540.WindowTitle = (((0 + 1) + 1) + 1)
    ctl_540.Value = Format(((0 + 1) + 1), "JV")
    ctl_540.Value = IIf(0x4f9a8c = mField_ac!Type, "+ Add", "- Less")
    ctl_540.Value = mField_ac!Name
    ctl_540.Value = Format(mField_ac!uom, "##0.00")
    ctl_540.Value = Format(mField_ac!amount, "######0.00")
    ctl_540.Value = mField_ac!addons
    ctl_540.Value = Format(mField_ac!ass_val, "#######0.00")
    ctl_540.Value = mField_ac!calc_on
    ctl_540.Value = mField_ac!acc_code
    If mField_268 = 0 Then
        If Not (mField_98.RecordCount) Then
            mField_98.MoveFirst
            mField_98.Find "addons = " & mField_ac!addons
            If "" = Trim(mField_98!acc_code) Then
                ctl_540.Value = mField_ac!acc_code
            Else
                If mField_2ac = "SL" Then
                Else
                    If "03'" = mField_4c!acc_type Then
                        ctl_540.Value = Trim(mField_98!acc_code)
                    Else
                        ctl_540.Value = txt_554.Value
                    End If
                End If
            End If
        End If
    End If
    If "" = Trim(vVar_6c) Then
        ctl_540.Value = txt_554.Value
    End If
    ctl_540.Value = " "
    mField_ac.MoveNext
    mField_114 = vVar_ec
    Call OpenRecordsetCon(mField_104, vVar_ec, mRs)
    If Not mField_104.EOF Then
        If Not (mField_9c.RecordCount) Then
            mField_9c.MoveFirst
        End If
        If Not mField_9c.EOF Then
            ctl_530.WindowTitle = 0
            ctl_530.Value = Format(mField_156, "JV")
            ctl_530.Value = "+ Add"
            ctl_530.Value = mField_9c!Name
            If mField_9c!addons = 8 Then
                ctl_530.Value = mField_7c!vat_per
            Else
                ctl_530.Value = "N"
            End If
            ctl_530.Value = "N"
            ctl_530.Value = mField_9c!addons
            ctl_530.Value = mField_104!Line_No
            mField_9c.MoveNext
        End If
        mField_104.MoveNext
    End If
    ctl_530.Value = IIf(0x4f9a8c = mField_b4!Type, "+ Add", "- Less")
    ctl_530.Value = mField_b4!Name
    ctl_530.Value = Format(mField_b4!uom, "##0.00")
    ctl_530.Value = Format(mField_b4!amount, "######0.00")
    ctl_530.Value = 0
    If mField_268 <> 0 Then
    Else
        If "" <> Trim(mField_b4!acc_code1) Then
            ctl_530.Value = mField_b4!acc_code1
        Else
            ctl_530.Value = txt_554.Value
        End If
    End If
    ctl_530.Value = mField_b4!Line_No
    ctl_530.Value = IIf(8, "N", mField_b4!Line)
    ctl_530.Value = mField_b4!exc_inc
    ctl_530.Value = Format(mField_b4!ass_val, "#######0.00")
    ctl_530.Value = 0
    mField_b4.MoveNext
    mField_114 = vVar_12c
    Set rs_40 = New ADODB.Recordset
    rs_40.Open vVar_12c, mRs, adOpenDynamic, adLockOptimistic
    ctl_4f0.WindowTitle = 0
    If Not rs_40.EOF Then
        ctl_4f0.WindowTitle = ctl_4f0.WindowTitle
        ctl_4f0.Value = 0
        ctl_4f0.Value = rs_40!lr_no
        ctl_4f0.Value = rs_40!lr_date
        If 0 > rs_40!TransportCode Then
            If Not (mField_f8.RecordCount) Then
                mField_f8.MoveFirst
                If Not rs_40.EOF Then
                    ctl_4f0.Value = rs_40!Name
                Else
                End If
            End If
        End If
        ctl_4f0.Value = rs_40!close_flag
        ctl_4f0.Value = rs_40!rem_1
        ctl_4f0.Value = rs_40!rem_2
        ctl_4f0.Value = rs_40!rem_3
        rs_40.MoveNext
    End If
    txt_Name.Text = "0.00"
    If Not mField_c0.EOF Then
        ctl_538.WindowTitle = 0
        ctl_538.Value = Format(mField_166, "JV")
        ctl_538.Value = IIf(0x4f9a8c = mField_c0!Type, "+ Add", "- Less")
        ctl_538.Value = mField_c0!Name
        ctl_538.Value = Format(mField_c0!uom, "##0.00")
        ctl_538.Value = Format(mField_c0!amount, "######0.00")
        ctl_538.Value = mField_c0!addons
        If 0x4f9a8c = Left(Trim(ctl_538.Value), 1) Then
        Else
            txt_Name.Text = CStr(Val(""))
        End If
        mField_c0.MoveNext
    End If
    txt_tran_amt.Text = Format(txt_Name!tran_amt, "#####0.00")
    Call Proc_00707b50()
    MsgBox "Transection Type Not Define...", 64, "Message"
    sSqlQuery = "select distinct a.line_no  "
    sSqlQuery = "select * from lrh "
End Sub

Private Sub Proc_014e6a30()
    Dim vVar_1c As Variant
    Call Proc_00705d30()
    txt_554.WindowTitle = 1
    ctl_540.WindowTitle = 1
    ctl_530.WindowTitle = 1
    ctl_538.WindowTitle = 1
    ctl_54c.WindowTitle = 1
    ctl_550.WindowTitle = 1
    CrystalReport_558.Value = vVar_1c
End Sub

Private Sub AddRecord_14e6c70()
    Dim rs_78 As ADODB.Recordset
    Dim rs_d4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_c0 As String
    Dim sVar_c4 As String
    Dim vVar_110 As Variant
    Dim vVar_114 As Variant
    Dim vVar_120 As Variant
    Dim vVar_150 As Variant
    Dim vVar_190 As Variant
    Dim vVar_1d0 As Variant
    Dim vVar_1e0 As Variant
    Dim vVar_210 As Variant
    Dim vVar_270 As Variant
    Dim vVar_284 As Variant
    Dim vVar_2c4 As Variant
    CrystalReport_520.Value = vVar_284
    CrystalReport_520.ReportFileName = "acc_code"
    mField_4c.MoveFirst
    MsgBox "Account Name Not Found In Master", 64, "Message"
    CrystalReport_520.Value = vVar_114
    If "" <> Trim(ctl_3ac.Text) Then
        If ('IAT', '__vbaVarDup') <> cmd_524.WindowTitle Then
            cmd_524.Value = ctl_3ac.Text
        End If
    End If
    If Not (mField_8c.RecordCount) Then
        mField_8c.MoveFirst
        mField_8c.Find vVar_110 & vVar_110 & "'"
    End If
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    CrystalReport_514.Value = vVar_114
    mField_1c8 = vVar_120
    If vVar_120 = 0x4f792c Then
    Else
        mRsTemp!addon_flag.Text = 0x503568
    End If
    ctl_540.Value = mRsTemp!addon_flag.Text
    If 0x4f2078 = mRsTemp!net_roundoff Then
        ctl_550.Value = ctl_550.Value
    Else
        ctl_550.Value = ctl_550.Value
    End If
    mField_a0.AddNew
    mField_a0!bt = CrystalReport_514.Value
    mField_a0!id_no = cbo_uid_3d4.Text
    mField_a0!uid = mField_298
    mField_a0!VchNo = cbo_uid.Text
    mField_a0!vchdate = ctl_3dc.Text
    mField_a0!refno = cbo_refno.Text
    mField_a0!refdate = ctl_3e0.Text
    mField_a0!refnoP = cbo_refnoP.Text
    mField_a0!acc_code = vVar_110
    mField_a0!goodamt = Val(vVar_110)
    mField_a0!AddAmt = Val(vVar_110)
    mField_a0!lessamt = Val(vVar_110)
    mField_a0!NetAmt = Val(vVar_110)
    mField_a0!taxcode = mField_8c!taxcode
    mField_a0!tran_type = mRsTemp!tran_type
    mField_a0!agentcode = CrystalReport_518!agentcode
    If Not (mField_8c.RecordCount) Then
        mField_e8.Find vVar_110 & vVar_110 & "'"
    End If
    mField_a0!TransportCode = CrystalReport_51c!TransportCode
    If dtp_PayMode.Value <> "Cash" Then
    Else
        mField_a0!PayMode = "-"
    End If
    mField_a0!tran_qty = Val(txt_id_no.Text)
    mField_a0!tran_nos = Val(txt_tran_nos.Text)
    mField_a0!cr_day = Val(cbo_cr_day.Text)
    mField_a0!tax_inv_no = cbo_tax_inv_no.Text
    mField_a0!tax_inv_date = ctl_3e4.Text
    mField_a0.Update
    If ctl_540.WindowTitle <> 1 Then
        Do
            If "" = Trim(ctl_540.Value) Then
                ctl_540.Value = txt_554.Value
            End If
            mField_a4.AddNew
            mField_a4!bt = CrystalReport_514.Value
            mField_a4!id_no = cbo_uid_3d4.Text
            mField_a4!uid = mField_298
            mField_a4!VchNo = cbo_uid.Text
            mField_a4!Type = Left(ctl_540.Value, 1)
            mField_a4!addons = ctl_540.Value
            If vVar_120 = 0x4f792c Then
            Else
                mField_a4!uom = Val(vVar_110)
            End If
            mField_a4!amount = Val(vVar_110)
            mField_a4!acc_code = ctl_540.Value
            mField_a4!tran_type = mRsTemp!tran_type
            mField_a4!Line = mRsTemp
            mField_a4!ass_val = Val(vVar_110)
            mField_a4.Update
        Loop
    End If
    If ctl_538.WindowTitle <> 1 Then
        Do
            If 1 <= vVar_110 Then
                If "" <> Trim(ctl_538.Value) Then
                    mField_bc.AddNew
                    mField_bc!bt = CrystalReport_514.Value
                    mField_bc!id_no = cbo_uid_3d4.Text
                    mField_bc!uid = mField_298
                    mField_bc!VchNo = cbo_uid.Text
                    mField_bc!Type = Left(ctl_538.Value, 1)
                    mField_bc!addons = ctl_538.Value
                    mField_bc!uom = Val(vVar_110)
                    mField_bc!amount = Val(vVar_110)
                    mField_bc!tran_type = mRsTemp!tran_type
                    mField_bc.Update
                End If
            End If
        Loop
    End If
    mField_6c.AddNew
    mField_6c!bt = CrystalReport_514.Value
    mField_6c!id_no = cbo_uid_3d4.Text
    mField_6c!uid = mField_298
    mField_6c!VchNo = cbo_uid.Text
    mField_6c!vchdate = ctl_3dc.Text
    mField_6c!refdate = ctl_3e0.Text
    mField_6c!refno = cbo_refno.Text
    mField_6c!acc_code = CrystalReport_520.Value
    mField_6c!Naration = cbo_tran_type.Text
    mField_6c!tran_type = mRsTemp!tran_type
    mField_6c!entry_date = mRsTemp!tran_type
    mField_6c!taxcode = mField_8c!taxcode
    mField_6c!userid = 8
    mField_6c!tran_amt = Val(vVar_110)
    If mField_2ac = "PU" Then
        If mField_200 = "Purchase" Then
            If vVar_110 = "Debit Note" Then
            Else
                mField_6c!dbcr = "D"
            End If
        End If
    End If
    If CrystalReport_518.Value <> 0 Then
        If Not (mField_64.RecordCount) Then
            mField_64.MoveFirst
            mField_64.Find vVar_110 & vVar_110 & "'"
        End If
        If Not mField_64.EOF Then
            mField_6c!agentcode = mField_64!agentcode
        End If
    End If
    If CrystalReport_51c.Value <> 0 Then
        If Not mField_64.EOF Then
            mField_6c!TransportCode = CrystalReport_51c!TransportCode
        End If
    End If
    mField_6c.Update
    Do
        If "" <> Trim(cmd_524.Value) Then
            mField_68.AddNew
            mField_68!bt = CrystalReport_514.Value
            mField_68!id_no = cbo_uid_3d4.Text
            mField_68!uid = mField_298
            mField_68!VchNo = cbo_uid.Text
            mField_68!tran_type = mRsTemp!tran_type
            mField_68!remcode = vVar_110
            mField_68!remark = vVar_110
            mField_68.Update
        End If
    Loop
    Call PostLedgerVoucher()
    mField_114 = vVar_190
    Call OpenRecordsetCon(mField_c8, vVar_190, mRs)
    If Not (mField_c8.RecordCount) Then
        mField_c8.AddNew
    End If
    mField_c8!bt = CrystalReport_514.Value
    mField_c8!id_no = cbo_uid_3d4.Text
    mField_c8!uid = mField_298
    mField_c8!VchNo = cbo_uid.Text
    mField_c8!vchdate = ctl_3dc.Text
    mField_c8!refno = cbo_refno.Text
    mField_c8!refdate = ctl_3e0.Text
    mField_c8!acc_code = CrystalReport_520.Value
    mField_c8!tran_amt = Val(vVar_110)
    mField_c8!tran_type = mRsTemp!tran_type
    If mField_240 <> 0 Then
        mField_c8!adj_amt = mField_250
    End If
    mField_c8.Update
    mField_a8.AddNew
    mField_a8!Line_No = -2644
    mField_a8!bt = CrystalReport_514.Value
    mField_a8!id_no = cbo_uid_3d4.Text
    mField_a8!uid = mField_298
    mField_a8!VchNo = cbo_uid.Text
    mField_a8!itemcode = txt_554.Value
    mField_a8!UNIT = txt_554.Value
    mField_a8!tran_qty = txt_554.Value
    mField_a8!tran_nos = Val(vVar_110)
    mField_a8!pcs = txt_554.Value
    mField_a8!rate_per = Left(txt_554.Value, 1)
    mField_a8!unit_rate = txt_554.Value
    mField_a8!Value = txt_554.Value
    If 0 = mField_a8!Value Then
        mField_a8!Value = txt_554.Value
    End If
    mField_a8!net_value = txt_554.Value
    mField_a8!acc_code = txt_554.Value
    mField_a8!tran_type = mRsTemp!tran_type
    mField_a8!OTHER_AMT = txt_554.Value
    mField_a8!other_rate = Val(vVar_110)
    mField_a8!gross_qty = Val(vVar_110)
    mField_a8!Naration = txt_554.Value
    mField_a8!pur_rate = Val(vVar_110)
    mField_a8!remark1 = txt_554.Value
    mField_a8!remark2 = txt_554.Value
    mField_a8!entry_rate = txt_554.Value
    mField_a8!chno = txt_554.Value
    mField_a8!ch_line_no = Val(vVar_110)
    mField_a8!ID_NO1 = vVar_110
    mField_a8!0x5202f8 = mField_360
    mField_a8.Update
    mField_114 = vVar_1d0
    Call OpenRecordsetCon(mField_110, vVar_1d0, mRs)
    If Not (mField_110.RecordCount) Then
        mField_110.AddNew
    End If
    mField_110!bt = mField_a8!bt
    mField_110!acc_code = vVar_110
    mField_110!itemcode = mField_a8!itemcode
    mField_110!Rate = mField_a8!unit_rate
    mField_110!UNIT = mField_a8!UNIT
    mField_110!lstdate = mField_a0!vchdate
    mField_110.Update
    If mField_35c = "D" Then
        mField_114 = vVar_270
        gCon.Execute vVar_270
    End If
    If mField_35c = 0x4f557c Then
        mField_114 = vVar_190
        gCon.Execute vVar_190
    End If
    mField_114 = vVar_190
    Set rs_d4 = New ADODB.Recordset
    rs_d4.Open vVar_190, gCon, adOpenDynamic, adLockOptimistic
    If Not rs_d4.EOF Then
        mField_e0.AddNew
        mField_e0!bt = CrystalReport_514.Value
        mField_e0!id_no = cbo_uid_3d4.Text
        mField_e0!uid = mField_298
        mField_e0!VchNo = cbo_uid.Text
        mField_e0!itemcode = txt_554.Value
        mField_e0!tran_type = mRsTemp!tran_type
        mField_e0!Line_No = mRsTemp
        mField_e0!Line = rs_d4!Line
        mField_e0!mtrs = rs_d4!mtrs
        mField_e0!Weight = rs_d4!Weight
        mField_e0!Wgt_ver = rs_d4!Wgt_ver
        mField_e0.Update
        rs_d4.MoveNext
    End If
    mField_7c.Requery
    mField_7c.MoveFirst
    mField_7c.Find vVar_110 & vVar_2c4
    mField_84.AddNew
    mField_84!id_no = cbo_uid_3d4.Text
    mField_84!uid = mField_298
    mField_84!itemcode = txt_554.Value
    mField_84!bt = CrystalReport_514.Value
    mField_84!tran_type = mRsTemp!tran_type
    mField_84!tran_date = Date
    mField_84!doc_no = cbo_uid.Text
    mField_84!doc_date = ctl_3dc.Text
    mField_84!acc_code = txt_554.Value
    mField_84!old_bal = mField_7c!cl_st
    mField_84!tran_qty = Val(vVar_110)
    mField_84!tran_qty1 = Val(vVar_110)
    If mField_2ac = "PU" Then
        mField_84!new_bal = (mField_7c!cl_st + Val(vVar_110))
    Else
        mField_84!new_bal = (mField_7c!cl_st - Val(vVar_110))
    End If
    mField_84!tran_qty_nos = Val(vVar_110)
    mField_84.Update
    If mField_2ac = "PU" Then
        mField_7c!cl_st = (mField_7c!cl_st + Val(vVar_110))
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock + Val(vVar_110))
        mField_7c!qtymtrpur = (mField_7c!qtymtrpur + Val(vVar_110))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock + Val(vVar_110))
        mField_7c!qtypcspur = (mField_7c!qtypcspur + Val(vVar_110))
    Else
        mField_7c!cl_st = (mField_7c!cl_st - Val(vVar_110))
        mField_7c!QtyMtrClStock = (mField_7c!QtyMtrClStock - Val(vVar_110))
        mField_7c!qtymtrpur = (mField_7c!qtymtrpur - Val(vVar_110))
        mField_7c!QtyPcsClStock = (mField_7c!QtyPcsClStock - Val(vVar_110))
        mField_7c!qtypcspur = (mField_7c!qtypcspur - Val(vVar_110))
    End If
    mField_7c.Update
    If vVar_110 <> "C" Then
        mField_e0.AddNew
        mField_e0!bt = CrystalReport_514.Value
        mField_e0!id_no = cbo_uid_3d4.Text
        mField_e0!uid = mField_298
        mField_e0!VchNo = cbo_uid.Text
        mField_e0!itemcode = txt_554.Value
        mField_e0!tran_type = mRsTemp!tran_type
        mField_e0!Line_No = mRsTemp
        mField_e0!Line = 0
        mField_e0!mtrs = Val(vVar_110)
        mField_e0!Weight = Val(vVar_110)
        mField_e0!Wgt_ver = Val(vVar_110)
        mField_e0.Update
    End If
    If mField_34c <> 0 Then
        mField_114 = vVar_110 & vVar_110
        Set rs_d4 = New ADODB.Recordset
        rs_d4.Open vVar_110 & vVar_110, mRs, adOpenDynamic, adLockOptimistic
        If Not (rs_d4.RecordCount) Then
            rs_d4!purlot = Val(rs_d4!purlot)
            If rs_d4!nooflot >= Val(rs_d4!purlot) Then
                MsgBox "Sauda Is Completed.. " & rs_d4!nooflot & _
                    " Mark This Sauda With FINISH Flag ? ", 36, "SAUDA FINISH ?"
                If MsgBox "Sauda Is Completed.. " & rs_d4!nooflot & " Mark This Sauda With FINISH Flag ? ", 36, "SAUDA FINISH ?" <> 6 Then
                    rs_d4!0x52c874 = "Y"
                End If
            End If
            rs_d4.Update
            mField_114 = vVar_110 & vVar_110 & "'"
            Set rs_78 = New ADODB.Recordset
            rs_78.Open vVar_110 & vVar_110 & "'", gCon, adOpenDynamic, adLockOptimistic
            rs_78.AddNew
            rs_78!bt = CrystalReport_514.Value
            rs_78!id_no = cbo_uid_3d4.Text
            rs_78!VchNo = cbo_uid.Text
            rs_78!itemcode = txt_554.Value
            rs_78!tran_type = mRsTemp!tran_type
            rs_78!SaudaDocNo = rs_d4!SaudaDocNo
            rs_78!purlot = Val(vVar_110)
            rs_78!0x4f899c = txt_554.Value
            rs_78!uid = mField_298
            rs_78.Update
        End If
    End If
    If 1 <= vVar_120 Then
        If vVar_110 <> vVar_110 Then
            mField_114 = vVar_210
            If mField_2b4 = vVar_210 Then
                ctl_540.Value = "Y"
            Else
                ctl_540.Value = "Y"
            End If
        End If
    End If
    Call PostLedgerVoucher()
    If 1 <= mField_48 Then
        If vVar_110 <> "Y" Then
            Call PostLedgerVoucher()
        End If
    End If
    mField_b0.AddNew
    mField_b0!bt = CrystalReport_514.Value
    mField_b0!id_no = cbo_uid_3d4.Text
    mField_b0!uid = mField_298
    mField_b0!VchNo = cbo_uid.Text
    mField_b0!Type = Left(ctl_530.Value, 1)
    mField_b0!addons = ctl_530.Value
    mField_b0!uom = Val(vVar_110)
    mField_b0!amount = Val(vVar_110)
    mField_b0!tran_type = mRsTemp!tran_type
    mField_b0!Line_No = Val(vVar_110)
    mField_b0!Line = 0
    If vVar_110 <> "" Then
        ctl_530.Value = " "
    End If
    mField_b0!exc_inc = ctl_530.Value
    mField_b0!ass_val = Val(vVar_110)
    mField_b0.Update
    If vVar_110 <> "" Then
        Call PostLedgerVoucher()
    End If
    If -1 <> 0 Then
        Call PostLedgerVoucher()
    End If
    mField_114 = vVar_190
    Set rs_d4 = New ADODB.Recordset
    rs_d4.Open vVar_190, mRs, adOpenDynamic, adLockOptimistic
    rs_d4.AddNew
    rs_d4!bt = CrystalReport_514.Value
    rs_d4!id_no = cbo_uid_3d4.Text
    rs_d4!VchNo = cbo_uid.Text
    rs_d4!uid = mField_298
    rs_d4!tran_type = mRsTemp!tran_type
    rs_d4!Line_No = Val(vVar_110)
    rs_d4!lr_no = ctl_4f0.Value
    rs_d4!lr_date = ctl_4f0.Value
    If Not (mField_f8.RecordCount) Then
        mField_f8.MoveFirst
        mField_f8.Find vVar_110 & vVar_2c4 & "'"
        If Not mField_f8.EOF Then
            rs_d4!TransportCode = mField_f8!TransportCode
        End If
    End If
    rs_d4!close_flag = ctl_4f0.Value
    rs_d4!rem_1 = ctl_4f0.Value
    rs_d4!rem_2 = ctl_4f0.Value
    rs_d4!rem_3 = ctl_4f0.Value
    rs_d4.Update
    If mField_2ac = "SL" Then
        If vVar_110 <> "D" Then
            mField_114 = vVar_1e0
            mRs.Execute vVar_1e0
        End If
    End If
    mField_114 = "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & _
        cbo_uid.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"
    Set rs_d4 = New ADODB.Recordset
    rs_d4.Open "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & cbo_uid.Text & _
        "' " & "  and tran_type = '98' " & "order by bt,vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_114 = vVar_150
    Set rs_d4 = New ADODB.Recordset
    rs_d4.Open vVar_150, mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_d4.RecordCount) Then
        rs_d4.AddNew
    End If
    rs_d4!bt = CrystalReport_514.Value
    rs_d4!id_no = 0x4f8fd4 & Right(cbo_uid_3d4, 9)
    rs_d4!VchNo = cbo_uid.Text
    rs_d4!uid = mField_298
    rs_d4!tran_type = mField_cc!tran_type
    rs_d4!tran_type2 = mRsTemp!tran_type
    rs_d4!tran_amt = Val(cbo_tran_amt.Text)
    rs_d4.Update
    rs_d4.AddNew
    rs_d4!bt = CrystalReport_514.Value
    rs_d4!id_no = 0x4f8fd4 & Right(cbo_uid_3d4, 9)
    rs_d4!VchNo = cbo_uid.Text
    rs_d4!uid = mField_298
    rs_d4!vchdate = ctl_3dc.Text
    rs_d4!refdate = ctl_3e0.Text
    rs_d4!refno = cbo_refno.Text
    rs_d4!acc_code = CrystalReport_520.Value
    rs_d4!Naration = cbo_tran_type.Text
    rs_d4!tran_type = mField_cc!tran_type
    rs_d4!entry_date = mField_cc!tran_type
    rs_d4!taxcode = mField_8c!taxcode
    rs_d4!userid = 8
    rs_d4!tran_amt = Val(cbo_tran_amt.Text)
    rs_d4!dbcr = mField_2b0
    If CrystalReport_518.Value <> 0 Then
        mField_64.MoveFirst
        If Not mField_f8.EOF Then
            rs_d4!agentcode = CrystalReport_518!agentcode
        End If
    End If
    If CrystalReport_51c.Value <> 0 Then
        mField_e8.MoveFirst
        If Not mField_f8.EOF Then
            rs_d4!AbsolutePage = CrystalReport_51c!TransportCode
        End If
    End If
    rs_d4.Update
    sVar_c4 = 0x4f8fdc
    sVar_c0 = "Exc PLA"
    Call PostLedgerVoucher()
    sVar_c4 = 0x4f8fdc
    sVar_c0 = "Exc PLA"
    Call PostLedgerVoucher()
    mRsTemp.MoveFirst
    mRsTemp.Find "tran_type = '" & mField_6c!tran_type & "'"
    CrystalReport_564.Value = vVar_114
    mField_6c.Requery
    txt_Name.Text = "0.00"
    sSqlQuery = "select * from billhist "
    sSqlQuery = "select * from priselist "
    sSqlQuery = "where chno = '"
    sSqlQuery = "select * from chtaka "
    sSqlQuery = "order by line"
    sSqlQuery = "Select * from sauda "
    sSqlQuery = "where SaudaDocNo = "
    sSqlQuery = "select * from saudatrn where bt = '"
    sSqlQuery = "select * from lrh "
    sSqlQuery = "where bt = 'PU' "
    sSqlQuery = "Select * from ExcPla "
End Sub

Private Sub Proc_01505730()
    txt_554.WindowTitle = 1
    mField_134 = 0
    Do
        txt_554.Value = 0.Text
    Loop
    txt_554.Value = "ITEM CODE"
    txt_554.Value = "ACC. CODE"
    txt_554.Value = "Other Amt"
    txt_554.Value = "Other Rate"
    txt_554.Value = "Gross Qty."
    txt_554.Value = "Narration"
    txt_554.Value = "Pur.Rate"
    txt_554.Value = "Size"
    txt_554.Value = "Description"
    txt_554.Value = "Entry Rate"
    txt_554.Value = "CH NO"
    txt_554.Value = "Ch Line"
    txt_554.Value = 0x56abfc
    txt_554.Value = "CH IDNO"
    txt_554.Value = 0
    txt_554.Value = 1200
    txt_554.Value = 2000
    txt_554.Value = 1000
    ctl_504.WindowTitle = 1
    ctl_504.Value = 0x543560
    ctl_504.Value = "Meters"
    ctl_504.Value = "Weigki Kgs"
    ctl_504.Value = "Wgt. Veri."
    ctl_504.Value = "Item-Line"
    ctl_504.Value = "Weight/Mtr"
    ctl_504.Value = 800
    ctl_504.Value = 1200
    ctl_504.Value = 0
    ctl_504.Value = 1200
    ctl_540.WindowTitle = 1
    mField_144 = 0
    Do
        ctl_540.Value = 0.Text
    Loop
    ctl_540.Value = "Addons"
    ctl_540.Value = "Acc.Code"
    ctl_540.Value = 0x543af0
    ctl_540.Value = "UPDATEInEFF"
    ctl_540.Value = "Ass.Val"
    ctl_540.Value = "Cal.ON"
    ctl_540.Value = 0
    ctl_540.Value = 500
    ctl_540.Value = 0
    ctl_538.WindowTitle = 1
    mField_144 = 0
    Do
        ctl_538.Value = 0.Text
    Loop
    ctl_538.Value = "Addons"
    ctl_538.Value = 0
    ctl_530.WindowTitle = 1
    Do
        ctl_530.Value = 0.Text
    Loop
    ctl_530.Value = "Addons"
    ctl_530.Value = "Acc.Code"
    ctl_530.Value = "Line No"
    ctl_530.Value = "Line "
    ctl_530.Value = 0x569d5c
    ctl_530.Value = "Ass.Val"
    ctl_530.Value = "Cal.ON"
    ctl_530.Value = 800
    ctl_530.Value = 0
    ctl_530.Value = 500
    ctl_54c.WindowTitle = 1
    ctl_54c.Value = "Description"
    ctl_54c.Value = "Value"
    ctl_54c.Value = "Addons"
    ctl_54c.Value = 3000
    ctl_54c.Value = 2000
    ctl_550.WindowTitle = 1
    ctl_550.Value = "Description"
    ctl_550.Value = "Value"
    ctl_550.Value = 3000
    ctl_550.Value = 2000
End Sub

Private Sub DeleteRecord_15087c0()
    Dim rs_14 As ADODB.Recordset
    Dim rs_3c As ADODB.Recordset
    Dim vVar_128 As Variant
    Dim vVar_168 As Variant
    Dim vVar_68 As Variant
    Dim vVar_b8 As Variant
    Dim vVar_f8 As Variant
    mField_114 = "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '" & vVar_b8 & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        Do
            mField_1a8 = vVar_68
            Do
                If mField_16a = 0 Then
                    Call Proc_00707580()
                    Call Proc_00707660()
                    mField_1a8 = vVar_68
                End If
            Loop
            mField_16a = 1
        Loop
    Loop
    mField_114 = "delete * from billhist " & "where bt = '" & vVar_68 & "' " & "  and tran_type = '" & _
        ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & _
        "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'"
    Do
        If "" <> Trim("") Then
            If mField_35c = "D" Then
                mField_114 = "update chl " & "set status = 'O' " & "where chno = '" & "' " & _
                    "  and line_no = " & Val(((0 + ("acc_code = '" & _
                    vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & _
                    "  and id_no = '"))
            End If
            If mField_35c = 0x4f557c Then
                mField_114 = "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
                    "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & _
                    mField_360 & "' " & "  and id_no = '" & vVar_128 & "' " & "  and itemcode = " & vVar_168 & _
                    " "
            End If
        End If
    Loop
    mField_114 = "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & _
        "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & _
        "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"
    mField_114 = "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & _
        "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & _
        "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"
    mField_114 = "delete from lrh " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & _
        "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & _
        "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"
    mField_114 = "delete from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "' "
    mField_114 = "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon(mField_dc, "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & _
        "  and doc_no = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & _
        ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "order by doc_no,tran_type", mRs)
    mField_114 = "Select * from ExcPla " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & _
        "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & _
        "    id_no1 = '', " & "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & _
        "  and tran_type2 = '" & "' " & "order by bt,vchno"
    Set rs_3c = New ADODB.Recordset
    mField_114 = "select * from eff " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_3c = New ADODB.Recordset
    Do
        Do
            mField_1a8 = ""
            Do
                If mField_16a = 0 Then
                    Call Proc_00707580()
                    Call Proc_00707660()
                    mField_1a8 = ""
                End If
            Loop
            mField_16a = 1
        Loop
    Loop
    mField_114 = "select * from inf " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "
    Set rs_3c = New ADODB.Recordset
    mField_114 = "select * from saudatrn " & "where bt = '" & "' " & "  and id_no = '" & "' "
    Set rs_14 = New ADODB.Recordset
    Do
        Do
            mField_114 = "select * from sauda " & "where SaudaDocNo = "
            Set rs_3c = New ADODB.Recordset
        Loop
    Loop
End Sub

Private Sub Proc_015127c0()
    If CrystalReport_528.Value = 0 Then
        mField_8c.MoveFirst
        mField_8c.Find "name = '" & CrystalReport_528.Value & "'"
        If mField_8c.EOF Then
            MsgBox "Tax Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub DeleteRecord_1512b50()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_40 As ADODB.Recordset
    mField_114 = "delete from billprn"
    mField_114 = "delete from billprnH"
    MsgBox "Invalid Transaction Type", 64, "Message"
    Do
        mField_1c8 = "Invalid Transaction Type"
        ctl_540.Value = 0
        mField_114 = "select * from billprn " & "order by bt,tran_type,vchno"
        Call OpenRecordsetCon(rs_14, "select * from billprn " & "order by bt,tran_type,vchno", mRs)
        mField_114 = "select * from billprnH " & "order by bt,tran_type,vchno"
        Call OpenRecordsetCon(rs_1c, "select * from billprnH " & "order by bt,tran_type,vchno", mRs)
        mField_114 = "Select * from pth " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & _
            "' " & "  and vchno between '" & "' and '" & mRsTemp & "' " & "order by bt,vchno"
        Set rs_24 = New ADODB.Recordset
        mField_114 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & mField_2ac & "' " & _
            "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & _
            "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
        Set rs_18 = New ADODB.Recordset
        mField_114 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & mField_2ac & "' " & _
            "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & _
            "  and a.addons = b.addons " & "order by bt,vchno"
        Set rs_20 = New ADODB.Recordset
        Do
            mField_114 = "select * from infrem " & "where bt = '" & mField_2ac & "' " & _
                "  and tran_type = '" & "' " & "  and vchno = '" & "' " & "order by remCode"
            Set rs_40 = New ADODB.Recordset
        Loop
    Loop
End Sub

Private Sub QueryData_15186b0()
    Dim vVar_88 As Variant
    mField_114 = "select * from remmstP " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "order by remcode"
    Call OpenRecordsetCon(mField_60, "select * from remmstP " & "where bt = '" & mField_2ac & "' " & _
        "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If 0x511ca0 = mRsTemp!tran_type Then
            If 1 = mRsTemp!tran_type Then
                CrystalReport_528.Value = vVar_88
            End If
            CrystalReport_528.Value = vVar_88
        End If
        If 0x511cc4 = mRsTemp!tran_type Then
            If 1 = mRsTemp!tran_type Then
                CrystalReport_518.Value = vVar_88
            End If
            CrystalReport_518.Value = vVar_88
        End If
        If 0x4fac14 = mRsTemp!tran_type Then
        Else
            If 0x534f08 = mRsTemp!tran_type Then
                If 1 = mRsTemp!tran_type Then
                    mField_208 = 65535
                End If
            End If
            If 0x534f14 = mRsTemp!tran_type Then
                If 1 = mRsTemp!tran_type Then
                    mField_20e = 65535
                Else
                    If 0x559a80 = mRsTemp!tran_type Then
                        If 1 = mRsTemp!tran_type Then
                            mField_210 = 65535
                        Else
                            If 0x559a8c = mRsTemp!tran_type Then
                                mField_212 = 65535
                            Else
                                mField_214 = 65535
                                mField_216 = 65535
                                mField_21a = 65535
                                CrystalReport_51c.Value = vVar_88
                                mField_20a = 65535
                                mField_21c = 65535
                                mField_23c = 65535
                                mField_23e = 65535
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Loop
End Sub

Public Sub alignStr()
    Dim vVar_5c As Variant
    mField_114 = ""
    mField_114 = "N"
    mField_114 = "N" & "N"
    mField_114 = "N" & "N" & "N"
    mField_114 = "N" & "N" & "N" & "N"
    mField_114 = "N" & "N" & "N" & "N" & "N"
    mField_168 = 1
    CrystalReport_55c.Value = vVar_5c
    Do
        If mField_168 <= prg_4cc Then
            txt_554.Value = 0
        End If
    Loop
    mField_168 = 1
    Do
        ctl_52c.Value = mField_230
    Loop
End Sub

Private Sub QueryData_151cc70(ByRef pArg1 As Variant)
    Dim rs_20 As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_14 As Variant
    Dim vVar_170 As Variant
    mField_114 = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no = '" & _
        pArg1 & "' " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no = '" & pArg1 & _
        "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_114 = "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & _
        IIf(0, "PU", "SL") & "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name "
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & _
        "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    mField_114 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    Do
        mField_114 = "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_2f0, "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' ")
        mField_114 = "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_ec, "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' ")
        If Not (mField_ec.RecordCount) Then
            mField_2c0 = 65535
        Else
        End If
        mField_168 = 1
        Do
            If mField_ec.RecordCount <= 10 Then
                mField_168 = mField_2d4
            End If
        Loop
        mField_114 = "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and id_no = '" & pArg1 & "' " & "order by bt,vchno"
        Set rs_20 = New ADODB.Recordset
        Do
            If Not rs_20.EOF Then
                mField_2d4 = "PU"
            End If
        Loop
    Loop
    Do
        If "PU" = "vchno = '" & "PU" Then
            mField_2bc = "PU"
            Call Proc_00705520()
            mField_2bc = vVar_14
            sVar_14 = "#####0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_2bc = vVar_170
            sVar_14 = "######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_2bc = vVar_170
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_2bc = vVar_170
        End If
    Loop
    If 0 > "PU" Then
        mField_2bc = ""
        Call Proc_00705520()
        mField_2bc = "vchno = '" & "PU"
        mField_2bc = ""
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_2bc = vVar_170
    End If
    If Not (mField_ec.RecordCount) Then
        Do
            If 67 = 0 Then
                mField_2bc = ""
                Call Proc_00705520()
                mField_2bc = vVar_14
                sVar_14 = "##0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_2bc = "-" & " " & "vchno = '" & "-" & "'" & 0x506834
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_2bc = vVar_170
            End If
        Loop
    End If
    mField_2bc = ""
    Call Proc_00705520()
    mField_2bc = vVar_170
    mField_2bc = ""
    sVar_14 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_2bc = vVar_170
    rs_20.MoveNext
End Sub

Private Sub Proc_0151fe20()
    Dim vVar_11c As Variant
    Dim vVar_14 As Variant
    mField_2bc = mField_2f0!Name
    Call Proc_00705520()
    mField_2bc = vVar_11c
    mField_2bc = IIf(mField_2c0, mField_ec!address_1, "")
    Call Proc_00705520()
    mField_2bc = vVar_11c
    mField_2bc = IIf(mField_2c0, mField_ec!address_2, "")
    Call Proc_00705520()
    mField_2bc = vVar_14
    mField_2bc = IIf(mField_2c0, mField_ec!address_3, "")
    Call Proc_00705520()
    mField_2bc = vVar_11c
    mField_2bc = IIf(mField_2c0, mField_ec!City, "")
    Call Proc_00705520()
    mField_2bc = "ReMark-1  " & mField_4
    mField_2bc = IIf(mField_2c0, mField_ec!State, "") & " " & IIf(mField_2c0, mField_ec!Pin, "")
    Call Proc_00705520()
    mField_2bc = "ReMark-2  " & mField_8
End Sub

Private Sub Proc_015213b0()
    Dim vVar_1d8 As Variant
    Dim vVar_8c As Variant
    Do
        If 1 <= txt_554.Value Then
            If ctl_540.Value <> "" Then
                ctl_540.Value = 0x4f05d0
            End If
            If ctl_540.Value <> 0x4f05d0 Then
                ctl_540.Value = CStr(0)
            Else
                ctl_540.Value = ctl_540.Value
            End If
            If ctl_540.Value <> 0x502458 Then
                ctl_540.Value = 0
            Else
            End If
        End If
    Loop
    txt_Value.Text = "N"
    Do
        If 1 <= vVar_8c Then
            txt_554.Value = 0
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    txt_Value.Text = "N"
    Do
        If 1 <= txt_554.Value Then
            txt_554.Value = Format(0, "######0.00")
            txt_Value.Text = Format(0, "######0.00")
        End If
    Loop
    txt_Value.Text = CStr(0)
    Do
        If 1 <= vVar_1d8 Then
            mField_274 = 1
            Do
                If ctl_530.Value <> " " Then
                    txt_554.Value = Format(Val(ctl_530.Value), "#0.00")
                    If 0x4f2078 = mRsTemp!line_roundoff Then
                        txt_554.Value = Format(Val(ctl_530.Value), "#0.00")
                    End If
                End If
                mField_274 = 1
            Loop
            txt_554.Value = CStr(Val(ctl_540.Value))
            txt_Value.Text = Format(Val(txt_554.Value), "######0.00")
        End If
    Loop
End Sub
