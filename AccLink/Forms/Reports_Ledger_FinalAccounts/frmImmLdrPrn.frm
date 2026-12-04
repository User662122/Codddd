VERSION 5.00
Begin VB.Form frmImmLdrPrn
   Caption         =   "frmImmLdrPrn"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin Crystal.CrystalReport CrystalReport_32c
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin MSComctlLib.ListView lvw_338
   End
   Begin MSComctlLib.ListView lvw_33c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_340
   End
   Begin MSFlexGridLib.MSFlexGrid msf_prog_name
   End
   Begin VB.Label lbl_348
   End
   Begin VB.Label lbl_34c
   End
   Begin VB.Label lbl_350
   End
   Begin VB.Label lbl_354
   End
   Begin Crystal.CrystalReport CrystalReport_378
   End
End
Attribute VB_Name = "frmImmLdrPrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmImmLdrPrn (Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 27)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_138 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_200 As Variant
Private mField_2b0 As Variant
Private mField_30 As Variant
Private mField_44 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_772930()
    Dim sVar_28 As String
    Dim vVar_30 As Variant
    Dim vVar_34 As Variant
    Dim vVar_94 As Variant
    gCon.Execute "delete from ldr2"
    Do
        mRs.MoveFirst
        mRs.Find vVar_94
        If Not mRs.EOF Then
            mRsAux.AddNew
            mRsAux!itemcode = mRs!itemcode
            mRsAux.Update
        End If
    Loop
    mRsAux.Requery
    If Not (mRsAux.RecordCount) Then
        MsgBox "No Data Selected For Report", 64, "Message"
    End If
    If mRs.EOF Then
        CrystalReport_378.DataFiles(0) = vVar_30
        CrystalReport_378.ReportFileName = App
        CrystalReport_378.Value = gConStr
        CrystalReport_378.UserName = "admin"
        CrystalReport_378.Password = App & gDbPassword
        CrystalReport_378.Value = App & gDbPassword
        CrystalReport_378.Value = gCompAdr2
        CrystalReport_378.Value = gCompCity
        CrystalReport_378.Value = ctl_370.Text
        CrystalReport_378.Value = ctl_374.Text
        CrystalReport_378.Value = CStr(mRs.EOF)
        CrystalReport_378.DataFiles(0) = CrystalReport_32c
        CrystalReport_378.ReportFileName = App
        CrystalReport_378.Value = gConStr
        CrystalReport_378.UserName = "admin"
        CrystalReport_378.Password = App & gDbPassword
        CrystalReport_378.Value = App & gDbPassword
        CrystalReport_378.Value = gCompAdr2
        CrystalReport_378.Value = gCompCity
        CrystalReport_378.Value = ctl_370.Text
        CrystalReport_378.Value = ctl_374.Text
        CrystalReport_378.Value = CStr(mRs.EOF)
        CrystalReport_378.Value = CStr(mField_6c)
        CrystalReport_378.Value = "mallbal = " & IIf(0, 0, 1)
    Else
        MsgBox "Dispnay VAT Summary ?", 36, "Confirmation"
        If MsgBox "Dispnay VAT Summary ?", 36, "Confirmation" <> 6 Then
            CrystalReport_378.DataFiles(0) = gDataPath
            CrystalReport_378.ReportFileName = App
            CrystalReport_378.Value = gConStr
            CrystalReport_378.UserName = "admin"
            CrystalReport_378.Password = App & gDbPassword
            CrystalReport_378.Value = App & gDbPassword
            CrystalReport_378.Value = gCompAdr2
            CrystalReport_378.Value = gCompCity
            CrystalReport_378.Value = ctl_370.Text
            CrystalReport_378.Value = ctl_374.Text
            CrystalReport_378.Value = CStr(mRs.EOF)
            CrystalReport_378.Value = vVar_34
        Else
            CrystalReport_378.DataFiles(10) = vVar_34
            MsgBox "Only Closing Balance report ?", 36, "Confirmation"
            CrystalReport_378.ReportFileName = App
            CrystalReport_378.Value = gConStr
            CrystalReport_378.UserName = "admin"
            CrystalReport_378.Password = App & gDbPassword
            CrystalReport_378.Value = App & gDbPassword
            CrystalReport_378.Value = gCompAdr2
            CrystalReport_378.Value = gCompCity
            CrystalReport_378.Value = ctl_370.Text
            CrystalReport_378.Value = ctl_374.Text
            CrystalReport_378.Value = CStr(mRs.EOF)
        End If
    End If
    sVar_28 = 0x4fb0a0
    Call Proc_007171b0()
    CrystalReport_378.Action = 1
    If mRs.EOF Then
        MsgBox "Use Windowbase Report", 0
    Else
        MsgBox "Dispnay VAT Summary ?", 36, "Confirmation"
        If MsgBox "Dispnay VAT Summary ?", 36, "Confirmation" <> 6 Then
            MsgBox "Use Windowbase Report", 0
        Else
            MsgBox "Only Closing Balance report ?", 36, "Confirmation"
            If MsgBox "Only Closing Balance report ?", 36, "Confirmation" <> 6 Then
            Else
                MsgBox "Use Windowbase Report", 0
            End If
        End If
    End If
    Call Proc_00999cc0()
End Sub

Private Sub AddRecord_7764d0()
    Call Proc_00703b80()
    mField_58 = "select * from Control " & "where prog_name = 'STKLDR'"
    Call OpenRecordset(mRsTemp, "select * from Control " & "where prog_name = 'STKLDR'")
    If Not (mRsTemp.RecordCount) Then
        mRsTemp.AddNew
        mRsTemp!prog_name = "STKLDR"
        mRsTemp!no_1 = 1
        mRsTemp.Update
    Else
        If 1 = mRsTemp!no_1 Then
            mField_68 = 65535
        Else
            mRsTemp!no_1 = 1
            mRsTemp.Update
        End If
    End If
    mField_58 = "select * from ldr2 order by itemcode"
    Call OpenRecordset(mRsAux, "select * from ldr2 order by itemcode")
    mField_58 = "Select * from item " & "order by name"
    Call OpenRecordset(mRs, "Select * from item " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
End Sub

Private Sub SaveRecord_777060(ByRef pArg1 As Variant)
    If mField_68 = 0 Then
        mRsTemp!no_1 = 0
        mRsTemp.Update
    End If
End Sub

Private Sub DeleteRecord_778380()
    Dim rs_bc As ADODB.Recordset
    Dim sVar_a8 As String
    Dim sVar_ac As String
    Dim vVar_1a0 As Variant
    Dim vVar_210 As Variant
    Dim vVar_314 As Variant
    Dim vVar_31c As Variant
    Dim vVar_a8 As Variant
    Dim vVar_ac As Variant
    mField_58 = "delete from tmpprn1 where frm_name = 'IMMLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR'"
    Set rs_bc = New ADODB.Recordset
    mField_58 = "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Text, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"
    Call OpenRecordset(rs_bc, "select a.itemcode,a.name,a.op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & "from item a, itemtrn b " & _
        "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & _
        "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' " & _
        "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no")
    sVar_a8 = 0x4fbcb8
    Call GetPrintSetup()
    Me = vVar_a8
    Do
        Do
            mField_60 = ctl_374.Text & " " & "yyyymmdd" & " " & "select a.itemcode,a.name,a.op_st, " & _
                "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & "from item a, itemtrn b " & _
                "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & _
                "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & _
                "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & _
                "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
                "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
                Format(ctl_374.Text, "yyyymmdd") & "' " & _
                "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no" & " " & vVar_1a0 & "'"
            sVar_a8 = "Op. Balance"
            Call Proc_00705520()
            mField_60 = vVar_a8
            sVar_a8 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = vVar_ac
            sVar_a8 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_60 = vVar_31c
            Do
                Do
                    mField_60 = Format(0, "dd/mm/yy")
                    Call Proc_00705520()
                    mField_60 = 0
                    Call Proc_00705520()
                    mField_60 = 0
                    If 0x4fbd04 = vVar_210 Then
                        sVar_a8 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_ac
                    Else
                        sVar_a8 = "########.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_ac
                    End If
                    If 86 <> 1 Then
                        sVar_a8 = "#######0.00"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_60 = vVar_314
                    End If
                    Do
                        mField_60 = ""
                        Call Proc_00705520()
                        mField_60 = vVar_314
                    Loop
                Loop
                mField_60 = ""
                sVar_a8 = "-----------"
                Call Proc_00705520()
                mField_60 = vVar_a8
                sVar_a8 = "-----------"
                Call Proc_00705520()
                mField_60 = "-----------"
                mField_60 = ""
                Call Proc_00705520()
                mField_60 = vVar_a8
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_314
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_ac
            Loop
            If 0 > (0 + 1) Then
                mField_60 = ""
                sVar_a8 = "-----------"
                Call Proc_00705520()
                mField_60 = vVar_314
                sVar_a8 = "-----------"
                Call Proc_00705520()
                mField_60 = vVar_a8
                mField_60 = ""
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_314
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_ac
                mField_60 = ""
                sVar_a8 = "==========="
                Call Proc_00705520()
                mField_60 = vVar_314
                mField_60 = "Clossing Bal. Of " & ctl_374.Text
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                sVar_ac = vVar_a8
                Call Proc_00705520()
                mField_60 = vVar_a8
                mField_60 = "Clossing Bal. Of " & ctl_374.Text
                sVar_a8 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_60 = vVar_314
            End If
            mField_66 = Me
        Loop
    Loop
    Me = "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and format(tran_date,'yyyymmdd') < '" & _
        Format(ctl_370.Text, "yyyymmdd") & "'"
End Sub

Private Sub DeleteRecord_77f7a0()
    Dim rs_98 As ADODB.Recordset
    Dim sSqlQuery As String
    mField_58 = "delete from tmpprn1 where frm_name = 'IMMLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & _
        "order by code1,format(doc_date,'yyyymmdd') "
    Set rs_98 = New ADODB.Recordset
    mField_58 = "select a.itemcode,a.name,a.op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Text, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"
    mField_58 = "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.line_no " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & _
        "order by a.name,format(b.doc_date,'yyyymmdd'),iif(b.bt = 'PU',1,iif(b.bt = 'IS',2,iif(b.bt = 'RI',3,iif(b.bt = 'SL',4,99)))),b.doc_no"
    Call OpenRecordset(mRsCheck, "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.line_no " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & _
        "order by a.name,format(b.doc_date,'yyyymmdd'),iif(b.bt = 'PU',1,iif(b.bt = 'IS',2,iif(b.bt = 'RI',3,iif(b.bt = 'SL',4,99)))),b.doc_no")
    Do
        Do
            If 0x4f8d20 = (ctl_374 + (-1 * 0)) Then
                mField_58 = "select * from ReceiptDet " & "where receiptdocno = '" & "' " & _
                    "  and itemcode = " & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & " " & _
                    "  and line_no = " & IIf(0, 1, 0)
                Set rs_98 = New ADODB.Recordset
            End If
        Loop
    Loop
    mField_58 = "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & _
        "  and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "' "
    mField_58 = "delete from tmpprn1 " & _
        "where bal_1 = 0 and  bal_11 = 0  and bal_2 = 0 and bal_22 = 0 and op_bal = 0 "
    mField_58 = "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select val(code1) from tmpprn1)"
    Call OpenRecordset(mRsCheck, "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select val(code1) from tmpprn1)")
    mField_58 = "update tmpprn1 " & "set sr_no = 3 " & "where bt_disp = 'RI'"
    mField_58 = "delete from TmpPrn_3 "
    mField_58 = "select * from tmpprn_3"
    Set rs_98 = New ADODB.Recordset
    sSqlQuery = "select a.itemcode,op_st from item a, ldr2 b "
End Sub

Private Sub DeleteRecord_789490()
    Dim rs_e0 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_78 As String
    Dim vVar_1b4 As Variant
    sVar_78 = " ((b.BT = 'PU' or b.BT = 'RE' or b.BT = 'CN' or b.BT = 'PR'  ) and b.bt_disp = '') "
    mField_58 = "delete from tmpprn1 where frm_name = 'IMMLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR'"
    Set rs_e0 = New ADODB.Recordset
    mField_58 = "select a.itemcode,a.name,(a.qtymtropstock) as op_st,b.pur_sal_rate,a.prate, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.id_no,b.tran_date " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"
    Call OpenRecordset(mRsCheck, "select a.itemcode,a.name,(a.qtymtropstock) as op_st,b.pur_sal_rate,a.prate, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.id_no,b.tran_date " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no")
    Do
        Do
            Do
                mField_58 = "select b.*, a.refno,a.refdate " & "from ptl b, pth a " & "where a.bt = b.bt " & _
                    "  and a.tran_type = b.tran_type " & "  and a.id_no = b.id_no " & "  and b.itemcode = " & _
                    " " & "  and b.bt = '" & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & "'" & _
                    "  and b.id_no = '" & "" = vVar_1b4 & "'"
                Set rs_e0 = New ADODB.Recordset
            Loop
        Loop
    Loop
    mField_58 = "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & _
        "  and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "' "
    mField_58 = "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select val(code1 & '') from tmpprn1 where frm_name = 'IMMLDR')"
    Call OpenRecordset(mRsCheck, "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select val(code1 & '') from tmpprn1 where frm_name = 'IMMLDR')")
    MsgBox "Do You Want To Delete <= 0 Stock Item ?", 36, "Confirmation"
    If MsgBox "Do You Want To Delete <= 0 Stock Item ?", 36, "Confirmation" <> 6 Then
        mField_58 = "delete from tmpprn1 " & "where op_bal + bal_1 - bal_2 <= 0 "
    End If
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "Order by code1,doc_date,bt "
    Set rs_e0 = New ADODB.Recordset
    mField_58 = "select * from tmpprn1_tmp "
    Set rs_e0 = New ADODB.Recordset
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' " & _
        "Order by code1,doc_date,bt "
    Set rs_e0 = New ADODB.Recordset
    Do
        mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & _
            "  and code1 = '" & "' " & "  and bal_11 = 0 " & "Order by code1,doc_date,bt "
        Set rs_e0 = New ADODB.Recordset
    Loop
    Me = "delete from tmpprn1_tmp  "
    Me = "insert into tmpprn1_tmp " & "select a.* from tmpprn1 a " & "where frm_name = 'IMMLDR' " & _
        "  and bt = 'PU' "
    Me = "select * from tmpprn1_tmp " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' " & _
        "Order by code1,doc_date,bt "
    Set rs_e0 = New ADODB.Recordset
    Me = "select * from tmpprn1_tmp " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & _
        "Order by code1,doc_date,bt "
    Set rs_e0 = New ADODB.Recordset
    Do
        mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & _
            "  and code1 = '" & "' " & "  and bal_2 > bal_22 " & "Order by code1,doc_date,bt "
        Set rs_e0 = New ADODB.Recordset
    Loop
    Me = "delete from tmpprn1 " & "where frm_name = 'IMMLDR' "
    Me = "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & _
        "  and code1 in (select code1 from tmpprn1 where frm_name = 'IMMLDR' and bt = 'PU') "
    Me = "insert into tmpprn1 " & _
        "select frm_name,code1, code2, bt, vchno,tran_date,doc_no,doc_date, naration, op_bal, bal_1, bal_2, run_bal,tran_type, totnetwgt, totpcs, color_desc, name, comp_nm, day_cr, prod_1, prod_2, sr_no, bt_disp, bal_11, bal_22, accname, tax_inv_no, tax_inv_date from tmpprn1_tmp  " & _
        "where frm_name = 'IMMLDR' "
    Me = "delete from tmpprn1_tmp"
    sSqlQuery = "select a.itemcode,a.name,a.op_st,b.pur_sal_rate,a.prate "
    sSqlQuery = "select a.itemcode,op_st from item a, ldr2 b "
End Sub

Private Sub DeleteRecord_7960a0()
    Dim rs_14 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_20 As String
    sVar_20 = " ((b.BT = 'PU' or b.BT = 'RE' or b.BT = 'CN' or b.BT = 'PR') and b.bt_disp = '') "
    mField_58 = "delete from tmpprn1 where frm_name = 'IMMLDR'"
    mField_58 = "select * from tmpprn1 " & "where frm_name = 'IMMLDR'"
    Set rs_48 = New ADODB.Recordset
    mField_58 = "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.tran_type,b.acc_code " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"
    Call OpenRecordset(mRsCheck, "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & _
        "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.tran_type,b.acc_code " & _
        "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & _
        "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & _
        Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no")
    mField_58 = "delete from tmpfifoitem"
    mField_58 = "select * from tmpfifoitem"
    Call OpenRecordset(rs_14, "select * from tmpfifoitem")
    mField_58 = "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select itemcode from tmpfifoitem)"
    Call OpenRecordset(rs_1c, "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & _
        "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & _
        "  and a.itemcode not in (select itemcode from tmpfifoitem)")
    Do
        mField_58 = "select * from tmpfifoitem " & "where itemcode = " & " " & _
            "order by format(vchdate,'yyyymmdd')"
        Set rs_14 = New ADODB.Recordset
    Loop
    sSqlQuery = "select a.itemcode,a.name,a.op_st, "
    sSqlQuery = "select a.itemcode,op_st from item a, ldr2 b "
End Sub

Private Sub QueryData_79a360()
    Dim sVar_44 As String
    Dim sVar_4c As String
    Dim sVar_54 As String
    mField_58 = "select a.*,b.name as INAME,b.unit_code,b.rate " & "from tmpprn1 a, item b " & _
        "where  a.code2 = b.itemcode " & "  and frm_name = 'IMMLDR' " & _
        "order by b.name,format(a.tran_date,'yyyymmdd')"
    Call OpenRecordset(mRsCheck, "select a.*,b.name as INAME,b.unit_code,b.rate " & _
        "from tmpprn1 a, item b " & "where  a.code2 = b.itemcode " & "  and frm_name = 'IMMLDR' " & _
        "order by b.name,format(a.tran_date,'yyyymmdd')")
    sVar_44 = 0x4fbcb8
    Call GetPrintSetup()
    mField_5c = 0x4fbcb8
    Do
        sVar_44 = "######0.000"
        Call Proc_00705fd0()
        sVar_4c = "#######0.00"
        Call Proc_00705fd0()
        sVar_54 = "#######0.00"
        Call Proc_00705fd0()
    Loop
    sVar_44 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_79b900()
    mField_58 = "Select * from item " & "where location >= '" & ctl_368.Text & "' " & "  and location <= '" & _
        ctl_37c.Text & "' " & "order by name"
    Call OpenRecordset(mRs, "Select * from item " & "where location >= '" & ctl_368.Text & "' " & _
        "  and location <= '" & ctl_37c.Text & "' " & "order by name")
    Do
        If Not mRs.EOF Then
            mRs.MoveNext
        End If
    Loop
End Sub
