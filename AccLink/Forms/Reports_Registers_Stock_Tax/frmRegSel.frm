VERSION 5.00
Begin VB.Form frmRegSel
   Caption         =   "frmRegSel"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin VB.CommandButton cmd_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin MSComctlLib.ListView lvw_334
   End
   Begin MSComctlLib.ListView lvw_344
   End
   Begin VB.CheckBox chk_358
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_360
   End
End
Attribute VB_Name = "frmRegSel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSel (Forms/Reports_Registers_Stock_Tax/frmRegSel.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 19)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_10c As Variant
Private mField_120 As Variant
Private mField_13c As Variant
Private mField_158 As Variant
Private mField_174 As Variant
Private mField_190 As Variant
Private mField_19c As Variant
Private mField_1a0 As Variant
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
Private mField_6e As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_82 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f2 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00fd7eb0(ByRef pArg1 As Variant)
    Dim sVar_120 As String
    Dim sVar_124 As String
    If pArg1 = 3 Then
        If Me < 0 Then
            mField_64 = ""
            Do
                mField_54.MoveFirst
                mField_64 = chk_358!catno & "'"
                mField_54.Filter = ""
            Loop
            If chk_358!catno & "'" <> "" Then
                MsgBox "ONLY DOS BASE, No Window print for CatagoryWise", 0
            End If
            mField_74 = ""
            mField_6e = 1
            Do
                If &H4F2FF8 <= &H4F2FF8 Then
                    If ctl_35c.Value <> "Y" Then
                        mField_74 = "'" & Format(ctl_35c.Value, "O") & "',"
                    End If
                End If
            Loop
        End If
        If gVar_18935ac = "" Then
            MsgBox "Please Select Book", 64, "Selection Pending"
        Else
            mField_74 = Left(mField_74, Len(mField_74))
            sVar_120 = mField_70
            If mField_70 = "Sales" Then
                Call Proc_00980050()
                Do
                    Call Proc_00980050()
                Loop
            Else
                If mField_70 = "Journal Voucher" Then
                    Call Proc_0098d650()
                Else
                    Call Proc_0098f690()
                    Call Proc_00990e70()
                    Call Proc_00992650()
                    Call Proc_0098c120()
                    Do
                        Call Proc_0098c120()
                        Do
                            MsgBox "Under Devlopment", 0
                            Do
                                Do
                                    Call Proc_00999cc0()
                                    Do
                                        sVar_124 = mField_70
                                    Loop
                                    If mField_70 = "Journal Voucher" Then
                                        Call Proc_0098d650()
                                    End If
                                Loop
                            Loop
                        Loop
                    Loop
                End If
            End If
            If mField_70 = "All Listing" Then
                Call Proc_0098f690()
            End If
            If mField_70 = "All CheckList" Then
                Call Proc_00990e70()
            End If
            If mField_70 = "CashBank" Then
                Call Proc_00992650()
            End If
            If mField_70 = "Payment" Then
                Call Proc_0098c120()
            End If
        End If
    End If
End Sub

Private Sub QueryData_fd9b30()
    Dim rs_18 As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Call Proc_00703b80()
    mField_70 = gDefaultTranType
    mField_8c = 65535
    mField_84 = 1
    If gDefaultTranType = "CashBank" Then
        mField_68 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(rs_18, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_35c.WindowTitle = 1
        ctl_35c.Value = "ALL CASH / BANK"
        Do
            If Not rs_18.EOF Then
                ctl_35c.WindowTitle = ctl_35c.WindowTitle
                ctl_35c.Value = rs_18!Name
                ctl_35c.Value = &H4F66C0
                rs_18.MoveNext
            End If
        Loop
    End If
    If &H505E90 = Left(gDefaultTranType, 3) Then
        mField_68 = "Select * from trantype order by bt,name"
    Else
        mField_68 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
    End If
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_35c.WindowTitle = 1
    ctl_35c.Value = "ALL BOOK"
    ctl_35c.WindowTitle = 1
    mField_6c = 1
    Do
        ctl_35c.WindowTitle = ctl_35c.WindowTitle
        ctl_35c.Value = rs_30!bt
        If "SL" = rs_30!bt Then
            ctl_35c.Value = "SALES"
        End If
        If "PU" = rs_30!bt Then
            ctl_35c.Value = "PURCHASE"
        End If
        If "RE" = rs_30!bt Then
            ctl_35c.Value = "RECEIPT"
        End If
        If "PA" = rs_30!bt Then
            ctl_35c.Value = "PAYMENT"
        End If
        If "JV" = rs_30!bt Then
            ctl_35c.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_30!bt Then
            ctl_35c.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_30!bt Then
            ctl_35c.Value = "DEBIT NOTE"
        End If
        If &H4F66C0 = rs_30!bt Then
            ctl_35c.Value = "CASH/BANK"
        End If
        ctl_35c.WindowTitle = ctl_35c.WindowTitle
        ctl_35c.Value = rs_30!bt
        ctl_35c.Value = ("     " + rs_30!Name)
        ctl_35c.WindowTitle = ctl_35c.Value
        ctl_35c.Value = rs_30!bt
        ctl_35c.Value = ("     " + rs_30!Name)
        ctl_35c.Value = rs_30!tran_type
        rs_30.MoveNext
        mField_6c = rs_30
    Loop
    ctl_35c.Value = 0
    ctl_35c.Value = 3525
    ctl_35c.Value = 0
    If gDefaultTranType = "Purchase" Then
        mField_68 = "Select * From CatMast order by Cat_Desc"
        Call OpenRecordset(mField_54, "Select * From CatMast order by Cat_Desc")
    End If
End Sub

Private Sub DeleteRecord_fdf150()
    Dim rs_40 As ADODB.Recordset
    If mField_64 = "" Then
        mField_68 = "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & _
            "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & _
            mField_74 & ") " & "  and format(a.VchDate,'yyyymmdd') between '" & _
            Format(ctl_340.Text, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
            "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Else
        mField_68 = "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & _
            "from Inf a, ptl b, Item as C, CatMast as D " & "where a.bt = '" & gVar_18935bc & "' " & _
            "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & _
            Format(ctl_340.Value, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
            "  and b.itemcode = c.ItemCode " & "  and c.CatNo = D.CatNo " & "  and D.CatNo in (" & mField_64 & _
            ")" & " order by format(a.vchdate,'yyyymmdd'),a.vchno"
    End If
    Set rs_40 = New ADODB.Recordset
    mField_68 = "select a.* " & "from pthl a, syssetupo b " & "where a.bt = '" & gVar_18935bc & "' " & _
        "  and a.tran_type in (" & mField_74 & ") " & _
        "  and format(a.addons,'00000') = format(b.value,'00000') " & "  and b.field_name = 'CENVATE' "
    Set rs_40 = New ADODB.Recordset
    mField_68 = "delete from tmppurreg"
    mField_68 = "select * from tmppurreg"
    Set rs_40 = New ADODB.Recordset
    Do
        mField_68 = "tran_type = '" & "' " & "  and id_no = '" & _
            "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & _
            "from Inf a, ptl b, Item as C, CatMast as D " & "where a.bt = '" & gVar_18935bc & "' " & _
            "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & "'"
    Loop
End Sub

Private Sub DeleteRecord_fe18f0()
    Dim rs_40 As ADODB.Recordset
    mField_68 = "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC " & _
        "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & _
        ") " & "  and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.line_no = 1 " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_40 = New ADODB.Recordset
    rs_40.Open "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC " & _
        "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & _
        ") " & "  and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.line_no = 1 " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_68 = "select a.* " & "from pthl a, syssetupo b " & "where a.bt = '" & gVar_18935bc & "' " & _
        "  and a.tran_type in (" & mField_74 & ") " & _
        "  and format(a.addons,'00000') = format(b.value,'00000') " & "  and b.field_name = 'CENVATE' "
    Set rs_40 = New ADODB.Recordset
    mField_68 = "delete from tmppurreg"
    mField_68 = "select * from tmppurreg"
    Set rs_40 = New ADODB.Recordset
    Do
        mField_68 = "tran_type = '" & "' " & "  and id_no = '" & _
            "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC " & _
            "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & _
            mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & "'"
    Loop
End Sub

Public Sub salpurreg_Cen()
    Dim sVar_24 As String
    sVar_24 = "'"
    Call Proc_007171b0()
End Sub

Public Sub salpurregSum_Cen()
    Dim sVar_60 As String
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_78 As String
    Dim sVar_80 As String
    Dim vVar_124 As Variant
    Dim vVar_164 As Variant
    Dim vVar_68 As Variant
    MsgBox "Do You Want To Display GROSS / ADD / LESS ?", 36, "Confirmation"
    If MsgBox "Do You Want To Display GROSS / ADD / LESS ?", 36, "Confirmation" <> 6 Then
        mField_8c = 65535
    End If
    mField_68 = "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & _
        "       c.shortName,d.name,e.name as name2,f.name as nameI, " & _
        "       b.goodamt,b.addamt,b.lessamt " & _
        "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & _
        "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode " & _
        "order by a.vchdate,a.vchno,c.shortname"
    Call OpenRecordset(mField_48, 0)
    mField_68 = "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'"
    Call OpenRecordset(mField_58, "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'")
    mField_68 = "select * from addr"
    Call OpenRecordset(mField_4c, "select * from addr")
    sVar_60 = "'"
    Call GetPrintSetup()
    mField_78 = "'"
    mField_82 = ctl_304.Text
    sVar_60 = 0
    Do
        mField_68 = "select * from infrem " & "where bt = '" & ctl_304.Text & "' " & "  and id_no = '" & _
            vVar_124 & "' " & "  and remcode = '" & vVar_164 & "' "
        Call OpenRecordset(mField_5c, 0)
        If 65535 <> 0 Then
            sVar_60 = "######0.00"
            Call Proc_00705fd0()
            sVar_68 = "####0.00"
            Call Proc_00705fd0()
            sVar_70 = "####0.00"
            Call Proc_00705fd0()
            sVar_78 = "#######0.00"
            Call Proc_00705fd0()
            sVar_80 = "####0.000"
            Call Proc_00705fd0()
        Else
            sVar_60 = "#######0.00"
            Call Proc_00705fd0()
        End If
        sVar_60 = 0
        Do
            If Left(0, 30) = 25 Then
                sVar_60 = "#####0.000"
                Call Proc_00705fd0()
                sVar_68 = "#####0.00"
                Call Proc_00705fd0()
                sVar_70 = "#######0.00"
                Call Proc_00705fd0()
                sVar_60 = 0
            End If
        Loop
        sVar_60 = 0
    Loop
    If 65535 <> 0 Then
        sVar_60 = "#####0.000"
        Call Proc_00705fd0()
        sVar_68 = "####0.00"
        Call Proc_00705fd0()
        sVar_70 = "####0.00"
        Call Proc_00705fd0()
        sVar_78 = "#######0.00"
        Call Proc_00705fd0()
        sVar_80 = "####0.000"
        Call Proc_00705fd0()
        sVar_60 = "######0.00"
        Call Proc_00705fd0()
        sVar_68 = "####0.00"
        Call Proc_00705fd0()
        sVar_70 = "####0.00"
        Call Proc_00705fd0()
        sVar_78 = "#######0.00"
        Call Proc_00705fd0()
        sVar_80 = "####0.000"
        Call Proc_00705fd0()
    Else
        sVar_60 = "#######0.00"
        Call Proc_00705fd0()
        sVar_60 = vVar_68
        Call Proc_00705fd0()
    End If
End Sub

Private Sub QueryData_fea560()
    Dim sVar_14 As String
    Dim sVar_18 As String
    Dim vVar_14 As Variant
    Dim vVar_18 As Variant
    Dim vVar_18c As Variant
    mField_68 = "select a.taxcode,d.name,sum(a.tran_amt) AS TRANAMT " & "from tmppurreg a, accmst d " & _
        "where a.acc_code = d.acc_code " & "group by a.taxcode,d.name"
    Call OpenRecordset(mField_48, "select a.taxcode,d.name,sum(a.tran_amt) AS TRANAMT " & _
        "from tmppurreg a, accmst d " & "where a.acc_code = d.acc_code " & "group by a.taxcode,d.name")
    mField_68 = "select * from taxcode"
    Call OpenRecordset(mSql, "select * from taxcode")
    mField_68 = "select * from addr"
    Call OpenRecordset(mField_4c, "select * from addr")
    sVar_14 = "'"
    Call GetPrintSetup()
    mField_78 = "'"
    mField_82 = ctl_304.Text
    sVar_14 = 0
    Do
        mField_94 = ctl_304.Text
        mField_ec = ""
        mField_ec = ctl_304.Text
        Do
            If ctl_304.Text = ctl_304.Text Then
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                sVar_14 = 0
            End If
        Loop
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
    Loop
    sVar_14 = "########0.00"
    Call Proc_00705fd0()
    mField_68 = "TRANSFORM Sum(a.tran_amt) AS TVALUE " & _
        "SELECT a.TaxCode, d.name, Sum(a.tran_amt) AS tran_amt " & "From TmpPurReg a,accmst d " & _
        "where a.acc_code = d.acc_code " & "GROUP BY a.TaxCode, d.name " & "PIVOT a.Acc_code2"
    Call OpenRecordset(mField_48, "TRANSFORM Sum(a.tran_amt) AS TVALUE " & _
        "SELECT a.TaxCode, d.name, Sum(a.tran_amt) AS tran_amt " & "From TmpPurReg a,accmst d " & _
        "where a.acc_code = d.acc_code " & "GROUP BY a.TaxCode, d.name " & "PIVOT a.Acc_code2")
    sVar_14 = "'"
    Call GetPrintSetup()
    mField_78 = "'"
    mField_82 = ctl_304.Text
    mField_6c = 1
    Do
        If ctl_304.Text <= 20 Then
            mField_6c = 20
        End If
    Loop
    mField_f0 = 34
    mField_90 = "TAX Name"
    mField_6c = 3
    Do
        If 3 <= vVar_18c Then
            Call Proc_00705520()
            mField_90 = mField_90
        End If
    Loop
    mField_90 = mField_90 & ctl_304.Text & " AMOUNT"
    Do
        If mField_48 = 0 Then
            mField_94 = ctl_304.Text
            mField_ec = ctl_304.Text
            mField_6c = 1
            Do
                If ctl_304.Text <= 20 Then
                    mField_6c = ctl_304.Text
                End If
            Loop
        End If
        Do
            If ctl_304.Text = ctl_304.Text Then
                mField_f0 = 37
                mField_6c = 3
                Do
                    If 3 <= mField_48 Then
                        sVar_18 = "########0.00"
                        Call Proc_00705fd0()
                    End If
                Loop
            End If
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
            mField_ec = ""
        Loop
        mField_f0 = 37
        mField_6c = 3
        Do
            If 3 <= vVar_18c Then
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                mField_f0 = mField_e0
                mField_6c = 3
            End If
        Loop
        Call Proc_00705fd0()
    Loop
    mField_f0 = 37
    mField_6c = 3
    Do
        If 3 <= prg_2fc Then
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
        End If
    Loop
    Do
        sVar_18 = vVar_14
        Call Proc_00705fd0()
        mField_68 = "TRANSFORM Sum(a.tran_amt) AS TVALUE " & "SELECT a.Acc_code2, d.name, Sum(a.tran_amt) AS tran_amt " & _
            "From TmpPurReg a,accmst d " & "where a.acc_code = d.acc_code " & _
            "GROUP BY a.Acc_code2, d.name " & "PIVOT a.TaxCode"
        Call OpenRecordset(mField_48, "TRANSFORM Sum(a.tran_amt) AS TVALUE " & "SELECT a.Acc_code2, d.name, Sum(a.tran_amt) AS tran_amt " & _
            "From TmpPurReg a,accmst d " & "where a.acc_code = d.acc_code " & _
            "GROUP BY a.Acc_code2, d.name " & "PIVOT a.TaxCode")
        sVar_14 = "'"
        Call GetPrintSetup()
        mField_78 = "'"
        mField_82 = ctl_304.Text
        mField_6c = 1
        Do
            If ctl_304.Text <= 20 Then
                mField_6c = 20
            End If
        Loop
        mField_f0 = 34
        mField_90 = "TAX Name"
        mField_90 = "A/c Name"
        mField_90 = "TAX Name"
        mField_6c = 3
        Do
            If 3 <= prg_2fc Then
                Call Proc_00705520()
                mField_90 = vVar_18
            End If
        Loop
        mField_90 = vVar_18 & prg_2fc & " AMOUNT"
        Do
            If mField_48 = 0 Then
                mField_94 = prg_2fc
                mField_ec = prg_2fc
                mField_6c = 1
                Do
                    If prg_2fc <= 20 Then
                        mField_6c = prg_2fc
                    End If
                Loop
            End If
            Do
                If prg_2fc = prg_2fc Then
                    mField_f0 = 37
                    mField_6c = 3
                    Do
                        If 3 <= prg_2fc Then
                            sVar_18 = "########0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                    sVar_14 = "########0.00"
                    Call Proc_00705fd0()
                    mField_ec = ""
                End If
            Loop
            mField_f0 = 37
            mField_6c = 3
            Do
                If 3 <= vVar_18c Then
                    sVar_14 = "########0.00"
                    Call Proc_00705fd0()
                    If 3 = 21 Then
                        mField_f0 = mField_e0
                        mField_6c = 3
                    End If
                End If
            Loop
            Call Proc_00705fd0()
        Loop
        mField_f0 = 37
        mField_6c = 3
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
    Loop
End Sub

Private Sub QueryData_feffa0()
    Dim sVar_38 As String
    Dim sVar_40 As String
    Me = "select a.vchno,a.vchdate,a.refno,a.refdate,a.bt,a.id_no,b.acc_code,a.naration," & _
        "       b.naration as EFFNaration,b.tran_amt,b.dbcr,c.name,d.shortname  " & _
        "from inf a, eff b, accmst c,trantype d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & _
        "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and b.tran_type in (" & mField_74 & _
        ") " & "  and a.VchDate >= cdate('" & Format(ctl_340.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_33c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = 'JV' " & _
        "order by a.vchdate,a.vchno,a.bt,a.id_no"
    Call OpenRecordset(mField_48, "select a.vchno,a.vchdate,a.refno,a.refdate,a.bt,a.id_no,b.acc_code,a.naration," & _
        "       b.naration as EFFNaration,b.tran_amt,b.dbcr,c.name,d.shortname  " & _
        "from inf a, eff b, accmst c,trantype d " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & _
        "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and b.tran_type in (" & mField_74 & _
        ") " & "  and a.VchDate >= cdate('" & Format(ctl_340.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_33c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = 'JV' " & _
        "order by a.vchdate,a.vchno,a.bt,a.id_no")
    sVar_38 = "'"
    Call GetPrintSetup()
    mField_78 = "'"
    mField_82 = ctl_304.Text
    Do
        If Not mField_48.EOF Then
            Call Proc_00705520()
            Do
                If mField_48!id_no = mField_48!id_no Then
                    If "C" = mField_48!dbcr Then
                        sVar_38 = "#######0.00"
                        Call Proc_00705fd0()
                    Else
                        sVar_38 = "#######0.00"
                        Call Proc_00705fd0()
                    End If
                End If
                mField_48.MoveNext
            Loop
        End If
    Loop
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    sVar_40 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_ff2520()
    Dim sVar_20 As String
    Dim vVar_104 As Variant
    Dim vVar_20 As Variant
    Dim vVar_24 As Variant
    Dim vVar_c4 As Variant
    mField_88 = ""
    MsgBox "With GVAT Amount In 2ed Line ?", 36, "Confermation"
    If MsgBox "With GVAT Amount In 2ed Line ?", 36, "Confermation" <> 6 Then
        mField_88 = "Y"
    End If
    sVar_20 = "'"
    Call GetPrintSetup()
    mField_78 = vVar_20
    mField_82 = ctl_304.Text
    Do
        If ctl_304.Text <= 20 Then
            mField_6c = mField_120
        End If
    Loop
    mField_68 = "select b.per,count(*),sum(b.amount) as amount " & "from tmppurreg a, pthl b, addons c " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & "group by b.per " & "Union " & _
        "select b.per,count(*),sum(b.amount) as amount " & "from tmppurreg a, ptll b, addons c " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & "group by b.per"
    Call OpenRecordset(mField_48, "select b.per,count(*),sum(b.amount) as amount " & _
        "from tmppurreg a, pthl b, addons c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & _
        "group by b.per " & "Union " & "select b.per,count(*),sum(b.amount) as amount " & _
        "from tmppurreg a, ptll b, addons c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
        "  and a.vchno = b.vchno " & "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & _
        "group by b.per")
    Do
        If Not mField_48.EOF Then
            mField_6c = mField_48!uom
            Do
                If mField_48!uom = mField_48!uom Then
                    mField_48.MoveNext
                End If
            Loop
        End If
    Loop
    mField_90 = "TAX Name      OTHER"
    mField_6c = 1
    mField_f0 = 21
    Do
        If 1 <= mField_90 Then
            sVar_20 = "#0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_90 = vVar_24
            mField_6c = 1
        End If
    Loop
    mField_90 = vVar_24 & "      AMOUNT"
    mField_68 = "select a.* " & "from pthl a, tmppurreg b,addons c  " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons = c.addons " & _
        "  and trim(c.name) = 'GVAT'"
    Call OpenRecordset(mRsCheck, "select a.* " & "from pthl a, tmppurreg b,addons c  " & _
        "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
        "  and a.addons = c.addons " & "  and trim(c.name) = 'GVAT'")
    mField_68 = "select a.* " & "from ptll a, tmppurreg b,addons c  " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons = c.addons " & _
        "  and trim(c.name) = 'GVAT'"
    Call OpenRecordset(mRsTemp, "select a.* " & "from ptll a, tmppurreg b,addons c  " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons = c.addons " & _
        "  and trim(c.name) = 'GVAT'")
    mField_68 = "select * from tmppurreg " & "order by taxcode"
    Call OpenRecordset(mField_48, "select * from tmppurreg " & "order by taxcode")
    Do
        Do
            mField_6c = 20
        Loop
        mField_94 = mField_48!uom
        Do
            mField_68 = "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & "' " & _
                "and vchno = '" & vVar_104 & "' "
            mField_6c = 1
            Do
                If Not (mField_48!uom = mField_48!uom) Then
                    mField_6c = 1
                End If
            Loop
            mField_68 = "select * from ptl " & "where bt = '" & mField_48!uom & "' " & "  and vchno = '" & _
                "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & "' " & _
                "  and tran_type = '" & "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & _
                "' " & "and vchno = '" & vVar_104 & "' "
            Call OpenRecordset(mField_44, "select * from ptl " & "where bt = '" & mField_48!uom & "' " & _
                "  and vchno = '" & "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & "' " & _
                "  and tran_type = '" & "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & _
                "' " & "and vchno = '" & vVar_104 & "' ")
            Do
                If Not mField_48.EOF Then
                    Do
                        If Not mField_48.EOF Then
                            If mField_48!uom = "select * from ptl " & "where bt = '" Then
                                If 0 <> mField_48!uom Then
                                    mField_6c = 1
                                    Do
                                        If Not (mField_48!uom = mField_48!uom) Then
                                            mField_6c = 1
                                        End If
                                    Loop
                                End If
                            End If
                        End If
                        mRsTemp.MoveNext
                    Loop
                End If
            Loop
        Loop
    Loop
    mField_98 = "   VAT =>"
    mField_68 = mField_48!uom
    mField_f0 = 10
    Do
        If mField_6c <= mField_48!uom Then
            sVar_20 = "######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_68 = mField_120
            sVar_20 = "######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_98 = mField_98
            If mField_6c = 21 Then
                If mField_6c = 21 Then
                    If mField_6c = 21 Then
                        If mField_6c = 21 Then
                            mField_f0 = mField_13c
                            mField_6c = 1
                        End If
                    End If
                End If
            End If
        End If
    Loop
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_98 = mField_98
    sVar_20 = "######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = mField_ac
    mField_98 = ""
    mField_68 = "TOTAL"
    mField_f0 = 10
    Do
        sVar_20 = "######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_68 = mField_c4
        sVar_20 = "######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_98 = mField_98
        If mField_6c = 21 Then
            mField_f0 = mField_6c
        End If
    Loop
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_68 = mField_ac
End Sub

Private Sub QueryData_ff5820()
    Dim sSqlQuery As String
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_78 As String
    Dim sVar_80 As String
    Dim sVar_88 As String
    Dim vVar_138 As Variant
    Dim vVar_178 As Variant
    Dim vVar_68 As Variant
    Dim vVar_e8 As Variant
    mField_68 = "select * from taxcode order by taxcode"
    Call OpenRecordset(mSql, "select * from taxcode order by taxcode")
    Do
        mField_174 = vVar_e8
    Loop
    mField_68 = "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & _
        "       c.shortName,d.name,e.name as name2,f.name as nameI, " & _
        "       b.goodamt,b.addamt,b.lessamt,b.refdate,c.name as nameTT " & _
        "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & _
        "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode "
    mField_68 = "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & _
        "       c.shortName,d.name,e.name as name2,f.name as nameI, " & _
        "       b.goodamt,b.addamt,b.lessamt,b.refdate,c.name as nameTT " & _
        "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & _
        "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode " & _
        "order by c.shortname,a.vchdate,a.vchno,c.shortname"
    Call OpenRecordset(mField_48, "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & _
        "       c.shortName,d.name,e.name as name2,f.name as nameI, " & _
        "       b.goodamt,b.addamt,b.lessamt,b.refdate,c.name as nameTT " & _
        "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & _
        "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode " & _
        "order by c.shortname,a.vchdate,a.vchno,c.shortname")
    mField_68 = "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'"
    Call OpenRecordset(mField_58, "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'")
    mField_68 = "select * from addr"
    Call OpenRecordset(mField_4c, "select * from addr")
    sVar_68 = "'"
    Call GetPrintSetup()
    mField_78 = vVar_68
    mField_82 = ctl_304.Text
    Do
        mField_19c = ctl_304.Text
        mField_1a0 = ctl_304.Text
        sVar_68 = 0
        Do
            mField_68 = "select * from infrem " & "where bt = '" & ctl_304.Text & "' " & "  and id_no = '" & _
                vVar_138 & "' " & "  and remcode = '" & vVar_178 & "' "
            Call OpenRecordset(mField_5c, "select * from infrem " & "where bt = '" & ctl_304.Text & "' " & _
                "  and id_no = '" & vVar_138 & "' " & "  and remcode = '" & vVar_178 & "' ")
            Do
                If ((0 + 0) + 15) = 0 Then
                    Call Proc_00719be0()
                    sVar_68 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_70 = "######0.00"
                    Call Proc_00705fd0()
                    sVar_78 = "######0.00"
                    Call Proc_00705fd0()
                    sVar_80 = "######0.00"
                    Call Proc_00705fd0()
                    sVar_88 = "#####0.00"
                    Call Proc_00705fd0()
                    Call Proc_00719be0()
                    sVar_68 = 0
                End If
            Loop
            sVar_68 = 0
        Loop
    Loop
    sVar_68 = "######0.00"
    Call Proc_00705fd0()
    sVar_70 = "#######0.00"
    Call Proc_00705fd0()
    sVar_68 = 0
    Do
        sVar_68 = "#######0.00"
        Call Proc_00705fd0()
        If mField_6c = 51 Then
            mField_80 = mField_190
            If mField_190 > 55 Then
                sVar_68 = 0
            End If
        End If
    Loop
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sSqlQuery = "order by c.shortname,b.refdate,b.refno,a.vchno,c.shortname"
End Sub
