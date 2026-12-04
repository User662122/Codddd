VERSION 5.00
Begin VB.Form frmColRep1
   Caption         =   "frmColRep1"
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_348
   End
End
Attribute VB_Name = "frmColRep1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmColRep1 (Forms/Reports_Registers_Stock_Tax/frmColRep1.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 16)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_5e As Variant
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
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_12abb40()
    Dim sVar_1f8 As String
    Dim sVar_34 As String
    Dim sVar_40 As String
    Dim vVar_1d8 As Variant
    Dim vVar_20 As Variant
    Dim vVar_f4 As Variant
    mField_6c = ""
    Do
        If ctl_33c.Value <> "Y" Then
            mField_6c = ctl_33c.Value & ", "
        End If
    Loop
    mField_6c = Trim(ctl_33c.Value & ", ")
    If Len(Trim(ctl_33c.Value & ", ")) > 1 Then
        mField_6c = Left(Trim(ctl_33c.Value & ", "), Len(Trim(ctl_33c.Value & ", ")))
    End If
    mField_60 = ""
    Do
        If 0x50557c <= 0x50557c Then
            If ctl_340.Value <> "Y" Then
                mField_60 = "'" & ctl_340.Value & "'"
                vVar_20 = ctl_340.Value
            End If
            mField_5e = ctl_340.Value
        End If
    Loop
    MsgBox "Selection Must Be Less Then 6", 64, "Message"
    mField_60 = Trim(mField_60)
    If Len(Trim(mField_60)) > 2 Then
        mField_60 = Left(Trim(mField_60), Len(Trim(mField_60)))
    End If
    Do
        If 8 <= 8 Then
            If ctl_344.Value <> "Y" Then
                mField_64 = "'" & Format(ctl_344.Value, "O") & "'"
            End If
        End If
    Loop
    mField_64 = Trim("'" & Format(ctl_344.Value, "O") & "'")
    If Len(Trim("'" & Format(ctl_344.Value, "O") & "'")) > 2 Then
        mField_64 = Left(Trim("'" & Format(ctl_344.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_344.Value, "O") & "'")))
    End If
    sVar_1f8 = gDefaultTranType
    If gDefaultTranType = "Sales" Then
    Else
        If gDefaultTranType = "Purchase" Then
        Else
            If gDefaultTranType = "Journal Voucher" Then
                Call Proc_0098d650()
            Else
                If gDefaultTranType = "Debit Note" Then
                    Do
                        Call Proc_0098e6e0()
                    Loop
                    If gDefaultTranType = "All Listing" Then
                        Call Proc_0098f690()
                    Else
                        If gDefaultTranType = "All CheckList" Then
                            Call Proc_00990e70()
                        Else
                            Call Proc_00992650()
                            MsgBox "Under Devlopment", 0
                        End If
                    End If
                End If
            End If
        End If
    End If
    CrystalReport_348.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_348.Value = gConStr
    CrystalReport_348.UserName = "admin"
    CrystalReport_348.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_348.ReportFileName = App.Path & "\Reports\ColReg.rpt"
    CrystalReport_348.ReportFileName = App.Path & "\Reports\ColRegParty.rpt"
    sVar_34 = "Party Wise "
    CrystalReport_348.Value = "CompName =  '" & gCompName & "'"
    CrystalReport_348.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_348.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_348.Value = "gbill =  " & CStr(mField_74)
    CrystalReport_348.Value = "gcst =  " & CStr(mField_7c)
    CrystalReport_348.Value = "gf1 =  " & CStr(mField_84)
    CrystalReport_348.Value = "gf2 =  " & CStr(mField_8c)
    CrystalReport_348.Value = "gf3 =  " & CStr(mField_94)
    CrystalReport_348.Value = "gf4 =  " & CStr(mField_9c)
    CrystalReport_348.Value = "gf5 =  " & CStr(mField_a4)
    CrystalReport_348.Value = "gf6 =  " & CStr(mField_ac)
    CrystalReport_348.Value = "gf7 =  " & CStr(mField_b4)
    CrystalReport_348.Value = "gf8 =  " & CStr(mField_bc)
    CrystalReport_348.Value = "gf9 =  " & CStr(mField_c4)
    CrystalReport_348.Value = "gf10 =  " & CStr(mField_cc)
    CrystalReport_348.Value = vVar_f4
    If "" <> Trim(mField_6c) Then
        Do
            If 3 <= vVar_1d8 Then
                mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = '" & App.Path & "'"
                CrystalReport_348.Value = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = '" & App.Path & "'"
            End If
            mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & Trim(Format(mField_d8, 0x51b0d4)) & _
                " = '" & ctl_340.Value & "'"
        Loop
    End If
    Do
        If 10 <= mRsCheck Then
            mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = '" & "'"
            CrystalReport_348.Value = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = '" & "'"
        End If
        mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & Trim(Format(mField_d8, 0x51b0d4)) & _
            " = '" & ctl_340.Value & "'"
        CrystalReport_348.Value = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & _
            Trim(Format(mField_d8, 0x51b0d4)) & " = '" & ctl_340.Value & "'"
    Loop
    mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_348.Value = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & " = 'OTHER'"
    mField_58 = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & Trim(Format(mField_d8, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_348.Value = 0x540044 & Trim(Format(mField_d8, 0x51b0d4)) & _
        Trim(Format(mField_d8, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_348.Value = "mcst = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_348.Value = "mitemdisp = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_348.Value = "mcstdisp = 0"
    If "" <> Trim(mField_6c) Then
        CrystalReport_348.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Do
            CrystalReport_348.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Loop
        CrystalReport_348.Value = "d0 = 1"
    End If
    sVar_40 = 0x5400c8
    Call Proc_007171b0()
    CrystalReport_348.Action = 1
    CrystalReport_348.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_348.Value = gConStr
    CrystalReport_348.UserName = "admin"
    CrystalReport_348.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_348.ReportFileName = App.Path & "\Reports\ColRegAcSum.rpt"
    CrystalReport_348.ReportFileName = App.Path & "\Reports\ColRegParty.rpt"
    sVar_34 = "Party Wise "
    CrystalReport_348.Value = "CompName =  '" & gCompName & "'"
    CrystalReport_348.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_348.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_348.Value = vVar_f4
    sVar_40 = 0x5400c8
    Call Proc_007171b0()
    CrystalReport_348.Action = 1
End Sub

Private Sub QueryData_12b0c80()
    Call Proc_00703b80()
    mField_58 = "select * from addr "
    Call OpenRecordset(mField_48, "select * from addr ")
    mField_58 = "select * from addons order by name"
    Call OpenRecordset(mSql, "select * from addons order by name")
    ctl_33c.WindowTitle = 0
    ctl_33c.Value = 0
    ctl_33c.Value = 3000
    ctl_33c.Value = 0
    Do
        If Not mSql.EOF Then
            ctl_33c.WindowTitle = ctl_33c.WindowTitle
            ctl_33c.Value = mSql!addons
            ctl_33c.Value = mSql!Name
            mSql.MoveNext
        End If
    Loop
    mField_58 = "select * from taxcode order by name"
    Call OpenRecordset(mRsAux, "select * from taxcode order by name")
    ctl_340.WindowTitle = 0
    ctl_340.Value = 800
    ctl_340.Value = 2600
    ctl_340.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_340.WindowTitle = ctl_340.WindowTitle
            ctl_340.Value = mRsAux!taxcode
            ctl_340.Value = mRsAux!Name
            mRsAux.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_12b47d0()
    Dim rs_58 As ADODB.Recordset
    Dim vVar_1ac As Variant
    Dim vVar_20c As Variant
    mField_64 = ""
    mField_68 = ""
    mField_5e = 1
    Do
        If ctl_344.Value <> "Y" Then
            mField_64 = "'" & Format(ctl_344.Value, "O") & "'"
            mField_68 = "(PTH.bt = '" & ctl_344.Value & "' and PTH.tran_type = '" & _
                Format(ctl_344.Value, "O") & "') or "
        End If
        mField_5e = 1
    Loop
    mField_64 = Trim("'" & Format(ctl_344.Value, "O") & "'")
    mField_68 = Trim("(PTH.bt = '" & ctl_344.Value & "' and PTH.tran_type = '" & Format(ctl_344.Value, "O") & _
        "') or ")
    If Len(Trim("'" & Format(ctl_344.Value, "O") & "'")) > 2 Then
        mField_64 = Left(Trim("'" & Format(ctl_344.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_344.Value, "O") & "'")))
    End If
    If Len(Trim("(PTH.bt = '" & ctl_344.Value & "' and PTH.tran_type = '" & Format(ctl_344.Value, "O") & "') or ")) > 2 Then
        mField_68 = 0x5053b4 & Left(Trim("(PTH.bt = '" & ctl_344.Value & "' and PTH.tran_type = '" & _
            Format(ctl_344.Value, "O") & "') or "), Len(Trim("(PTH.bt = '" & ctl_344.Value & _
            "' and PTH.tran_type = '" & Format(ctl_344.Value, "O") & "') or "))) & ")"
    End If
    Do
        If Me <= Me Then
            mField_5e = 1
        End If
    Loop
    If Left(Trim("'" & Format(ctl_344.Value, "O") & "'"), Len(Trim("'" & Format(ctl_344.Value, "O") & "'"))) = "" Then
        MsgBox "Invalid Selection", 64, "Message"
    End If
    If "" = Trim(mField_6c) Then
        mField_58 = "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and Tran_Type in (" & mField_64 & ") " & "  and addons = 999 " & "order by tran_type,vchno"
    Else
        mField_58 = "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & _
            "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & "where pthl.bt = '" & _
            IIf(0, "PU", "SL") & "' " & "  and pthl.Tran_Type in (" & mField_64 & ") " & _
            "  and pthl.addons in (" & mField_6c & ") " & "  and pthl.addons = addons.addons " & _
            "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name"
    End If
    Call OpenRecordset(mField_4c, "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & _
        "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & "where pthl.bt = '" & _
        IIf(0, "PU", "SL") & "' " & "  and pthl.Tran_Type in (" & mField_64 & ") " & _
        "  and pthl.addons in (" & mField_6c & ") " & "  and pthl.addons = addons.addons " & _
        "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name")
    mField_58 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & _
        "  and PTH.Bt = TRANTYPE.Bt " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & _
        "  and PTH.Tran_Type in (" & mField_64 & ") " & "  and PTH.TaxCode in (" & mField_60 & ") " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(vVar_1ac, "yyyymmdd") & "' and '" & _
        Format(vVar_20c, "yyyymmdd") & "' " & _
        "GROUP BY PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt " & _
        "PIVOT PTH.TaxCode"
    mField_58 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & _
        mField_68 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
        "  and PTH.Tran_Type = TRANTYPE.Tran_Type "
    If "" <> Trim(mField_60) Then
        mField_58 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
            "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & _
            "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & _
            mField_68 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
            "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.TaxCode in (" & mField_60 & ") "
    End If
    mField_58 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & _
        mField_68 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
        "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.TaxCode in (" & mField_60 & ") " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(Trim(mField_60), "yyyymmdd") & "' and '" & _
        Format("TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
        "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & _
        "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and PTH.Acc_Code in (" & gVar_18935b4, "yyyymmdd") & "' " & _
        "GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt " & _
        "PIVOT PTH.TaxCode"
    Set rs_58 = New ADODB.Recordset
    MsgBox "No Data For Inquiry", 64, "Message"
    mField_58 = "delete  from tmpcolreg"
    mField_58 = "select * from tmpcolreg"
    Call OpenRecordset(mRsTemp, "select * from tmpcolreg")
    Do
        mField_58 = "select acc_code from ptl " & "where id_no = '" & ctl_314 & "' " & "  and bt = '" & _
            IIf(0, "PU", "SL") & "'"
        Call OpenRecordset(mField_54, "select acc_code from ptl " & "where id_no = '" & ctl_314 & "' " & _
            "  and bt = '" & IIf(0, "PU", "SL") & "'")
    Loop
End Sub

Private Sub QueryData_12bb4b0()
    Dim rs_24 As ADODB.Recordset
    If gDefaultTranType = "CashBank" Then
        mField_58 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mField_44, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_344.WindowTitle = 1
        ctl_344.Value = "ALL CASH / BANK"
        Do
            If Not mField_44.EOF Then
                ctl_344.WindowTitle = ctl_344.WindowTitle
                ctl_344.Value = mField_44!Name
                ctl_344.Value = 0x4f66c0
                mField_44.MoveNext
            End If
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_58 = "Select * from trantype order by bt,name"
    Else
        mField_58 = "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"
        mField_58 = "Purchase" & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"
        mField_58 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_344.WindowTitle = 1
    ctl_344.Value = "ALL BOOK"
    ctl_344.WindowTitle = 1
    mField_70 = ""
    mField_5c = 1
    Do
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = rs_24!bt
        If "SL" = rs_24!bt Then
            ctl_344.Value = "SALES"
        End If
        If "PU" = rs_24!bt Then
            ctl_344.Value = "PURCHASE"
        End If
        If "RE" = rs_24!bt Then
            ctl_344.Value = "RECEIPT"
        End If
        If "PA" = rs_24!bt Then
            ctl_344.Value = "PAYMENT"
        End If
        If "JV" = rs_24!bt Then
            ctl_344.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_24!bt Then
            ctl_344.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_24!bt Then
            ctl_344.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_24!bt Then
            ctl_344.Value = "CASH/BANK"
        End If
        mField_70 = rs_24!bt
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = rs_24!bt
        ctl_344.Value = ("     " + rs_24!Name)
        ctl_344.Value = rs_24!tran_type
        ctl_344.WindowTitle = ctl_344.Value
        ctl_344.Value = rs_24!bt
        ctl_344.Value = ("     " + rs_24!Name)
        ctl_344.Value = rs_24!tran_type
        ctl_344.Value = rs_24!ShortName
        rs_24.MoveNext
        mField_5c = rs_24
    Loop
    ctl_344.Value = 0
    ctl_344.Value = 3400
    ctl_344.Value = 0
End Sub

Private Sub QueryData_12be540()
    Dim vVar_14 As Variant
    Dim vVar_18 As Variant
    If gDefaultTranType = "Purchase" Then
        mField_58 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
        mField_58 = "Select * from accmst " & _
            "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    Else
        mField_58 = vVar_18 & vVar_14 & _
            "  and (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & _
            "  and sys_flag <> 'Y' " & "order by name"
        mField_58 = "Select * from accmst " & _
            "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & _
            "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    End If
    Call OpenRecordset(mField_44, "Select * from accmst " & _
        "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name")
    ctl_338.WindowTitle = 0
    ctl_338.Value = 0
    ctl_338.Value = 3200
    ctl_338.Value = 0
    Do
        If Not mField_44.EOF Then
            ctl_338.WindowTitle = ctl_338.WindowTitle
            ctl_338.Value = mField_44!acc_code
            ctl_338.Value = mField_44!Name
            ctl_338.Value = ""
            mField_44.MoveNext
        End If
    Loop
End Sub
