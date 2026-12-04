VERSION 5.00
Begin VB.Form frmRegSelAgent
   Caption         =   "frmRegSelAgent"
   Begin MSComctlLib.ListView lvw_300
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin VB.CheckBox chk_334
   End
   Begin VB.CheckBox chk_33c
   End
   Begin Crystal.CrystalReport CrystalReport_344
   End
   Begin Crystal.CrystalReport CrystalReport_34c
   End
End
Attribute VB_Name = "frmRegSelAgent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelAgent (Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 17)
' =============================================================================

Private mField_100 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b581b0(ByRef pArg1 As Variant)
    Dim sVar_144 As String
    If pArg1 = 3 Then
        Do
            Do
                mField_78 = ""
                Do
                    mField_48.MoveFirst
                    mField_48.Filter = "Cat_Desc ='" & "'"
                    If Not mField_48.EOF Then
                        mField_78 = mField_48!catno & "'"
                    End If
                    mField_48.Filter = ""
                Loop
                mField_6c = ""
                mField_70 = ""
                mField_74 = ""
                mField_56 = 1
                Do
                    If &H4F2FF8 <= &H4F2FF8 Then
                        If ctl_340.Value <> "Y" Then
                            mField_6c = "({inf.bt} = '" & ctl_340.Value & "' and {inf.tran_type} = '" & _
                                ctl_340.Value & "') or "
                            mField_70 = "({tmppurreg.bt} = '" & ctl_340.Value & _
                                "' and {tmppurreg.tran_type} = '" & ctl_340.Value & "') or "
                            mField_74 = "(b.bt = '" & ctl_340.Value & "' and b.tran_type = '" & _
                                ctl_340.Value & "') or "
                        End If
                    End If
                Loop
                If "" = Trim(&H18935B0) Then
                    MsgBox "Pl. Select Book Type", 64, "Message"
                Else
                    mField_6c = &H5053B4 & Left(mField_6c, Len(mField_6c)) & ")"
                    mField_70 = &H5053B4 & Left(mField_70, Len(mField_70)) & ")"
                    mField_74 = &H5053B4 & Left(mField_74, Len(mField_74)) & ")"
                    If gVar_18935b4 = "" Then
                    Else
                        sVar_144 = mField_58
                        If mField_58 = "Sales" Then
                        Else
                            If mField_58 = "Purchase" Then
                                MsgBox "Under Devlopment", 0
                            End If
                        End If
                    End If
                End If
            Loop
        Loop
        Call Proc_00999cc0()
    End If
End Sub

Private Sub QueryData_b59dd0()
    Dim rs_34 As ADODB.Recordset
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Dim vVar_e4 As Variant
    Call Proc_00703b80()
    CrystalReport_344.Text = vVar_e4
    mField_58 = gDefaultTranType
    mField_7c = ""
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mSql = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
        Else
            mSql = vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "order by name"
        End If
        Call OpenRecordset(mRsAux, vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
        mSql = "select * from agentmst order by name"
        Call OpenRecordset(mRsAux, "select * from agentmst order by name")
    Else
    End If
    If gDefaultTranType = "CashBank" Then
        mSql = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_340.WindowTitle = 1
        ctl_340.Value = "ALL CASH / BANK"
        Do
            ctl_340.WindowTitle = ctl_340.WindowTitle
            ctl_340.Value = mRsAux!Name
            ctl_340.Value = &H4F66C0
            mRsAux.MoveNext
        Loop
    End If
    If &H505E90 = Left(gDefaultTranType, 3) Then
        mSql = "Select * from trantype order by bt,name"
    Else
        ctl_340.WindowTitle = ctl_340.WindowTitle
        mSql = "Select * from trantype " & "where (bt = '" & gVar_18935bc & "' or bt = '" & " " & _
            "order by bt,name"
    End If
    Set rs_34 = New ADODB.Recordset
    rs_34.Open "Select * from trantype " & "where (bt = '" & gVar_18935bc & "' or bt = '" & " " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_340.WindowTitle = 1
    ctl_340.Value = "ALL BOOK"
    ctl_340.WindowTitle = 1
    mField_54 = 1
    Do
        ctl_340.WindowTitle = ctl_340.WindowTitle
        ctl_340.Value = rs_34!bt
        If "SL" = rs_34!bt Then
            ctl_340.Value = "SALES"
        End If
        If "PU" = rs_34!bt Then
            ctl_340.Value = "PURCHASE"
        End If
        If "RE" = rs_34!bt Then
            ctl_340.Value = "RECEIPT"
        End If
        If "PA" = rs_34!bt Then
            ctl_340.Value = "PAYMENT"
        End If
        If "JV" = rs_34!bt Then
            ctl_340.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_34!bt Then
            ctl_340.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_34!bt Then
            ctl_340.Value = "DEBIT NOTE"
        End If
        If &H4F66C0 = rs_34!bt Then
            ctl_340.Value = "CASH/BANK"
        End If
        ctl_340.WindowTitle = ctl_340.WindowTitle
        ctl_340.Value = rs_34!bt
        ctl_340.Value = ("     " + rs_34!Name)
        ctl_340.WindowTitle = ctl_340.Value
        ctl_340.Value = rs_34!bt
        ctl_340.Value = ("     " + rs_34!Name)
        ctl_340.Value = rs_34!tran_type
        rs_34.MoveNext
        mField_54 = rs_34
    Loop
    ctl_340.Value = 0
    ctl_340.Value = 3525
    ctl_340.Value = 0
    mSql = "select * from addons " & "order by disp_sr,name"
    Call OpenRecordset(mField_44, "select * from addons " & "order by disp_sr,name")
    ctl_338.WindowTitle = 0
    ctl_338.Value = 0
    ctl_338.Value = 3000
    ctl_338.Value = 0
    ctl_338.WindowTitle = ctl_338.WindowTitle
    ctl_338.Value = CStr(0)
    ctl_338.Value = "Goods Amt"
    ctl_338.Value = "GoodsAmt"
    Do
        If Not mField_44.EOF Then
            ctl_338.WindowTitle = ctl_338.WindowTitle
            ctl_338.Value = mField_44!addons
            ctl_338.Value = mField_44!Name
            ctl_338.Value = mField_44!FieldName
            mField_44.MoveNext
        End If
    Loop
    ctl_338.WindowTitle = ctl_338.Value
    ctl_338.Value = CStr(0)
    ctl_338.Value = "Net Amt"
    ctl_338.Value = "netamt"
    mSql = "Select * From CatMast order by Cat_Desc"
    Call OpenRecordset(mField_48, "Select * From CatMast order by Cat_Desc")
End Sub

Private Sub PrintReport_b5fe40(ByRef pArg1 As Variant)
    Dim sVar_20 As String
    Dim vVar_bc As Variant
    CrystalReport_34c.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_34c.Value = gConStr
    CrystalReport_34c.UserName = "admin"
    CrystalReport_34c.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_34c.ReportFileName = App.Path & "\Reports\SalePurRegagent_sum.rpt"
    CrystalReport_34c.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_34c.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_34c.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    If pArg1 = "Purchase" Then
        CrystalReport_34c.SelectionFormula = mField_70 & " and {AgentMst.AgentCode} in [" & gVar_18935b4 & _
            &H523E38 & " and {tmppurreg.VchDate} in date(" & Format(ctl_348.Text, "yyyy,m,d") & _
            ") to date (" & Format(CrystalReport_344.Text, "yyyy,m,d") & ") "
        CrystalReport_34c.Value = "PorS = 'PU'"
    Else
        CrystalReport_34c.SelectionFormula = mField_70 & " and {AgentMst.AgentCode} in [" & gVar_18935b4 & _
            &H523E38 & " and {tmppurreg.VchDate} in date(" & Format(ctl_348.Value, "yyyy,m,d") & _
            ") to date (" & Format(CrystalReport_344.Text, "yyyy,m,d") & ") "
        CrystalReport_34c.Value = "PorS = 'SL'"
    End If
    CrystalReport_34c.Value = vVar_bc
    CrystalReport_34c.Value = "mitemdisp = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_34c.Value = "mper = " & CStr(Val(cbo_31c.Text))
    sVar_20 = "'"
    Call Proc_007171b0()
    CrystalReport_34c.Action = 1
End Sub

Private Sub Proc_00b61c90()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mRsAux.RecordCount > 0 Then
        mRsAux.MoveFirst
    End If
    Do
        If Not mRsAux.EOF Then
            mRsAux.MoveNext
        End If
    Loop
    If mRsAux.RecordCount <> 35602 Then
    Else
        MsgBox CStr(mRsAux.RecordCount) & vVar_24, 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelAgent", "Proc_00b61c90", Err.Number, Err.Description)
End Sub

Private Sub QueryData_b627e0()
    Dim sVar_48 As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim sVar_58 As String
    Dim sVar_5c As String
    Dim vVar_54 As Variant
    Me = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") "
    If mField_78 <> "" Then
        mSql = mSql & "  and D.CatNo in (" & mField_78 & ")"
    End If
    mSql = mSql & "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"
    Call OpenRecordset(mRsCheck, mSql & "  and D.CatNo in (" & mField_78 & ")" & _
        "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno")
    sVar_48 = "'"
    Call GetPrintSetup()
    mField_60 = "'"
    sVar_48 = 0
    Do
        Do
            sVar_48 = "#######0.00"
            Call Proc_00705fd0()
            sVar_48 = 0
            Do
                If "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname " & "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " = 35 Then
                    sVar_48 = "#####0.000"
                    Call Proc_00705fd0()
                    sVar_50 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_48 = "#####0.000"
                    Call Proc_00705fd0()
                    sVar_50 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_48 = 0
                End If
            Loop
            sVar_48 = 0
        Loop
        sVar_48 = "####0.000"
        Call Proc_00705fd0()
        sVar_50 = "#######0.00"
        Call Proc_00705fd0()
        sVar_50 = "#######0.00"
        Call Proc_00705fd0()
        sVar_48 = "####0.000"
        Call Proc_00705fd0()
        sVar_50 = "#######0.00"
        Call Proc_00705fd0()
        sVar_5c = "#######0.00"
        Call Proc_00705fd0()
    Loop
    sVar_48 = "####0.000"
    Call Proc_00705fd0()
    sVar_54 = "#######0.00"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    sVar_58 = vVar_54
    Call Proc_00705fd0()
    sVar_50 = "#######0.00"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_b662b0()
    Dim sVar_60 As String
    Dim sVar_68 As String
    Dim sVar_6c As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim vVar_60 As Variant
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") "
    If mField_78 <> "" Then
        mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
            "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type " & _
            "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & _
            "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & _
            "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
            "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & _
            "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & _
            "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & _
            "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")"
    End If
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"
    Call OpenRecordset(mRsCheck, "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno")
    sVar_60 = "'"
    Call GetPrintSetup()
    mField_60 = vVar_60
    sVar_60 = 0
    Do
        Do
            mSql = "select * from QueryAddonPthlPTH " & "where bt = '" & ctl_348.Text & "' " & _
                "  and tran_type = '" & _
                ((0 And ctl_348.Text = ctl_348.Text) And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & _
                "' " & "  and vchno = '" & CrystalReport_344.Text & "'"
            Call OpenRecordset(mField_4c, "select * from QueryAddonPthlPTH " & "where bt = '" & ctl_348.Text & _
                "' " & "  and tran_type = '" & _
                ((0 And ctl_348.Text = ctl_348.Text) And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & _
                "' " & "  and vchno = '" & CrystalReport_344.Text & "'")
        Loop
        sVar_60 = "#######0.00"
        Call Proc_00705fd0()
        sVar_60 = 0
        Do
            If ((0 And ctl_348.Text = ctl_348.Text) And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) = 50 Then
                sVar_60 = "#####0.000"
                Call Proc_00705fd0()
                sVar_68 = "#######0.00"
                Call Proc_00705fd0()
                sVar_70 = "#######0.00"
                Call Proc_00705fd0()
                sVar_60 = 0
            End If
        Loop
        If mField_68 > 60 Then
            sVar_60 = 0
        End If
    Loop
    sVar_60 = "####0.000"
    Call Proc_00705fd0()
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sVar_60 = "####0.000"
    Call Proc_00705fd0()
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sVar_74 = "#######0.00"
    Call Proc_00705fd0()
    sVar_60 = "####0.000"
    Call Proc_00705fd0()
    sVar_6c = "#######0.00"
    Call Proc_00705fd0()
    sVar_74 = "#######0.00"
    Call Proc_00705fd0()
    sVar_70 = vVar_60
    Call Proc_00705fd0()
    sVar_68 = "#######0.00"
    Call Proc_00705fd0()
    sVar_74 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub DeleteRecord_b6bb00()
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") "
    If mField_78 <> "" Then
        mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
            "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
            "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & _
            "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & _
            "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
            "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & _
            "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & _
            "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & _
            "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")"
    End If
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"
    Call OpenRecordset(mRsCheck, "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno")
    mSql = "delete from tmppurreg"
    mSql = "select * from tmppurreg"
    Call OpenRecordset(mRsTemp, "select * from tmppurreg")
    Do
        Do
            mSql = "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & "  and tran_type = '" & _
                ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & _
                "  and vchno = '" & CrystalReport_344.Text & "'"
            Call OpenRecordset(mField_4c, "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & _
                "  and tran_type = '" & _
                ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & _
                "  and vchno = '" & CrystalReport_344.Text & "'")
        Loop
    Loop
End Sub

Private Sub DeleteRecord_b6fc70()
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") "
    If mField_78 <> "" Then
        mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
            "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
            "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & _
            "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & _
            "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
            "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & _
            "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & _
            "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & _
            "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")"
    End If
    mSql = "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"
    Call OpenRecordset(mRsCheck, "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & _
        "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & _
        "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & _
        "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & _
        "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & _
        Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & _
        Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & _
        "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno")
    mSql = "delete from tmppurreg"
    mSql = "select * from tmppurreg"
    Call OpenRecordset(mRsTemp, "select * from tmppurreg")
    Do
        Do
            mSql = "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & "  and tran_type = '" & _
                ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & _
                "  and vchno = '" & CrystalReport_344.Text & "'"
            Call OpenRecordset(mField_4c, "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & _
                "  and tran_type = '" & _
                ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & _
                "  and vchno = '" & CrystalReport_344.Text & "'")
        Loop
    Loop
End Sub
