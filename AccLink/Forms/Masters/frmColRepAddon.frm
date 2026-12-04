VERSION 5.00
Begin VB.Form frmColRepAddon
   Caption         =   "frmColRepAddon"
   Begin MSFlexGridLib.MSFlexGrid msf_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ProgressBar prg_314
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin MSComctlLib.ProgressBar prg_348
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmColRepAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmColRepAddon (Forms/Masters/frmColRepAddon.frm)
' SQL/ADO Procs : 19 (Total Procedures in Binary: 30)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_120 As Variant
Private mField_128 As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_144 As Variant
Private mField_160 As Variant
Private mField_17c As Variant
Private mField_180 As Variant
Private mField_198 As Variant
Private mField_1b4 As Variant
Private mField_1d0 As Variant
Private mField_1ec As Variant
Private mField_208 As Variant
Private mField_224 As Variant
Private mField_240 As Variant
Private mField_25c As Variant
Private mField_278 As Variant
Private mField_29c As Variant
Private mField_2c0 As Variant
Private mField_2e4 As Variant
Private mField_308 As Variant
Private mField_30c As Variant
Private mField_310 As Variant
Private mField_314 As Variant
Private mField_318 As Variant
Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7a As Variant
Private mField_7c As Variant
Private mField_7e As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a6 As Variant
Private mField_ac As Variant
Private mField_b8 As Variant
Private mField_c0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_01361200(ByRef pArg1 As Variant)
    Dim sSqlQuery As String
    Dim vVar_3c As Variant
    Dim vVar_5c As Variant
    Dim vVar_9c As Variant
    If pArg1 = 3 Then
        If gVar_18935b4 = "" Then
        Else
            Do
                If 0x4f16a0 <= 0x4f16a0 Then
                    If vVar_3c <> "Y" Then
                        mField_80 = vVar_3c & vVar_3c & "'"
                    End If
                End If
            Loop
        End If
        mField_80 = vVar_3c
        If Len(vVar_3c) > 2 Then
            mField_80 = vVar_3c
        End If
        Do
            If 1 <= 50 Then
                If vVar_3c <> "Y" Then
                    mField_84 = vVar_9c
                    mField_b8 = vVar_9c
                    mField_d4 = vVar_5c
                End If
            End If
        Loop
    End If
    mField_84 = vVar_3c
    If Len(vVar_3c) > 2 Then
        mField_84 = vVar_3c
    End If
    If vVar_3c = "" Then
        MsgBox "Please Select Book Type", 64, "Message"
    Else
        If pArg1 > 2 Then
            If pArg1 = 3 Then
                MsgBox "New List ?", 36, "Confirmation"
                Call Proc_00999cc0()
            End If
        End If
    End If
    sSqlQuery = "Please Select Party Name"
End Sub

Private Sub AddRecord_1362d50()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mField_70 = "select * from addr "
    Call OpenRecordset(mRsTemp, "select * from addr ")
    mField_70 = "select * from statecodemst "
    Call OpenRecordset(mField_6c, "select * from statecodemst ")
    mField_70 = "select * from control"
    Call OpenRecordset(mField_60, "select * from control")
    mField_60.MoveFirst
    mField_60.Find "prog_name = 'VAT" & mField_30c & "'"
    If mField_60.EOF = -1 Then
        mField_60.AddNew
        mField_60!prog_name = 0x565c9c & mField_30c
        mField_60!no_1 = 2
        mField_60.Update
        mField_60.Requery
        mField_60.Find "prog_name = 'VAT" & mField_30c & "'"
    End If
    mField_314 = mField_60!no_1
    mField_70 = "select * from addons " & "order by disp_sr,name"
    Call OpenRecordset(mField_5c, "select * from addons " & "order by disp_sr,name")
    ctl_368.WindowTitle = 0
    ctl_368.Value = 0
    ctl_368.Value = 3000
    ctl_368.Value = 0
    ctl_368.WindowTitle = ctl_368.WindowTitle
    ctl_368.Value = CStr(0)
    ctl_368.Value = "Goods Amt"
    ctl_368.Value = "GoodsAmt"
    Do
        If Not mField_5c.EOF Then
            ctl_368.WindowTitle = ctl_368.WindowTitle
            ctl_368.Value = mField_5c!addons
            ctl_368.Value = rsTemp!Name
            ctl_368.Value = rsTemp!FieldName
            mField_5c.MoveNext
        End If
    Loop
    ctl_368.WindowTitle = ctl_368.Value
    ctl_368.Value = CStr(0)
    ctl_368.Value = "Net Amt"
    ctl_368.Value = "netamt"
    mField_70 = "select * from taxcode order by name"
    Call OpenRecordset(mRsAux, 0)
    ctl_36c.WindowTitle = 0
    ctl_36c.Value = 800
    ctl_36c.Value = 2600
    ctl_36c.Value = 0
    Do
        Do
            If Not mField_5c.EOF Then
                ctl_36c.WindowTitle = ctl_36c.WindowTitle
                ctl_36c.Value = CStr(0)
                ctl_36c.Value = mRsAux!Name
            End If
        Loop
    Loop
    mField_70 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_20 = New ADODB.Recordset
End Sub

Private Sub AddRecord_1368130()
    mField_60.MoveFirst
    mField_60.Find "prog_name = 'VAT" & mField_30c & "'"
    If mField_60.EOF = -1 Then
        mField_60.AddNew
        mField_60!prog_name = 0x565c9c & mField_30c
        mField_60!no_1 = 2
        mField_60.Update
        mField_60.Requery
        mField_60.Find "prog_name = 'VAT" & mField_30c & "'"
    End If
    mField_314 = mField_60!no_1
End Sub

Private Sub QueryData_1368a80()
    Dim rs_24 As ADODB.Recordset
    If gDefaultTranType = "Purchase" Then
        mField_30c = "PU"
    Else
        If gDefaultTranType = "Sales" Then
            mField_30c = "SL"
        Else
            If gDefaultTranType = "Journal Voucher" Then
                mField_30c = "JV"
            Else
                If gDefaultTranType = "Debit Note" Then
                    mField_30c = "CN"
                Else
                    If gDefaultTranType = "Credit Note" Then
                        mField_30c = "DN"
                    Else
                    End If
                End If
            End If
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_70 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsCheck, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_370.WindowTitle = 1
        ctl_370.Value = "ALL CASH / BANK"
        Do
            If Not mRsCheck.EOF Then
                ctl_370.WindowTitle = ctl_370.WindowTitle
                ctl_370.Value = mRsCheck!Name
                ctl_370.Value = 0x4f66c0
                mRsCheck.MoveNext
            End If
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_70 = "Select * from trantype order by bt,name"
    Else
        mField_70 = "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & "DN" & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_370.WindowTitle = 1
    ctl_370.Value = "ALL BOOK"
    ctl_370.WindowTitle = 1
    mField_90 = ""
    mField_78 = 1
    Do
        ctl_370.WindowTitle = ctl_370.WindowTitle
        ctl_370.Value = rs_24!bt
        If "SL" = rs_24!bt Then
            ctl_370.Value = "SALES"
        End If
        If "PU" = rs_24!bt Then
            ctl_370.Value = "PURCHASE"
        End If
        If "RE" = rs_24!bt Then
            ctl_370.Value = "RECEIPT"
        End If
        If "PA" = rs_24!bt Then
            ctl_370.Value = "PAYMENT"
        End If
        If "JV" = rs_24!bt Then
            ctl_370.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_24!bt Then
            ctl_370.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_24!bt Then
            ctl_370.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_24!bt Then
            ctl_370.Value = "CASH/BANK"
        End If
        mField_90 = rs_24!bt
        ctl_370.WindowTitle = ctl_370.WindowTitle
        ctl_370.Value = rs_24!bt
        ctl_370.Value = ("     " + rs_24!Name)
        ctl_370.Value = rs_24!tran_type
        ctl_370.WindowTitle = ctl_370.Value
        ctl_370.Value = rs_24!bt
        ctl_370.Value = ("     " + rs_24!Name)
        ctl_370.Value = rs_24!tran_type
        ctl_370.Value = rs_24!ShortName
        rs_24.MoveNext
        mField_78 = rs_24
    Loop
    ctl_370.Value = 0
    ctl_370.Value = 3400
    ctl_370.Value = 0
End Sub

Private Sub QueryData_136ba80()
    mField_70 = "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mRsCheck, "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name")
    ctl_364.WindowTitle = 0
    ctl_364.Value = 0
    ctl_364.Value = 3200
    ctl_364.Value = 0
    Do
        If Not mRsCheck.EOF Then
            ctl_364.WindowTitle = ctl_364.WindowTitle
            ctl_364.Value = mRsCheck!acc_code
            ctl_364.Value = mRsCheck!Name
            ctl_364.Value = ""
            mRsCheck.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_136c1e0()
    Dim rs_dc As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_ac As String
    Dim sVar_b0 As String
    Dim sVar_b4 As String
    Dim sVar_bc As String
    Dim sVar_c4 As String
    Dim vVar_110 As Variant
    Dim vVar_120 As Variant
    Dim vVar_44 As Variant
    MsgBox "Display GODDS Amt. AS GROSS AMT ?", 36, "Confirmation"
    mField_70 = "select a.*,b.name,c.name as TNAME " & _
        "from QuerAddonPthlPTHCrossTab a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name,c.name as TNAME " & _
            "from QuerAddonPthlPTHCrossTab a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
            "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
            Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & _
            ") "
    End If
    mField_70 = "select a.*,b.name,c.name as TNAME " & _
        "from QuerAddonPthlPTHCrossTab a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_dc = New ADODB.Recordset
    rs_dc.Open "select a.*,b.name,c.name as TNAME " & _
        "from QuerAddonPthlPTHCrossTab a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_ac = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        If 2 <= 2 Then
            If ctl_368.Value <> "Y" Then
                mField_94 = 1
                Do
                    If 1 <= rs_dc Then
                        If -1144 = 0 Then
                            mField_94 = 1
                        End If
                    End If
                Loop
            End If
        End If
    Loop
    mField_7e = 1
    mField_9c = "SR.  BILL-NO    Date      Party Name"
    Do
        If rs_dc!rs_dc <= rs_dc!rs_dc Then
            If ctl_368.Value <> "Y" Then
                mField_94 = 1
                Do
                    If 1 <= rs_dc Then
                        If -1152 = 0 Then
                            mField_94 = 1
                        End If
                    End If
                Loop
            End If
            If -1152 <> 0 Then
                If -1 <> 0 Then
                    Call Proc_0070c930()
                    Call Proc_00705520()
                    mField_9c = vVar_44
                Else
                    Call Proc_0070c930()
                    Call Proc_00705520()
                    mField_9c = vVar_44
                End If
            End If
        End If
    Loop
    mField_9c = UCase(vVar_44)
    mField_7a = UCase(vVar_44)
    Do
        If 1 <> 1 Then
            If rs_dc!tname <> rs_dc!tname Then
                If 1 <> 0 Then
                    mField_78 = 1
                    Do
                        If 1 <= vVar_110 Then
                            sVar_ac = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                End If
            Else
                mField_78 = 1
                Do
                    If 1 <= rs_dc!tname Then
                        sVar_ac = "#####0.00"
                        Call Proc_00705fd0()
                    End If
                Loop
            End If
        End If
        mField_78 = 1
        If -1 <> 0 Then
            mField_78 = 1
        End If
        mField_78 = 1
        Do
            If 1 <= vVar_120 Then
                If "GOODSAMT" = UCase(0) Then
                    If 1 <> 0 Then
                        sVar_b0 = "#####0.00"
                        Call Proc_00705fd0()
                    End If
                Else
                    If 1 <> 0 Then
                        sVar_b0 = "#####0.00"
                        Call Proc_00705fd0()
                    End If
                End If
            End If
        Loop
        If 1 <> 0 Then
            If 1 <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & _
                    lvw_320!acc_code & "' " & "  and a.tran_type = '" & rs_dc!Name & "' " & _
                    "  and a.vchno = '" & "yyyymmdd" & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no"
                Set rs_dc = New ADODB.Recordset
                rs_dc.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & _
                    lvw_320!acc_code & "' " & "  and a.tran_type = '" & rs_dc!Name & "' " & _
                    "  and a.vchno = '" & "yyyymmdd" & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If 1 = 0 Then
                            sVar_ac = "####0"
                            Call Proc_00705fd0()
                            sVar_b4 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_bc = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_c4 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_dc.MoveNext
    Loop
    If 1 <> 1 Then
        If 1 <> 0 Then
            mField_78 = 1
            Do
                If 1 <= vVar_110 Then
                    sVar_ac = "#####0.00"
                    Call Proc_00705fd0()
                End If
            Loop
        End If
    Else
        mField_78 = 1
        Do
            If 1 <= rs_dc!tname Then
                sVar_ac = "#####0.00"
                Call Proc_00705fd0()
            End If
        Loop
    End If
    mField_78 = 1
    Do
        If 1 <= vVar_120 Then
            sVar_ac = "#####0.00"
            Call Proc_00705fd0()
        End If
    Loop
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub Proc_01372250()
    mField_70 = ""
    If Len(mField_9c) > 80 Then
        mField_70 = ctl_350.Value
    End If
    mField_a4 = mField_9c
    mField_a4 = lvw_328
End Sub

Private Sub QueryData_1373020()
    Dim rs_140 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_100 As String
    Dim sVar_104 As String
    Dim sVar_108 As String
    Dim sVar_110 As String
    Dim sVar_118 As String
    Dim sVar_120 As String
    Dim sVar_f8 As String
    Dim sVar_fc As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_140 = New ADODB.Recordset
    rs_140.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_140 = New ADODB.Recordset
    rs_140.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_140 = New ADODB.Recordset
    rs_140.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_f8 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    mField_9c = "          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL"
    mField_a0 = "                                                                                  ADD 1%              ADD 2.5%"
    mField_9c = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    mField_7a = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    Do
        mField_7c = rs_140!tname
        rs_140.Filter = ""
        mField_70 = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "' and " & "(name = 'ADDVAT' or name = 'ADDTAX')"
        rs_140.Filter = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "' and " & "(name = 'ADDVAT' or name = 'ADDTAX')"
        rs_140.Filter = ""
        mField_70 = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"
        rs_140.Filter = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"
        mField_70 = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "'"
        rs_140.Filter = ""
        rs_140.Filter = "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & _
            "tran_type = '" & rs_140!tran_type & "'"
        If rs_140!Name = "GVAT" Then
            If 0x40290000 = 0x40100000 Then
                If rs_140.EOF Then
                    sVar_fc = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_104 = "#####0.00"
                    Call Proc_00705fd0()
                Else
                    mField_78 = 1
                End If
            End If
        End If
        If 0x40290000 = 0x40290000 Then
            If rs_140.EOF Then
                sVar_fc = "#####0.00"
                Call Proc_00705fd0()
                sVar_104 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If rs_140!Name = 0x540e5c Then
            If rs_140.EOF Then
                sVar_fc = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If rs_140.EOF Then
            sVar_fc = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
        End If
        If rs_140.EOF Then
            If rs_140.EOF <> 1 Then
                mRsTemp.MoveFirst
            End If
            If 0x40290000 = 0x40100000 Then
                sVar_f8 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If 0x40290000 = 0x40290000 Then
                sVar_f8 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_140.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_140!bt & _
                    "' " & "  and a.tran_type = '" & rs_140!tran_type & "' " & "  and a.vchno = '" & _
                    rs_140!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_140 = New ADODB.Recordset
                rs_140.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_140!bt & _
                    "' " & "  and a.tran_type = '" & rs_140!tran_type & "' " & "  and a.vchno = '" & _
                    rs_140!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_140.EOF Then
                            sVar_f8 = "####0"
                            Call Proc_00705fd0()
                            sVar_100 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_108 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_110 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_140.MoveNext
    Loop
    If rs_140.EOF Then
        sVar_f8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_100 = "#####0.00"
        Call Proc_00705fd0()
        sVar_108 = "#####0.00"
        Call Proc_00705fd0()
        sVar_110 = "#####0.00"
        Call Proc_00705fd0()
        sVar_118 = "#####0.00"
        Call Proc_00705fd0()
        sVar_120 = "#####0.00"
        Call Proc_00705fd0()
        sVar_f8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_100 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If mField_b8 <> "" Then
                sVar_f8 = "#####0.00"
                Call Proc_00705fd0()
                sVar_100 = "#####0.00"
                Call Proc_00705fd0()
                sVar_108 = "#####0.00"
                Call Proc_00705fd0()
                sVar_110 = "#####0.00"
                Call Proc_00705fd0()
                sVar_118 = "#####0.00"
                Call Proc_00705fd0()
                sVar_120 = "#####0.00"
                Call Proc_00705fd0()
                If 1 = 50 Then
                    If 1 = 50 Then
                        If 1 = 50 Then
                            If 1 = 50 Then
                                mField_a4 = mField_f0
                                mField_78 = mField_10c
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        sVar_f8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_100 = "#####0.00"
        Call Proc_00705fd0()
        sVar_108 = "#####0.00"
        Call Proc_00705fd0()
        sVar_110 = "#####0.00"
        Call Proc_00705fd0()
        sVar_118 = "#####0.00"
        Call Proc_00705fd0()
        sVar_120 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_137bcd0()
    Dim rs_188 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_158 As String
    Dim sVar_15c As String
    Dim sVar_160 As String
    Dim sVar_164 As String
    Dim sVar_168 As String
    Dim sVar_16c As String
    Dim sVar_170 As String
    mField_70 = "select * from taxcode"
    Set rs_188 = New ADODB.Recordset
    rs_188.Open "select * from taxcode", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
            "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
            "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & _
            Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & _
            ") "
    End If
    mField_70 = "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & " "
    Set rs_188 = New ADODB.Recordset
    rs_188.Open "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & _
        " ", gCon, adOpenDynamic, adLockOptimistic
    sVar_158 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        mField_78 = mField_2c0
    Loop
    mField_78 = 1
    Do
        If 1 <= 50 Then
            mField_78 = mField_208
        End If
    Loop
    mField_9c = "Date      BILL-NO   Party Name                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%    NET 15%    VAT 15%   TAX-FREE    NET AMT"
    mField_9c = "Date      BILL-NO   Party Name                     "
    mField_70 = ""
    Do
        If mField_78 <= 2 Then
            Call Proc_0070c930()
            mField_70 = Trim(mField_80) & " " & Format(ctl_350.Value, "yyyymmdd") & " " & _
                "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
                "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
                "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
                "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & _
                "' and '" & " "
        End If
    Loop
    If 1 <> 1 Then
        Call Proc_0070c930()
        mField_70 = Trim(mField_80) & " " & Format(ctl_350.Value, "yyyymmdd") & " " & _
            "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
            "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & _
            "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & _
            " " & "'" & " "
    End If
    mField_9c = "Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Value, "yyyymmdd") & " " & _
        "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT"
    mField_9c = UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Value, "yyyymmdd") & " " & _
        "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT")
    mField_7a = UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Value, "yyyymmdd") & " " & _
        "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & _
        "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & _
        mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT")
    Do
        If rs_188.RecordCount > 0 Then
            rs_188.MoveFirst
        End If
        mField_7c = rs_188!tname
        If 0x40100000 = 0x40100000 Then
            If rs_188.EOF Then
                sVar_15c = "#####0.00"
                Call Proc_00705fd0()
                sVar_164 = "#####0.00"
                Call Proc_00705fd0()
                sVar_16c = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If rs_188.EOF <> 1 Then
            mField_78 = lvw_308
        End If
        If 0x40100000 = 0x40290000 Then
            If rs_188.EOF Then
                sVar_15c = "#####0.00"
                Call Proc_00705fd0()
                sVar_164 = "#####0.00"
                Call Proc_00705fd0()
                sVar_16c = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If rs_188.EOF <> 1 Then
            mField_78 = lvw_308
        End If
        If rs_188!vat_per = 0 Then
            If 0x40100000 = 0x402e0000 Then
                If rs_188.EOF Then
                    sVar_15c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_164 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_16c = "#####0.00"
                    Call Proc_00705fd0()
                Else
                    mField_78 = 1
                End If
            End If
        End If
        If rs_188.EOF <> 1 Then
            mField_78 = lvw_308
        End If
        If rs_188.EOF Then
            sVar_15c = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
        End If
        If rs_188.EOF <> 1 Then
            mField_78 = lvw_308
        End If
        If rs_188.EOF Then
            sVar_15c = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
        End If
        If rs_188.EOF Then
            If rs_188.EOF <> 1 Then
                mRsTemp.MoveFirst
            End If
            If rs_188.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_188!bt & _
                    "' " & "  and a.tran_type = '" & rs_188!tran_type & "' " & "  and a.vchno = '" & _
                    rs_188!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_188 = New ADODB.Recordset
                rs_188.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_188!bt & _
                    "' " & "  and a.tran_type = '" & rs_188!tran_type & "' " & "  and a.vchno = '" & _
                    rs_188!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_188.EOF Then
                            sVar_158 = "####0"
                            Call Proc_00705fd0()
                            sVar_160 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_168 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_170 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_188.MoveNext
    Loop
    If rs_188.EOF Then
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
        End If
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If mField_b8 <> "" Then
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                sVar_158 = "#####0.00"
                Call Proc_00705fd0()
                mField_a4 = mField_f0
            End If
            mField_78 = mField_10c
        Loop
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
            sVar_160 = "#####0.00"
            Call Proc_00705fd0()
            sVar_168 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_188.EOF <> 1 Then
            sVar_158 = "#####0.00"
            Call Proc_00705fd0()
        End If
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
    End If
    mField_78 = 4
    Do
        If ctl_73c <= 12 Then
            If ctl_73c = 12 Then
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                sVar_158 = "#####0.00"
                Call Proc_00705fd0()
            End If
        End If
    Loop
    mField_78 = 1
    Do
        If 1 <= 3 Then
            If 1 = 12 Then
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_160 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_168 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_188.EOF <> 1 Then
                    sVar_158 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                sVar_158 = "#####0.00"
                Call Proc_00705fd0()
            End If
        End If
    Loop
    If rs_188.EOF <> 1 Then
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
        sVar_160 = "#####0.00"
        Call Proc_00705fd0()
        sVar_168 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_188.EOF <> 1 Then
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
        sVar_160 = "#####0.00"
        Call Proc_00705fd0()
        sVar_168 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_188.EOF <> 1 Then
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
        sVar_160 = "#####0.00"
        Call Proc_00705fd0()
        sVar_168 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_188.EOF <> 1 Then
        sVar_158 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sVar_158 = "#####0.00"
    Call Proc_00705fd0()
    sSqlQuery = "select distinct c.name as TNAME,a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME "
End Sub

Private Sub QueryData_1388490()
    Dim rs_174 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_12c As String
    Dim sVar_130 As String
    Dim sVar_134 As String
    Dim sVar_13c As String
    Dim sVar_144 As String
    Dim sVar_14c As String
    Dim sVar_154 As String
    Dim sVar_44 As String
    Dim sVar_c0 As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_174 = New ADODB.Recordset
    rs_174.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_174 = New ADODB.Recordset
    rs_174.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_174 = New ADODB.Recordset
    rs_174.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_12c = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        mField_78 = 1
    Loop
    mField_9c = "Date     BILL-NO    Party Name                     Item Category       NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL"
    mField_9c = "          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL"
    mField_9c = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    mField_7a = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    Do
        If rs_174.EOF <> 1 Then
            If rs_174.EOF Then
                If rs_174!tname <> rs_174!tname Then
                    If rs_174.EOF <> 1 Then
                        If rs_174.EOF Then
                            If rs_174!taxcode <> rs_174!tname Then
                                mRsAux.MoveFirst
                                mRsAux.Find "taxcode = '" & rs_174!taxcode & "'"
                            End If
                        End If
                    End If
                End If
            End If
        End If
        sVar_c0 = " "
        sVar_44 = " "
        rs_174.Filter = ""
        mField_70 = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' and " & "(name = 'ADDVAT')"
        rs_174.Filter = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' and " & "(name = 'ADDVAT')"
        rs_174.Filter = ""
        mField_70 = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' and " & "name = 'GVAT'"
        rs_174.Filter = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' and " & "name = 'GVAT'"
        If Not rs_174.EOF Then
            Do
                If Not rs_174.EOF Then
                    rs_174.MoveNext
                End If
            Loop
        End If
        rsTemp.MoveFirst
        mField_70 = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' "
        rs_174.Filter = ""
        rs_174.Filter = "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & _
            "tran_type = '" & rs_174!tran_type & "' "
        If Val(rs_174!uom) = 0 Then
            If rs_174.EOF Then
                sVar_12c = "#####0.00"
                Call Proc_00705fd0()
                sVar_134 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_174!bt & rs_174!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
        If Val(rs_174!uom) = 0 Then
            If rs_174.EOF Then
                sVar_12c = "#####0.00"
                Call Proc_00705fd0()
                sVar_134 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_174!bt & rs_174!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
        If rs_174.EOF Then
            sVar_130 = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_174!bt & rs_174!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_174.EOF Then
            sVar_130 = "#####0.00"
            Call Proc_00705fd0()
            If rs_174.EOF <> 1 Then
                mRsTemp.MoveFirst
            End If
            If Val(rs_174!uom) = 0 Then
                sVar_12c = "#####0.00"
                Call Proc_00705fd0()
            End If
            If Val(rs_174!uom) = 0 Then
                sVar_12c = "#####0.00"
                Call Proc_00705fd0()
            End If
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_174!bt & rs_174!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_174.EOF Then
            If rs_174.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_174!bt & _
                    "' " & "  and a.tran_type = '" & rs_174!tran_type & "' " & "  and a.vchno = '" & _
                    rs_174!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_174 = New ADODB.Recordset
                rs_174.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_174!bt & _
                    "' " & "  and a.tran_type = '" & rs_174!tran_type & "' " & "  and a.vchno = '" & _
                    rs_174!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_174.EOF Then
                            sVar_12c = "####0"
                            Call Proc_00705fd0()
                            sVar_134 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_13c = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_144 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_174.MoveNext
    Loop
    If rs_174.EOF Then
        sVar_12c = "#####0.00"
        Call Proc_00705fd0()
        sVar_134 = "#####0.00"
        Call Proc_00705fd0()
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
        sVar_14c = "#####0.00"
        Call Proc_00705fd0()
        sVar_154 = "#####0.00"
        Call Proc_00705fd0()
        sVar_12c = "#####0.00"
        Call Proc_00705fd0()
        sVar_134 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If "#####0.00" <= 50 Then
                If mField_b8 <> "" Then
                    sVar_12c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_134 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_13c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_144 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_14c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_154 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_12c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_134 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_13c = "#####0.00"
                    Call Proc_00705fd0()
                    If 1 = 50 Then
                        If 1 = 50 Then
                            If 1 = 50 Then
                                mField_a4 = mField_f0
                                mField_78 = 1
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        sVar_12c = "#####0.00"
        Call Proc_00705fd0()
        sVar_134 = "#####0.00"
        Call Proc_00705fd0()
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
        sVar_14c = "#####0.00"
        Call Proc_00705fd0()
        sVar_154 = "#####0.00"
        Call Proc_00705fd0()
        sVar_12c = "#####0.00"
        Call Proc_00705fd0()
        sVar_134 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_13928c0()
    Dim rs_128 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_100 As String
    Dim sVar_c8 As String
    Dim sVar_cc As String
    Dim sVar_d0 As String
    Dim sVar_d4 As String
    Dim sVar_d8 As String
    Dim sVar_e0 As String
    Dim sVar_e8 As String
    Dim sVar_f0 As String
    Dim sVar_f8 As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_128 = New ADODB.Recordset
    rs_128.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0) "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0) " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0) " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_128 = New ADODB.Recordset
    rs_128.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0) " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_128 = New ADODB.Recordset
    rs_128.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_c8 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    mField_9c = "          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%     NET 15%    VAT 15%  TAX FREE GRAND TOTAL"
    mField_9c = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%     NET 15%    VAT 15%  TAX FREE GRAND TOTAL")
    mField_7a = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%     NET 15%    VAT 15%  TAX FREE GRAND TOTAL")
    Do
        mField_7c = rs_128!tname
        rs_128.Filter = ""
        mField_70 = "bt = '" & rs_128!bt & "' and " & "vchno = '" & rs_128!VchNo & "' and " & _
            "tran_type = '" & rs_128!tran_type & "'"
        rs_128.Filter = "bt = '" & rs_128!bt & "' and " & "vchno = '" & rs_128!VchNo & "' and " & _
            "tran_type = '" & rs_128!tran_type & "'"
        rs_128.Filter = ""
        rs_128.Filter = "bt = '" & rs_128!bt & "' and " & "vchno = '" & rs_128!VchNo & "' and " & _
            "tran_type = '" & rs_128!tran_type & "'"
        If 0x40290000 = 0x40100000 Then
            If rs_128.EOF Then
                sVar_cc = "#####0.00"
                Call Proc_00705fd0()
                sVar_d4 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If 0x40290000 = 0x40290000 Then
            If rs_128.EOF Then
                sVar_cc = "#####0.00"
                Call Proc_00705fd0()
                sVar_d4 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If 0x40290000 = 0x402e0000 Then
            If rs_128.EOF Then
                sVar_cc = "#####0.00"
                Call Proc_00705fd0()
                sVar_d4 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
            End If
        End If
        If rs_128.EOF Then
            sVar_cc = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
        End If
        If rs_128.EOF Then
            sVar_cc = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
        End If
        If rs_128.EOF Then
            If rs_128.EOF <> 1 Then
                mRsTemp.MoveFirst
                mRsTemp.Find "acc_code = '" & rs_128!acc_code & "'"
            End If
            If mRsTemp.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_128!bt & _
                    "' " & "  and a.tran_type = '" & rs_128!tran_type & "' " & "  and a.vchno = '" & _
                    rs_128!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_128 = New ADODB.Recordset
                rs_128.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_128!bt & _
                    "' " & "  and a.tran_type = '" & rs_128!tran_type & "' " & "  and a.vchno = '" & _
                    rs_128!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_128.EOF Then
                            sVar_c8 = "####0"
                            Call Proc_00705fd0()
                            sVar_d0 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_d8 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_e0 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_128.MoveNext
    Loop
    If rs_128.EOF Then
        sVar_c8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_d0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_d8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_e0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_e8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_f0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_f8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_100 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If 68 <= 50 Then
                If mField_b8 <> "" Then
                    sVar_c8 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_d0 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_d8 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_e0 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_e8 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_f0 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_f8 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_100 = "#####0.00"
                    Call Proc_00705fd0()
                    If 1 = 50 Then
                        If 1 = 50 Then
                            If 1 = 50 Then
                                mField_a4 = mField_f0
                                mField_78 = mField_10c
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        sVar_c8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_d0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_d8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_e0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_e8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_f0 = "#####0.00"
        Call Proc_00705fd0()
        sVar_f8 = "#####0.00"
        Call Proc_00705fd0()
        sVar_100 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_139b230()
    Dim rs_250 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_220 As String
    Dim sVar_224 As String
    Dim sVar_228 As String
    Dim sVar_22c As String
    Dim sVar_230 As String
    Dim sVar_234 As String
    Dim sVar_238 As String
    Dim sVar_c8 As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_250 = New ADODB.Recordset
    rs_250.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_250 = New ADODB.Recordset
    rs_250.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_250 = New ADODB.Recordset
    rs_250.Open "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_220 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        mField_78 = 1
    Loop
    mField_9c = "Date      BILL-NO   Party Name                     "
    mField_70 = ""
    Do
        If mField_78 <= 2 Then
            Call Proc_0070c930()
            mField_70 = Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & _
                "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
                mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
                gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
                Format(ctl_350.Text, "yyyymmdd") & "' and '" & " "
            mField_78 = 1
        End If
    Loop
    If 1 <> 1 Then
        Call Proc_0070c930()
        mField_70 = Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & _
            "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " "
    End If
    mField_9c = "Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT"
    mField_9c = UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT")
    mField_7a = UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "   NET AMT")
    If 1 <> 1 Then
        sVar_c8 = 0x567bfc
    End If
    Do
        If rs_250.EOF <> 1 Then
            If rs_250.EOF Then
                If rs_250!tname <> 0x567bfc Then
                    If rs_250.EOF <> 1 Then
                        If rs_250.EOF Then
                            If rs_250!taxcode <> rs_250!tname Then
                                sVar_220 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_228 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_230 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_220 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_228 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_230 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_220 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_228 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_230 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_220 = "#####0.00"
                                Call Proc_00705fd0()
                                sVar_220 = "#####0.00"
                                Call Proc_00705fd0()
                                mRsAux.MoveFirst
                                mRsAux.Find "taxcode = '" & rs_250!taxcode & "'"
                            End If
                        End If
                    End If
                End If
            End If
        End If
        rs_250.Filter = ""
        mField_70 = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "' and " & "name = 'ADDVAT'"
        rs_250.Filter = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "' and " & "name = 'ADDVAT'"
        rs_250.Filter = ""
        mField_70 = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"
        rs_250.Filter = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"
        mField_7c = rs_250!tname
        mField_70 = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "'"
        rs_250.Filter = ""
        rs_250.Filter = "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & _
            "tran_type = '" & rs_250!tran_type & "'"
        If 0x40290000 = 0x40100000 Then
            If rs_250.EOF Then
                If rs_250.EOF <> 1 Then
                    sVar_224 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_22c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_234 = "#####0.00"
                    Call Proc_00705fd0()
                    mField_78 = 1
                    Do
                        If 1 <= 50 Then
                            If Not (mField_b8 = rs_250!bt & rs_250!tran_type) Then
                                mField_78 = 1
                            End If
                        End If
                    Loop
                End If
            End If
        End If
        If 0x40290000 = 0x40290000 Then
            If rs_250.EOF Then
                If rs_250.EOF <> 1 Then
                    sVar_224 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_22c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_234 = "#####0.00"
                    Call Proc_00705fd0()
                    mField_78 = 1
                    Do
                        If 1 <= 50 Then
                            If Not (mField_b8 = rs_250!bt & rs_250!tran_type) Then
                                mField_78 = 1
                            End If
                        End If
                    Loop
                End If
            End If
        End If
        If 0x40290000 = 0x402e0000 Then
            If rs_250.EOF Then
                If rs_250.EOF <> 1 Then
                    sVar_224 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_22c = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_234 = "#####0.00"
                    Call Proc_00705fd0()
                    mField_78 = 1
                    Do
                        If 1 <= 50 Then
                            If Not (mField_b8 = rs_250!bt & rs_250!tran_type) Then
                                mField_78 = 1
                            End If
                        End If
                    Loop
                End If
            End If
        End If
        If rs_250.EOF Then
            If rs_250.EOF <> 1 Then
                sVar_224 = "#####0.00"
                Call Proc_00705fd0()
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_250!bt & rs_250!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
        If rs_250.EOF Then
            sVar_224 = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_250!bt & rs_250!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_250.EOF Then
            If rs_250.EOF <> 1 Then
                mRsTemp.MoveFirst
                mRsTemp.Find "acc_code = '" & rs_250!acc_code & "'"
            End If
            If mRsTemp.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_250!bt & _
                    "' " & "  and a.tran_type = '" & rs_250!tran_type & "' " & "  and a.vchno = '" & _
                    rs_250!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_250 = New ADODB.Recordset
                rs_250.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_250!bt & _
                    "' " & "  and a.tran_type = '" & rs_250!tran_type & "' " & "  and a.vchno = '" & _
                    rs_250!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_250.EOF Then
                            sVar_220 = "####0"
                            Call Proc_00705fd0()
                            sVar_228 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_230 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_238 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_250.MoveNext
    Loop
    If rs_250.EOF Then
        If rs_250.EOF <> 1 Then
            If rs_250.EOF <> 1 Then
                sVar_220 = "#####0.00"
                Call Proc_00705fd0()
                sVar_228 = "#####0.00"
                Call Proc_00705fd0()
                sVar_230 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_250.EOF <> 1 Then
                sVar_220 = "#####0.00"
                Call Proc_00705fd0()
                sVar_228 = "#####0.00"
                Call Proc_00705fd0()
                sVar_230 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_250.EOF <> 1 Then
                sVar_220 = "#####0.00"
                Call Proc_00705fd0()
                sVar_228 = "#####0.00"
                Call Proc_00705fd0()
                sVar_230 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_250.EOF <> 1 Then
                sVar_220 = "#####0.00"
                Call Proc_00705fd0()
            End If
            sVar_220 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_250.EOF <> 1 Then
            sVar_220 = "#####0.00"
            Call Proc_00705fd0()
            sVar_228 = "#####0.00"
            Call Proc_00705fd0()
            sVar_230 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_250.EOF <> 1 Then
            sVar_220 = "#####0.00"
            Call Proc_00705fd0()
            sVar_228 = "#####0.00"
            Call Proc_00705fd0()
            sVar_230 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_250.EOF <> 1 Then
            sVar_220 = "#####0.00"
            Call Proc_00705fd0()
            sVar_228 = "#####0.00"
            Call Proc_00705fd0()
            sVar_230 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_250.EOF <> 1 Then
            sVar_220 = "#####0.00"
            Call Proc_00705fd0()
        End If
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If mField_b8 <> "" Then
                If rs_250.EOF <> 1 Then
                    sVar_220 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_228 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_230 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_250.EOF <> 1 Then
                    sVar_220 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_228 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_230 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_250.EOF <> 1 Then
                    sVar_220 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_228 = "#####0.00"
                    Call Proc_00705fd0()
                    sVar_230 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                If rs_250.EOF <> 1 Then
                    sVar_220 = "#####0.00"
                    Call Proc_00705fd0()
                End If
                sVar_220 = "#####0.00"
                Call Proc_00705fd0()
                If 1 = 50 Then
                    If 1 = 50 Then
                        If 1 = 50 Then
                            If 1 = 50 Then
                                mField_a4 = mField_f0
                                mField_78 = 1
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
        sVar_228 = "#####0.00"
        Call Proc_00705fd0()
        sVar_230 = "#####0.00"
        Call Proc_00705fd0()
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
        sVar_228 = "#####0.00"
        Call Proc_00705fd0()
        sVar_230 = "#####0.00"
        Call Proc_00705fd0()
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
        sVar_228 = "#####0.00"
        Call Proc_00705fd0()
        sVar_230 = "#####0.00"
        Call Proc_00705fd0()
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
        sVar_220 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_13aa600()
    Dim rs_190 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_13c As String
    Dim sVar_140 As String
    Dim sVar_144 As String
    Dim sVar_14c As String
    Dim sVar_154 As String
    Dim sVar_15c As String
    Dim sVar_164 As String
    Dim sVar_16c As String
    Dim sVar_44 As String
    Dim sVar_c8 As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_190 = New ADODB.Recordset
    rs_190.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_190 = New ADODB.Recordset
    rs_190.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_190 = New ADODB.Recordset
    rs_190.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_13c = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        mField_78 = 1
    Loop
    If mField_30c = "PU" Then
        mField_9c = "Date     BILL-NO    Party Name                     Item Category       NET 4%     VAT 4%  NET 12.5%  VAT 12.5%      O.G.S GRAND TOTAL"
    Else
    End If
    mField_9c = "Date     BILL-NO    Party Name                     Item Category       NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL"
    mField_9c = "          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL"
    mField_9c = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    mField_7a = UCase("          TYPE                                                         NET 4%     VAT 4%  NET 12.5%  VAT 12.5%   TAX FREE GRAND TOTAL")
    Do
        If rs_190.EOF <> 1 Then
            If rs_190.EOF Then
                If rs_190!tname <> rs_190!tname Then
                    If rs_190.EOF <> 1 Then
                        If rs_190.EOF Then
                            If rs_190!taxcode <> rs_190!tname Then
                                mRsAux.MoveFirst
                                mRsAux.Find "taxcode = '" & rs_190!taxcode & "'"
                            End If
                        End If
                    End If
                End If
            End If
        End If
        sVar_c8 = " "
        sVar_44 = " "
        rs_190.Filter = ""
        mField_70 = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'ADDVAT')"
        rs_190.Filter = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'ADDVAT')"
        rs_190.Filter = ""
        mField_70 = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'CST')"
        rs_190.Filter = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'CST')"
        rs_190.Filter = ""
        mField_70 = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "name = 'GVAT'"
        rs_190.Filter = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' and " & "name = 'GVAT'"
        If Not rs_190.EOF Then
            Do
                If Not rs_190.EOF Then
                    rs_190.MoveNext
                End If
            Loop
        End If
        rsTemp.MoveFirst
        mField_70 = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' "
        rs_190.Filter = ""
        rs_190.Filter = "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & _
            "tran_type = '" & rs_190!tran_type & "' "
        If Val(rs_190!uom) = 0 Then
            If rs_190.EOF Then
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
                sVar_144 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_190!bt & rs_190!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
        If Val(rs_190!uom) = 0 Then
            If rs_190.EOF Then
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
                sVar_144 = "#####0.00"
                Call Proc_00705fd0()
            Else
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_190!bt & rs_190!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
        If rs_190.EOF Then
            sVar_140 = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_190!bt & rs_190!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_190.EOF Then
            sVar_140 = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_190!bt & rs_190!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_190.EOF Then
            sVar_140 = "#####0.00"
            Call Proc_00705fd0()
            If rs_190.EOF <> 1 Then
                mRsTemp.MoveFirst
            End If
            If Val(rs_190!uom) = 0 Then
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
            End If
            If Val(rs_190!uom) = 0 Then
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
            End If
            sVar_13c = "#####0.00"
            Call Proc_00705fd0()
        Else
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_190!bt & rs_190!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
        If rs_190.EOF Then
            If rs_190.EOF <> 1 Then
                mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_190!bt & _
                    "' " & "  and a.tran_type = '" & rs_190!tran_type & "' " & "  and a.vchno = '" & _
                    rs_190!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
                Set rs_190 = New ADODB.Recordset
                rs_190.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_190!bt & _
                    "' " & "  and a.tran_type = '" & rs_190!tran_type & "' " & "  and a.vchno = '" & _
                    rs_190!VchNo & "' " & "  and a.itemcode = b.itemcode " & _
                    "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
                Do
                    Do
                        If Not rs_190.EOF Then
                            sVar_13c = "####0"
                            Call Proc_00705fd0()
                            sVar_144 = "#######0.000"
                            Call Proc_00705fd0()
                            sVar_14c = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_154 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                    Loop
                Loop
            End If
        End If
        rs_190.MoveNext
    Loop
    If rs_190.EOF Then
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
        sVar_14c = "#####0.00"
        Call Proc_00705fd0()
        sVar_154 = "#####0.00"
        Call Proc_00705fd0()
        sVar_15c = "#####0.00"
        Call Proc_00705fd0()
        sVar_164 = "#####0.00"
        Call Proc_00705fd0()
        sVar_16c = "#####0.00"
        Call Proc_00705fd0()
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
        sVar_14c = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If mField_b8 <> "" Then
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
                sVar_144 = "#####0.00"
                Call Proc_00705fd0()
                sVar_14c = "#####0.00"
                Call Proc_00705fd0()
                sVar_154 = "#####0.00"
                Call Proc_00705fd0()
                sVar_15c = "#####0.00"
                Call Proc_00705fd0()
                sVar_164 = "#####0.00"
                Call Proc_00705fd0()
                sVar_13c = "#####0.00"
                Call Proc_00705fd0()
                sVar_144 = "#####0.00"
                Call Proc_00705fd0()
                sVar_14c = "#####0.00"
                Call Proc_00705fd0()
                If 1 = 50 Then
                    If 1 = 50 Then
                        If 1 = 50 Then
                            If 1 = 50 Then
                                mField_a4 = mField_f0
                                mField_78 = 1
                            End If
                        End If
                    End If
                End If
            End If
        Loop
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
        sVar_14c = "#####0.00"
        Call Proc_00705fd0()
        sVar_154 = "#####0.00"
        Call Proc_00705fd0()
        sVar_15c = "#####0.00"
        Call Proc_00705fd0()
        sVar_164 = "#####0.00"
        Call Proc_00705fd0()
        sVar_13c = "#####0.00"
        Call Proc_00705fd0()
        sVar_144 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_13b5d90()
    Dim rs_280 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_250 As String
    Dim sVar_254 As String
    Dim sVar_258 As String
    Dim sVar_25c As String
    Dim sVar_260 As String
    Dim sVar_264 As String
    Dim sVar_268 As String
    Dim sVar_e0 As String
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_280 = New ADODB.Recordset
    rs_280.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST') "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & _
            "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST') " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST') " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_280 = New ADODB.Recordset
    rs_280.Open "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & _
        "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST') " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_280 = New ADODB.Recordset
    rs_280.Open "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_250 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    mField_78 = 1
    Do
        mField_78 = 1
    Loop
    mField_78 = 1
    Do
        If 1 <= 50 Then
            mField_78 = 1
        End If
    Loop
    mField_9c = "Date     BILL-NO Party Name                "
    mField_a0 = ""
    mField_70 = ""
    Do
        If mField_78 <= 2 Then
            Call Proc_0070c930()
            mField_70 = Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & _
                "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
                mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
                gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
                Format(ctl_350.Text, "yyyymmdd") & "' and '" & " "
            mField_78 = 1
        End If
    Loop
    If 1 <> 1 Then
        Call Proc_0070c930()
        mField_70 = Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & _
            "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " "
    End If
    If 1 <> 1 Then
        Call Proc_0070c930()
        mField_70 = Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & _
            "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "'" & " " & "00.00" & " "
    End If
    mField_9c = "Date     BILL-NO Party Name                " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "'" & " " & "00.00" & " " & "   NET AMT"
    mField_9c = UCase("Date     BILL-NO Party Name                " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "'" & " " & "00.00" & " " & "   NET AMT")
    mField_7a = UCase("Date     BILL-NO Party Name                " & Trim(mField_80) & " " & _
        Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & _
        "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & _
        "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & _
        "'" & " " & "'" & " " & "00.00" & " " & "   NET AMT")
    If 1 <> 1 Then
        sVar_e0 = 0x567bfc
    End If
    If rs_280.EOF <> 1 Then
        If rs_280!tname <> 0x567bfc Then
            If rs_280.EOF <> 1 Then
                If rs_280.EOF Then
                    If rs_280!taxcode <> rs_280!tname Then
                        If rs_280!tname <> 0x567bfc Then
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_258 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_260 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_258 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_260 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_258 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_260 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_258 = "#####0.00"
                            Call Proc_00705fd0()
                            sVar_250 = "#####0.00"
                            Call Proc_00705fd0()
                        End If
                        mRsAux.MoveFirst
                        mRsAux.Find "taxcode = '" & rs_280!taxcode & "'"
                    End If
                End If
            End If
        End If
    End If
    rs_280.Filter = ""
    mField_70 = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & _
        rs_280!tran_type & "' and " & "name = 'ADDVAT'"
    rs_280.Filter = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & _
        "tran_type = '" & rs_280!tran_type & "' and " & "name = 'ADDVAT'"
    rs_280.Filter = ""
    mField_70 = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & _
        rs_280!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX' and name <> 'CST'"
    rs_280.Filter = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & _
        "tran_type = '" & rs_280!tran_type & "' and " & _
        "name <> 'ADDVAT' and name <> 'ADDTAX' and name <> 'CST'"
    rs_280.Filter = ""
    mField_70 = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & _
        rs_280!tran_type & "' and " & "(name = 'CST')"
    rs_280.Filter = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & _
        "tran_type = '" & rs_280!tran_type & "' and " & "(name = 'CST')"
    mField_7c = rs_280!tname
    mField_70 = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & _
        rs_280!tran_type & "'"
    rs_280.Filter = ""
    rs_280.Filter = "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & _
        "tran_type = '" & rs_280!tran_type & "'"
    If 0x40290000 = 0x40100000 Then
        If rs_280.EOF Then
            If rs_280.EOF <> 1 Then
                sVar_254 = "#####0.00"
                Call Proc_00705fd0()
                sVar_25c = "#####0.00"
                Call Proc_00705fd0()
                sVar_264 = "#####0.00"
                Call Proc_00705fd0()
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
    End If
    If rs_280.EOF <> 1 Then
        mField_78 = lvw_308
    End If
    If 0x40290000 = 0x40290000 Then
        If rs_280.EOF Then
            If rs_280.EOF <> 1 Then
                sVar_254 = "#####0.00"
                Call Proc_00705fd0()
                sVar_25c = "#####0.00"
                Call Proc_00705fd0()
                sVar_264 = "#####0.00"
                Call Proc_00705fd0()
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
    End If
    If rs_280.EOF <> 1 Then
        mField_78 = lvw_308
    End If
    If 0x40290000 = 0x402e0000 Then
        If rs_280.EOF Then
            If rs_280.EOF <> 1 Then
                sVar_254 = "#####0.00"
                Call Proc_00705fd0()
                sVar_25c = "#####0.00"
                Call Proc_00705fd0()
                sVar_264 = "#####0.00"
                Call Proc_00705fd0()
                mField_78 = 1
                Do
                    If 1 <= 50 Then
                        If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                            mField_78 = 1
                        End If
                    End If
                Loop
            End If
        End If
    End If
    If rs_280.EOF <> 1 Then
        mField_78 = lvw_308
    End If
    If rs_280.EOF Then
        If rs_280.EOF <> 1 Then
            sVar_254 = "#####0.00"
            Call Proc_00705fd0()
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
    End If
    If rs_280.EOF <> 1 Then
        mField_78 = lvw_308
    End If
    If rs_280.EOF Then
        If rs_280.EOF <> 1 Then
            sVar_254 = "#####0.00"
            Call Proc_00705fd0()
            sVar_25c = "#####0.00"
            Call Proc_00705fd0()
            mField_78 = 1
            Do
                If 1 <= 50 Then
                    If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                        mField_78 = 1
                    End If
                End If
            Loop
        End If
    End If
    If rs_280.EOF <> 1 Then
        mField_78 = lvw_308
    End If
    mField_78 = rs_280!NetAmt
    If rs_280.EOF Then
        sVar_254 = "#####0.00"
        Call Proc_00705fd0()
    Else
        mField_78 = 1
        Do
            If 1 <= 50 Then
                If Not (mField_b8 = rs_280!bt & rs_280!tran_type) Then
                    mField_78 = 1
                End If
            End If
        Loop
    End If
    If rs_280.EOF Then
        If rs_280.EOF <> 1 Then
            mRsTemp.MoveFirst
            mRsTemp.Find "acc_code = '" & rs_280!acc_code & "'"
        End If
        If mRsTemp.EOF <> 1 Then
            mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_280!bt & "' " & _
                "  and a.tran_type = '" & rs_280!tran_type & "' " & "  and a.vchno = '" & rs_280!VchNo & _
                "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
            Set rs_280 = New ADODB.Recordset
            rs_280.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_280!bt & "' " & _
                "  and a.tran_type = '" & rs_280!tran_type & "' " & "  and a.vchno = '" & rs_280!VchNo & _
                "' " & "  and a.itemcode = b.itemcode " & _
                "order by a.line_no", gCon, adOpenDynamic, adLockOptimistic
            If Not rs_280.EOF Then
                sVar_250 = "####0"
                Call Proc_00705fd0()
                sVar_258 = "#######0.000"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
                sVar_268 = "#####0.00"
                Call Proc_00705fd0()
            End If
        End If
    End If
    rs_280.MoveNext
    If rs_280.EOF Then
        If rs_280.EOF <> 1 Then
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
            End If
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
        End If
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
    End If
    mField_78 = 1
    If mField_b8 <> "" Then
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
            sVar_260 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
        End If
        If rs_280.EOF <> 1 Then
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
            sVar_258 = "#####0.00"
            Call Proc_00705fd0()
        End If
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        mField_a4 = mField_25c
    End If
    mField_78 = 1
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
    End If
    sVar_250 = "#####0.00"
    Call Proc_00705fd0()
    mField_78 = 4
    If ctl_73c <= 12 Then
        If ctl_73c = 12 Then
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
            End If
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
        End If
        mField_78 = 1
    End If
    mField_78 = 1
    If 1 <= 3 Then
        If 1 = 12 Then
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
                sVar_260 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
            End If
            If rs_280.EOF <> 1 Then
                sVar_250 = "#####0.00"
                Call Proc_00705fd0()
                sVar_258 = "#####0.00"
                Call Proc_00705fd0()
            End If
            sVar_250 = "#####0.00"
            Call Proc_00705fd0()
        End If
        mField_78 = 1
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
        sVar_260 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
    End If
    If rs_280.EOF <> 1 Then
        sVar_250 = "#####0.00"
        Call Proc_00705fd0()
        sVar_258 = "#####0.00"
        Call Proc_00705fd0()
    Else
    End If
    sVar_250 = "#####0.00"
    Call Proc_00705fd0()
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub DeleteRecord_13caf50()
    Dim rs_1cc As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_150 As String
    Dim sVar_154 As String
    Dim sVar_158 As String
    Dim sVar_15c As String
    Dim sVar_160 As String
    Dim sVar_164 As String
    Dim sVar_168 As String
    Dim sVar_16c As String
    Dim sVar_170 As String
    Dim sVar_174 As String
    Dim sVar_180 As String
    Dim sVar_18c As String
    Dim sVar_198 As String
    Dim sVar_1a4 As String
    mField_70 = "delete from tmpcolreg"
    mField_70 = "select * from tmpcolreg"
    Set rs_1cc = New ADODB.Recordset
    mField_70 = "delete from tmp_hsn"
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1cc = New ADODB.Recordset
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1cc = New ADODB.Recordset
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1cc = New ADODB.Recordset
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1cc = New ADODB.Recordset
    sVar_150 = "'"
    Call GetPrintSetup()
    mField_98 = "'"
    If mField_30c = "PU" Then
    Else
        mField_9c = "          TYPE                                     GRSOSS .AMT           PACK AMT          T.C.S     AMT                        "
    End If
    mField_9c = "          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt"
    mField_9c = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    mField_7a = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    ctl_360.WindowTitle = 1
    ctl_360.Value = "Gst No"
    ctl_360.Value = "Party Name"
    ctl_360.Value = "Bill.No"
    ctl_360.Value = "Date"
    ctl_360.Value = "Bill AMt"
    ctl_360.Value = "State"
    ctl_360.Value = "SGST %"
    ctl_360.Value = "SGST Amt"
    ctl_360.Value = "CGST %"
    ctl_360.Value = "CGST Amt"
    ctl_360.Value = "IGST %"
    ctl_360.Value = "IGST Amt"
    ctl_360.Value = "Taxable Amt"
    ctl_378.WindowTitle = 1
    ctl_378.Value = "Gst No"
    ctl_378.Value = "Bill.No"
    ctl_378.Value = "Date"
    ctl_378.Value = "Bill AMt"
    ctl_378.Value = "State"
    ctl_378.Value = "N"
    ctl_378.Value = "Regular"
    ctl_378.Value = "Ecomm"
    ctl_378.Value = "GSTPER"
    ctl_378.Value = "Taxable Amt"
    ctl_378.Value = "State"
    mField_80 = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    ctl_360.WindowTitle = ctl_360.WindowTitle
    ctl_360.Value = ""
    ctl_360.Value = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    mField_70 = "bt = '" & ctl_360 & "' and " & "vchno = '" & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        "' and " & "tran_type = '" & ctl_34c.Text & "'"
    sVar_154 = "######0.00"
    Call Proc_00705fd0()
    sVar_160 = "######0.00"
    Call Proc_00705fd0()
    sVar_150 = "######0.00"
    Call Proc_00705fd0()
    sVar_15c = "#0.00"
    Call Proc_00705fd0()
    sVar_168 = "######0.00"
    Call Proc_00705fd0()
    sVar_174 = "#0.00"
    Call Proc_00705fd0()
    sVar_180 = "######0.00"
    Call Proc_00705fd0()
    sVar_18c = "#0.00"
    Call Proc_00705fd0()
    sVar_198 = "######0.00"
    Call Proc_00705fd0()
    sVar_1a4 = "######0.00"
    Call Proc_00705fd0()
    ctl_360.WindowTitle = ctl_360.WindowTitle
    ctl_360.Value = ""
    ctl_360.Value = ctl_360.WindowTitle
    ctl_360.Value = Format(ctl_360, "dd-Mmm-yyyy")
    ctl_360.Value = CStr(Val("dd-Mmm-yyyy"))
    ctl_360.Value = CStr(((("bt = '" & ctl_360 & _
        "' and " - Val(ctl_360)) - Val(UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt"))) - Val("bt = '" & _
        ctl_360 & "' and " & "vchno = '" & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        "' and " & "tran_type = '")))
    mField_70 = ""
    mField_318 = ""
    mField_70 = ctl_360.WindowTitle
    mField_318 = ctl_360.WindowTitle & "-" & Left(ctl_360.WindowTitle, 2)
    ctl_378.WindowTitle = ctl_378.WindowTitle
    ctl_378.Value = ctl_360.WindowTitle
    ctl_378.Value = Format(ctl_360, "dd-Mmm-yyyy")
    ctl_378.Value = CStr(Val("dd-Mmm-yyyy"))
    ctl_378.Value = Left(ctl_360.WindowTitle, 2)
    ctl_378.Value = "N"
    ctl_378.Value = "Regular"
    ctl_378.Value = ""
    ctl_378.Value = CStr(Val(ctl_378.WindowTitle))
    ctl_378.Value = CStr(((("bt = '" & ctl_360 & _
        "' and " - Val(ctl_360)) - Val(UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt"))) - Val("bt = '" & _
        ctl_360 & "' and " & "vchno = '" & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        "' and " & "tran_type = '")))
    If "" <> ctl_378.WindowTitle Then
        ctl_360.Value = ctl_378.WindowTitle
        mField_318 = ctl_378.WindowTitle & "-" & Left(ctl_378.WindowTitle, 2)
        ctl_360.Value = ctl_378.WindowTitle & "-" & Left(ctl_378.WindowTitle, 2)
    Else
    End If
    mField_70 = "select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where a.bt = '" & _
        ctl_360.WindowTitle & "' " & "  and a.tran_type = '" & "state_code = '" & _
        Left(ctl_360.WindowTitle, 2) & "'" & "' " & "  and a.vchno = '" & "bt = '" & ctl_360 & "' and " & _
        "vchno = '" & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        "' and " & "tran_type = '" & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
    Set rs_1cc = New ADODB.Recordset
    If "" = Trim(ctl_360.WindowTitle) Then
        mField_308 = "-"
    Else
        mField_308 = ctl_360.WindowTitle
    End If
    mField_70 = "select * from tmp_hsn " & "where hsn_no = '" & ctl_360.WindowTitle & "'"
    Set rs_1cc = New ADODB.Recordset
    mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & ctl_360.WindowTitle & "' " & _
        "  and a.tran_type = '" & _
        (Val(ctl_360.WindowTitle) + ((Val(ctl_360.WindowTitle) + (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle)) * (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle))) & _
        "' " & "  and a.vchno = '" & "bt = '" & ctl_360 & "' and " & "vchno = '" & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        " " & _
        UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & _
        "' and " & "tran_type = '" & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
    sVar_150 = "####0"
    Call Proc_00705fd0()
    sVar_158 = "#######0.000"
    Call Proc_00705fd0()
    sVar_160 = "#####0.00"
    Call Proc_00705fd0()
    sVar_168 = "#####0.00"
    Call Proc_00705fd0()
    sVar_154 = "######0.00"
    Call Proc_00705fd0()
    sVar_15c = "######0.00"
    Call Proc_00705fd0()
    sVar_164 = "######0.00"
    Call Proc_00705fd0()
    sVar_16c = "######0.00"
    Call Proc_00705fd0()
    sVar_174 = "######0.00"
    Call Proc_00705fd0()
    sVar_150 = "######0.00"
    Call Proc_00705fd0()
    sVar_158 = "######0.00"
    Call Proc_00705fd0()
    sVar_160 = "######0.00"
    Call Proc_00705fd0()
    sVar_168 = "######0.00"
    Call Proc_00705fd0()
    sVar_170 = "######0.00"
    Call Proc_00705fd0()
    ctl_360.Value = 8
    mField_a4 = rs_1cc
    sVar_150 = "######0.00"
    Call Proc_00705fd0()
    sVar_158 = "######0.00"
    Call Proc_00705fd0()
    sVar_160 = "######0.00"
    Call Proc_00705fd0()
    sVar_168 = "######0.00"
    Call Proc_00705fd0()
    sVar_170 = "######0.00"
    Call Proc_00705fd0()
    ctl_360.Value = 8
    MsgBox "Transfer To EXCEL ?", 36, "Confirmation"
    Call Proc_00719fe0()
    ctl_360.Value = 8
    mField_70 = "select * from tmp_hsn " & "order by hsn_no"
    ctl_360.Value = 8
    Call Proc_00719fe0()
    0.DataFiles(0) = gDataPath & "Accurate.mdb"
    0.ReportFileName = "\Reports\ColRepoPartySumGST.rpt"
    0.Value = gConStr
    0.UserName = "admin"
    0.Password = "\Reports\ColRepoPartySumGST.rpt" & gDbPassword
    0.Value = "mCompName =  '" & gCompName & "'"
    sVar_158 = 0x5126b0
    Call Proc_007171b0()
    0.Action = 1
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub Proc_013e1010()
    mField_70 = ""
    If Len(mField_9c) > 80 Then
        mField_70 = ctl_350.Value
    End If
    mField_a4 = mField_9c
    mField_a4 = lvw_328
End Sub

Private Sub Proc_013e1de0()
    ctl_360.WindowTitle = 1
    ctl_360.Value = "Type"
    ctl_360.Value = "Name"
    ctl_360.Value = "Party Name"
    ctl_360.Value = "Gst No"
    ctl_360.Value = "Taxable Amt"
    ctl_360.Value = "SGST %"
    ctl_360.Value = "SGST Amt"
    ctl_360.Value = "CGST %"
    ctl_360.Value = "CGST Amt"
    ctl_360.Value = "IGST %"
    ctl_360.Value = "IGST Amt"
    ctl_360.Value = "Bill AMt"
    mField_30c = "SL"
    mField_310 = "SALES"
    mField_30c = "DN"
    mField_310 = "CREDIT NOTE"
    mField_30c = "PU"
    mField_310 = "PURCHASE"
    mField_30c = "CN"
    mField_310 = "DEBIT NOTE"
    Call Proc_00719fe0()
End Sub

Private Sub DeleteRecord_13e2990()
    Dim rs_154 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_294 As Variant
    mField_70 = "delete from tmp_hsn"
    gCon.Execute "delete from tmp_hsn"
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_154 = New ADODB.Recordset
    rs_154.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_154 = New ADODB.Recordset
    rs_154.Open "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_154 = New ADODB.Recordset
    rs_154.Open "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
        "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
        "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_154 = New ADODB.Recordset
    rs_154.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
        "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_9c = "          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt"
    mField_9c = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    mField_7a = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    Do
        mField_80 = rs_154!taxcode
        mRsAux.MoveFirst
        If rs_154.EOF Then
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = ""
            ctl_360.Value = rs_154!taxcode & " " & rs_154!Name
        End If
        Do
            mField_70 = "bt = '" & rs_154!bt & "' and " & "vchno = '" & rs_154!VchNo & "' and " & _
                "tran_type = '" & rs_154!tran_type & "'"
            rs_154.Filter = "bt = '" & rs_154!bt & "' and " & "vchno = '" & rs_154!VchNo & "' and " & _
                "tran_type = '" & rs_154!tran_type & "'"
            mField_70 = "bt = '" & rs_154!bt & "' and " & "vchno = '" & rs_154!VchNo & "' and " & _
                "tran_type = '" & rs_154!tran_type & "'"
            rs_154.Filter = "bt = '" & rs_154!bt & "' and " & "vchno = '" & rs_154!VchNo & "' and " & _
                "tran_type = '" & rs_154!tran_type & "'"
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = Format(rs_154!refdate!vchdate, "dd-Mmm-yyyy")
            ctl_360.Value = vVar_294!refno
            ctl_360.Value = rs_154!pname
            ctl_360.Value = ""
            ctl_360.Value = CStr((((rs_154!NetAmt - Val(rs_154!SGST)) - Val(rs_154!CGST)) - Val(rs_154!IGST)))
            ctl_360.Value = CStr(Val(rs_154!SGST))
            ctl_360.Value = CStr(Val(rs_154!CGST))
            ctl_360.Value = CStr(Val(rs_154!IGST))
            ctl_360.Value = CStr(Val(rs_154!NetAmt))
            rs_154.MoveNext
        Loop
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = mField_30c
        ctl_360.Value = mField_310
        ctl_360.Value = rs_154!Name
        ctl_360.Value = ""
        ctl_360.Value = CStr(0)
        ctl_360.Value = ""
        ctl_360.Value = CStr(Val(rs_154!SGST))
        ctl_360.Value = ""
        ctl_360.Value = CStr(Val(rs_154!CGST))
        ctl_360.Value = ""
        ctl_360.Value = CStr(Val(rs_154!IGST))
        ctl_360.Value = CStr(Val(rs_154!NetAmt))
        ctl_360.WindowTitle = ctl_360.WindowTitle
    Loop
    ctl_360.WindowTitle = ctl_360.WindowTitle
    ctl_360.Value = ""
    ctl_360.Value = "GRAND TOTAL"
    ctl_360.Value = ""
    ctl_360.Value = CStr(0)
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_154!SGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_154!CGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_154!IGST))
    ctl_360.Value = CStr(0)
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub DeleteRecord_13eb510()
    Dim rs_1b4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_138 As String
    Dim sVar_13c As String
    Dim sVar_140 As String
    Dim sVar_144 As String
    Dim sVar_148 As String
    Dim sVar_14c As String
    Dim sVar_150 As String
    Dim sVar_154 As String
    Dim sVar_158 As String
    Dim sVar_15c As String
    Dim sVar_168 As String
    Dim sVar_174 As String
    Dim sVar_180 As String
    Dim sVar_18c As String
    Dim sVar_84 As String
    Dim vVar_138 As Variant
    Dim vVar_260 As Variant
    Dim vVar_324 As Variant
    mField_70 = "delete from tmp_hsn"
    gCon.Execute "delete from tmp_hsn"
    sVar_84 = mField_80
    ctl_360.WindowTitle = 1
    ctl_360.Value = "Date"
    ctl_360.Value = "Bill.No"
    ctl_360.Value = "Party Name"
    ctl_360.Value = "Gst No"
    ctl_360.Value = "Taxable Amt"
    ctl_360.Value = "SGST %"
    ctl_360.Value = "SGST Amt"
    ctl_360.Value = "CGST %"
    ctl_360.Value = "CGST Amt"
    ctl_360.Value = "IGST %"
    ctl_360.Value = "IGST Amt"
    ctl_360.Value = "Bill AMt"
    ctl_378.WindowTitle = 1
    ctl_378.Value = "Gst No"
    ctl_378.Value = "Bill.No"
    ctl_378.Value = "Date"
    ctl_378.Value = "Bill AMt"
    ctl_378.Value = "State"
    ctl_378.Value = "N"
    ctl_378.Value = "Regular"
    ctl_378.Value = "Ecomm"
    ctl_378.Value = "GSTPER"
    ctl_378.Value = "Taxable Amt"
    sVar_138 = "'"
    Call GetPrintSetup()
    mField_98 = vVar_138
    mField_9c = "          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt"
    mField_9c = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    mField_7a = UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt")
    mField_70 = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select * from company " & "where common_master = True " & _
        "order by companyno", gConMain, adOpenDynamic, adLockOptimistic
    mField_80 = mField_80
    mField_70 = "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
        Format(vVar_260, "yyyymmdd") & "' " & "  and companyno = " & msf_300!companyno
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
        Format(vVar_260, "yyyymmdd") & "' " & "  and companyno = " & _
        msf_300!companyno, gConMain, adOpenDynamic, adLockOptimistic
    Call OpenConnection()
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno", gConTarget, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gConTarget, adOpenDynamic, adLockOptimistic
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " "
    If "" <> Trim(mField_80) Then
        mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
            "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
            ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") "
    End If
    mField_70 = "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & _
        "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & _
        ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gConTarget, adOpenDynamic, adLockOptimistic
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "
    If "" <> Trim(mField_80) Then
        mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
            mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & _
            gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & _
            "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & _
            "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & _
            mField_80 & ") "
    End If
    mField_70 = "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & _
        mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & _
        ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & _
        "  and a.taxcode in (" & mField_80 & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno", gConTarget, adOpenDynamic, adLockOptimistic
    mField_80 = rs_1b4!taxcode
    mRsAux.MoveFirst
    If rs_1b4.EOF Then
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = ""
        ctl_360.Value = rs_1b4!taxcode & " " & rs_1b4!Name
    End If
    Do
        mField_70 = "bt = '" & rs_1b4!bt & "' and " & "vchno = '" & rs_1b4!VchNo & "' and " & _
            "tran_type = '" & rs_1b4!tran_type & "'"
        rs_1b4.Filter = "bt = '" & rs_1b4!bt & "' and " & "vchno = '" & rs_1b4!VchNo & "' and " & _
            "tran_type = '" & rs_1b4!tran_type & "'"
        mField_70 = "bt = '" & rs_1b4!bt & "' and " & "vchno = '" & rs_1b4!VchNo & "' and " & _
            "tran_type = '" & rs_1b4!tran_type & "'"
        rs_1b4.Filter = "bt = '" & rs_1b4!bt & "' and " & "vchno = '" & rs_1b4!VchNo & "' and " & _
            "tran_type = '" & rs_1b4!tran_type & "'"
        sVar_138 = "######0.00"
        Call Proc_00705fd0()
        sVar_144 = "#0.00"
        Call Proc_00705fd0()
        sVar_150 = "######0.00"
        Call Proc_00705fd0()
        sVar_15c = "#0.00"
        Call Proc_00705fd0()
        sVar_168 = "######0.00"
        Call Proc_00705fd0()
        sVar_174 = "#0.00"
        Call Proc_00705fd0()
        sVar_180 = "######0.00"
        Call Proc_00705fd0()
        sVar_18c = "######0.00"
        Call Proc_00705fd0()
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = Format(rs_1b4!refdate!vchdate, "dd-Mmm-yyyy")
        ctl_360.Value = vVar_324!refno
        ctl_360.Value = rs_1b4!pname
        ctl_360.Value = ""
        ctl_360.Value = CStr((((rs_1b4!NetAmt - Val(rs_1b4!SGST)) - Val(rs_1b4!CGST)) - Val(rs_1b4!IGST)))
        ctl_360.Value = CStr(Val(rs_1b4!SGST))
        ctl_360.Value = CStr(Val(rs_1b4!CGST))
        ctl_360.Value = CStr(Val(rs_1b4!IGST))
        ctl_360.Value = CStr(Val(rs_1b4!NetAmt))
        ctl_360.Value = "######0.00"
        mField_70 = ""
        If Not (mRsTemp.RecordCount) Then
            mRsTemp.MoveFirst
            If Not rs_1b4.EOF Then
                mField_70 = rs_1b4!sst_no
            Else
            End If
        End If
        ctl_378.WindowTitle = ctl_378.WindowTitle
        ctl_378.Value = rs_1b4!sst_no
        ctl_378.Value = vVar_324!refno
        ctl_378.Value = Format(rs_1b4!refdate!vchdate, "dd-Mmm-yyyy")
        ctl_378.Value = CStr(Val(rs_1b4!NetAmt))
        ctl_378.Value = Left(rs_1b4!sst_no, 2)
        ctl_378.Value = "N"
        ctl_378.Value = "Regular"
        ctl_378.Value = ""
        ctl_378.Value = CStr(Val(rs_1b4!SGST))
        ctl_378.Value = CStr((((rs_1b4!NetAmt - Val(rs_1b4!SGST)) - Val(rs_1b4!CGST)) - Val(rs_1b4!IGST)))
        ctl_378.Value = rs_1b4!sst_no
        If rs_1b4.EOF <> 1 Then
            mRsTemp.MoveFirst
            If Not rs_1b4.EOF Then
                If "" <> rs_1b4!sst_no Then
                    ctl_360.Value = mRsTemp!sst_no
                Else
                End If
            End If
        End If
        mField_70 = "select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & _
            "' " & "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & _
            "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
        Set rs_1b4 = New ADODB.Recordset
        rs_1b4.Open "select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & _
            "' " & "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & _
            "' " & "  and a.itemcode = b.itemcode " & _
            "order by a.line_no", gConTarget, adOpenDynamic, adLockOptimistic
        Do
            If "" = Trim(rs_1b4!hsn_code) Then
                mField_308 = "-"
            Else
                mField_308 = rs_1b4!hsn_code
            End If
            mField_70 = "select * from tmp_hsn " & "where hsn_no = '" & rs_1b4!hsn_code & "'"
            Set rs_1b4 = New ADODB.Recordset
            rs_1b4!0x506a78 = (Val(rs_1b4!hsn_code) + (rs_1b4!hsn_code * rs_1b4!hsn_code))
            rs_1b4!Taxable_amt = (Val(rs_1b4!Taxable_amt) + (rs_1b4!tran_qty * rs_1b4!unit_rate))
            rs_1b4!sgst_amt = Val(rs_1b4!sgst_amt)
            rs_1b4!cgst_amt = Val(rs_1b4!cgst_amt)
            rs_1b4.Update
            rs_1b4.MoveNext
        Loop
        If rs_1b4.EOF <> 1 Then
            mField_70 = "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & "' " & _
                "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & _
                "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"
            Set rs_1b4 = New ADODB.Recordset
            rs_1b4.Open "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & "' " & _
                "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & _
                "' " & "  and a.itemcode = b.itemcode " & _
                "order by a.line_no", gConTarget, adOpenDynamic, adLockOptimistic
            Do
                Do
                    If Not rs_1b4.EOF Then
                        sVar_138 = "####0"
                        Call Proc_00705fd0()
                        sVar_140 = "#######0.000"
                        Call Proc_00705fd0()
                        sVar_148 = "#####0.00"
                        Call Proc_00705fd0()
                        sVar_150 = "#####0.00"
                        Call Proc_00705fd0()
                    End If
                Loop
            Loop
        End If
        rs_1b4.MoveNext
    Loop
    If rs_1b4.EOF Then
        sVar_13c = "######0.00"
        Call Proc_00705fd0()
        sVar_144 = "######0.00"
        Call Proc_00705fd0()
        sVar_14c = "######0.00"
        Call Proc_00705fd0()
        sVar_154 = "######0.00"
        Call Proc_00705fd0()
        sVar_15c = "######0.00"
        Call Proc_00705fd0()
    Else
        sVar_138 = "######0.00"
        Call Proc_00705fd0()
        sVar_140 = "######0.00"
        Call Proc_00705fd0()
        sVar_148 = "######0.00"
        Call Proc_00705fd0()
        sVar_150 = "######0.00"
        Call Proc_00705fd0()
        sVar_158 = "######0.00"
        Call Proc_00705fd0()
    End If
    ctl_360.WindowTitle = ctl_360.WindowTitle
    ctl_360.Value = ""
    ctl_360.Value = "TOTAL FOR " & rs_1b4!Name
    ctl_360.Value = ""
    ctl_360.Value = CStr(0)
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!SGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!CGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!IGST))
    ctl_360.Value = CStr(Val(rs_1b4!NetAmt))
    ctl_360.Value = "######0.00"
    ctl_360.WindowTitle = ctl_360.WindowTitle
    sVar_138 = "######0.00"
    Call Proc_00705fd0()
    sVar_140 = "######0.00"
    Call Proc_00705fd0()
    sVar_148 = "######0.00"
    Call Proc_00705fd0()
    sVar_150 = "######0.00"
    Call Proc_00705fd0()
    sVar_158 = "######0.00"
    Call Proc_00705fd0()
    ctl_360.WindowTitle = ctl_360.WindowTitle
    ctl_360.Value = ""
    ctl_360.Value = "GRAND TOTAL"
    ctl_360.Value = ""
    ctl_360.Value = CStr(0)
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!SGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!CGST))
    ctl_360.Value = ""
    ctl_360.Value = CStr(Val(rs_1b4!IGST))
    ctl_360.Value = CStr(0)
    ctl_360.Value = "######0.00"
    msf_300.MoveNext
    MsgBox "Transfer To EXCEL ?", 36, "Confirmation"
    Call Proc_00719fe0()
    ctl_360.WindowTitle = 1
    ctl_360.Value = "HSN NO"
    ctl_360.Value = 0x568418
    ctl_360.Value = "Tot Value"
    ctl_360.Value = "Taxable Amount"
    ctl_360.Value = "IGST"
    ctl_360.Value = "CGST"
    ctl_360.Value = "SGST"
    mField_70 = "select * from tmp_hsn " & "order by hsn_no"
    Set rs_1b4 = New ADODB.Recordset
    rs_1b4.Open "select * from tmp_hsn " & "order by hsn_no", gCon, adOpenDynamic, adLockOptimistic
    If Not rs_1b4.EOF Then
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = rs_1b4!hsn_no
        ctl_360.Value = rs_1b4.Fields(0x506a78)
        ctl_360.Value = rs_1b4!tot_amt
        ctl_360.Value = rs_1b4!Taxable_amt
        ctl_360.Value = rs_1b4!igst_amt
        ctl_360.Value = rs_1b4!cgst_amt
        ctl_360.Value = rs_1b4!sgst_amt
    End If
    Call Proc_00719fe0()
    sSqlQuery = "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub
