VERSION 5.00
Begin VB.Form frmRegSelParty
   Caption         =   "frmRegSelParty"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.CommandButton cmd_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin VB.CommandButton cmd_310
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
   Begin VB.CheckBox chk_358
   End
   Begin VB.CheckBox chk_35c
   End
End
Attribute VB_Name = "frmRegSelParty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelParty (Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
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
Private mField_72 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0175e480()
    Dim sVar_128 As String
    Dim sVar_12c As String
    mField_74 = ""
    mField_78 = ""
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_354.Value <> "Y" Then
                mField_74 = "'" & ctl_354.Value & "'"
                mField_78 = ctl_354.Value & ", "
            End If
        End If
    Loop
    mField_74 = Trim("'" & ctl_354.Value & "'")
    mField_78 = Trim(ctl_354.Value & ", ")
    If Len(Trim("'" & ctl_354.Value & "'")) > 2 Then
        mField_74 = Left(Trim("'" & ctl_354.Value & "'"), Len(Trim("'" & ctl_354.Value & "'")))
    End If
    If Len(Trim(ctl_354.Value & ", ")) > 2 Then
        mField_78 = Left(Trim(ctl_354.Value & ", "), Len(Trim(ctl_354.Value & ", ")))
        mField_78 = " and {INF.TaxCode} in ('" & Left(Trim(ctl_354.Value & ", "), Len(Trim(ctl_354.Value & _
            ", "))) & "')"
    End If
    mSql = ""
    Do
        mField_48.MoveFirst
        mField_48.Filter = "Cat_Desc ='" & " and {INF.TaxCode} in ('" & Left(Trim(ctl_354.Value & _
            ", "), Len(Trim(ctl_354.Value & ", "))) & "'"
        If Not mField_48.EOF Then
            mSql = mField_48!catno & "'"
        End If
        mField_48.Filter = ""
    Loop
    If mField_48!catno & "'" <> "" Then
        MsgBox "ONLY DOS BASE, No Window print for CatagoryWise", 0
    End If
    mField_5e = 1
    If gVar_18935b0 = "" Then
        MsgBox "No Book Selected", 0
    Else
        If gVar_18935b4 = "" Then
            MsgBox "No data To Display", 64, "Message"
        Else
            sVar_128 = mField_60
            If mField_60 <> "Sales" Then
                If mField_60 = "Purchase" Then
                    Call Proc_00984b00()
                Else
                    If mField_60 = "Journal Voucher" Then
                        Call Proc_0098d650()
                    Else
                        If mField_60 = "Debit Note" Then
                            Call Proc_0098e6e0()
                        Else
                            Call Proc_0098e6e0()
                            Call Proc_0098f690()
                            Do
                                Call Proc_00990e70()
                                Call Proc_00992650()
                                Call Proc_0098aa60()
                                Do
                                    Call Proc_0098aa60()
                                    Do
                                        MsgBox "Under Devlopment", 0
                                        Do
                                            Do
                                                Call Proc_00999cc0()
                                                Do
                                                    sVar_12c = mField_60
                                                Loop
                                            Loop
                                            If mField_60 = "Journal Voucher" Then
                                                Call Proc_0098d650()
                                            End If
                                        Loop
                                        If mField_60 = "Debit Note" Then
                                            Call Proc_0097dc50()
                                        End If
                                    Loop
                                    If mField_60 = "Credit Note" Then
                                        Call Proc_0097dc50()
                                    End If
                                Loop
                                If mField_60 = "All Listing" Then
                                    Call Proc_0098f690()
                                End If
                            Loop
                        End If
                        If mField_60 = "CashBank" Then
                            Call Proc_00992650()
                        End If
                        If mField_60 = "Payment" Then
                            Call Proc_0098aa60()
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_1760490()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Call Proc_00703b80()
    mField_60 = gDefaultTranType
    mField_7c = "Party"
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
        Else
            mField_58 = "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "order by name")
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_360.WindowTitle = 1
        ctl_360.Value = "ALL CASH / BANK"
        Do
            If Not mRsAux.EOF Then
                ctl_360.WindowTitle = ctl_360.WindowTitle
                ctl_360.Value = mRsAux!Name
                ctl_360.Value = 0x4f66c0
                mRsAux.MoveNext
            End If
        Loop
    End If
    If gDefaultTranType = "Payment" Then
        mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If gDefaultTranType = "Receipt" Then
        mField_58 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_58 = "Select * from trantype order by bt,name"
    Else
        If gVar_18935bc = "RE" Then
            mField_58 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
        Else
            mField_58 = vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"
        End If
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_360.WindowTitle = 1
    ctl_360.Value = "ALL BOOK"
    ctl_360.WindowTitle = 1
    mField_5c = 1
    Do
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = rs_2c!bt
        If "SL" = rs_2c!bt Then
            ctl_360.Value = "SALES"
        End If
        If "PU" = rs_2c!bt Then
            ctl_360.Value = "PURCHASE"
        End If
        If "RE" = rs_2c!bt Then
            ctl_360.Value = "RECEIPT"
        End If
        If "PA" = rs_2c!bt Then
            ctl_360.Value = "PAYMENT"
        End If
        If "JV" = rs_2c!bt Then
            ctl_360.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_2c!bt Then
            ctl_360.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_2c!bt Then
            ctl_360.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_2c!bt Then
            ctl_360.Value = "CASH/BANK"
        End If
        ctl_360.WindowTitle = ctl_360.WindowTitle
        ctl_360.Value = rs_2c!bt
        ctl_360.Value = ("     " + rs_2c!Name)
        ctl_360.WindowTitle = ctl_360.Value
        ctl_360.Value = rs_2c!bt
        ctl_360.Value = ("     " + rs_2c!Name)
        ctl_360.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_5c = rs_2c
    Loop
    ctl_360.Value = 0
    ctl_360.Value = 3525
    ctl_360.Value = 0
    If gDefaultTranType = "Purchase" Then
        mField_58 = "Select * From CatMast order by Cat_Desc"
        Call OpenRecordset(mField_48, "Select * From CatMast order by Cat_Desc")
    End If
    mField_58 = "select * from taxcode order by name"
    Call OpenRecordset(mField_4c, "select * from taxcode order by name")
    ctl_354.WindowTitle = 0
    ctl_354.Value = 800
    ctl_354.Value = 2600
    ctl_354.Value = 0
    Do
        Do
            If Not mRsAux.EOF Then
                ctl_354.WindowTitle = ctl_354.WindowTitle
                ctl_354.Value = chk_358!taxcode
                ctl_354.Value = mField_4c!Name
            End If
        Loop
    Loop
End Sub

Private Sub Proc_01766a20()
    Dim vVar_110 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    mRsAux.MoveFirst
    Do
        If Not mRsAux.EOF Then
            mRsAux.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_110) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelParty", "Proc_01766a20", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1767490()
    Dim rs_14 As ADODB.Recordset
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_78 As String
    Dim sVar_84 As String
    Dim vVar_44 As Variant
    mField_58 = "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
        "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & _
        "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & _
        gVar_18935bc & "' "
    If mField_74 <> "" Then
        mField_58 = "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
            "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
            "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
            "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & _
            "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & _
            gVar_18935bc & "' " & "  and a.taxcode in (" & mField_74 & ") "
    End If
    mField_58 = "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
        "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & _
        "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & _
        gVar_18935bc & "' " & "  and a.taxcode in (" & mField_74 & ") " & _
        "order by b.name,a.vchdate,a.vchno"
    Call OpenRecordset(mRsCheck, "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
        "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & _
        "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & _
        gVar_18935bc & "' " & "  and a.taxcode in (" & mField_74 & ") " & _
        "order by b.name,a.vchdate,a.vchno")
    mField_58 = "select * from addr"
    Call OpenRecordset(mField_44, "select * from addr")
    sVar_68 = "'"
    Call GetPrintSetup()
    mField_68 = "'"
    sVar_68 = 0
    Do
        If mSql <> "" Then
            Set rs_14 = New ADODB.Recordset
            mField_54 = 65535
            mField_58 = "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & _
                "  and d.id_no = '" & _
                "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
                "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
                "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
                "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
                "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "' " & _
                "  and d.tran_type = '" & "' " & "  and d.itemcode = e.itemcode " & _
                "  and e.catno = f.catno " & "  and f.catno in (" & mSql & ")"
            Call OpenRecordset(rs_14, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & _
                "  and d.id_no = '" & _
                "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
                "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
                "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
                "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & _
                "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "' " & _
                "  and d.tran_type = '" & "' " & "  and d.itemcode = e.itemcode " & _
                "  and e.catno = f.catno " & "  and f.catno in (" & mSql & ")")
            If rs_14 < 0 Then
                mField_54 = 65535
            End If
        End If
        Call Proc_00998c10()
        Do
            sVar_68 = "#######0.00"
            Call Proc_00705fd0()
            Do
                If IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & "  and d.id_no = '" & "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd"), "") = 30 Then
                    mField_58 = "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                        "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & _
                        ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & _
                        ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" & _
                        IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                        "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & _
                        "  and d.id_no = '" & _
                        "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
                        "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
                        "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
                        "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & _
                        "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & _
                        Format(0, "yyyymmdd"), "") & "' " & "  and d.itemcode = e.itemcode "
                    Call OpenRecordset(mRsTemp, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                        "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & _
                        ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & _
                        ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" & _
                        IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                        "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & _
                        "  and d.id_no = '" & _
                        "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
                        "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & _
                        "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
                        "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & _
                        "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & _
                        Format(0, "yyyymmdd"), "") & "' " & "  and d.itemcode = e.itemcode ")
                    Do
                        sVar_68 = "####0.000"
                        Call Proc_00705fd0()
                        sVar_70 = "####0.000"
                        Call Proc_00705fd0()
                        sVar_78 = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_84 = "#######0.00"
                        Call Proc_00705fd0()
                        sVar_68 = 0
                    Loop
                End If
            Loop
        Loop
    Loop
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
    sVar_68 = 0
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
    If mSql <> "" Then
        MsgBox "Only partywise report in summery", vVar_44
        Do
            Do
                If "Only partywise report in summery" = "Only partywise report in summery" Then
                    Do
                        If "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" = 30 = "Only partywise report in summery" Then
                            mField_58 = "select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty " & _
                                "from ptl d  " & "where d.bt = '" & "Only partywise report in summery" & _
                                "' " & "  and d.id_no = '" & _
                                ((0 And "Only partywise report in summery" = "Only partywise report in summery") And "" = gVar_18935bc) & _
                                "' " & "  and d.tran_type = '" & _
                                "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                                "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & _
                                ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & _
                                ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" = 30 & _
                                "' "
                            Call OpenRecordset(mRsTemp, "select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty " & _
                                "from ptl d  " & "where d.bt = '" & "Only partywise report in summery" & _
                                "' " & "  and d.id_no = '" & _
                                ((0 And "Only partywise report in summery" = "Only partywise report in summery") And "" = gVar_18935bc) & _
                                "' " & "  and d.tran_type = '" & _
                                "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & _
                                "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & _
                                ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & _
                                ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" = 30 & _
                                "' ")
                        End If
                    Loop
                End If
            Loop
            If -1 <> 0 Then
                sVar_68 = "####0.000"
                Call Proc_00705fd0()
                sVar_70 = "####0.000"
                Call Proc_00705fd0()
                sVar_78 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00998c10()
                sVar_68 = 0
            End If
        Loop
        sVar_68 = "####0.000"
        Call Proc_00705fd0()
        sVar_70 = "####0.000"
        Call Proc_00705fd0()
        sVar_78 = "#######0.00"
        Call Proc_00705fd0()
    End If
End Sub
