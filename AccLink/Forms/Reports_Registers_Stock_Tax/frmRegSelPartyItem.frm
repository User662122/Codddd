VERSION 5.00
Begin VB.Form frmRegSelPartyItem
   Caption         =   "frmRegSelPartyItem"
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin VB.CheckBox chk_324
   End
   Begin VB.CheckBox chk_328
   End
End
Attribute VB_Name = "frmRegSelPartyItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelPartyItem (Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 14)
' =============================================================================

Private mField_100 As Variant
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
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_125a2c0(ByRef pArg1 As Variant)
    Dim rs_2c As ADODB.Recordset
    Dim sVar_11c As String
    Dim sVar_120 As String
    Dim vVar_20 As Variant
    If pArg1 = 3 Then
    Else
        mField_56 = 1
    End If
    mSql = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mSql = "select * from ldr1"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from ldr1", gCon, adOpenDynamic, adLockOptimistic
    mSql = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mSql = "select * from ldr2"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from ldr2", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_2c.AddNew
        rs_2c!itemcode = Val(Right(0, 10))
        rs_2c!sr_no = vVar_20
        rs_2c.Update
    Loop
    rs_2c.Requery
    Do
        rs_2c.AddNew
        rs_2c!acc_code = Right(0, 10)
        rs_2c!sr_no = rs_2c
        rs_2c.Update
    Loop
    rs_2c.Requery
    sVar_11c = mField_58
    If mField_58 <> "Sales" Then
        If mField_58 = "Purchase" Then
            Call Proc_009898b0()
            Do
                MsgBox "Under Devlopment", 0
                If pArg1 > 2 Then
                    If pArg1 = 3 Then
                        sVar_120 = mField_58
                    End If
                End If
                Call Proc_00999cc0()
            Loop
        End If
    End If
End Sub

Private Sub QueryData_125b7e0()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_84 As Variant
    Call Proc_00703b80()
    mField_58 = gDefaultTranType
    mSql = "select * from Item order by name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from Item order by name", gCon, adOpenDynamic, adLockOptimistic
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mSql = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
        Else
            mSql = gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name")
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mSql = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_32c.WindowTitle = 1
        ctl_32c.Value = "ALL CASH / BANK"
        Do
            ctl_32c.WindowTitle = ctl_32c.WindowTitle
            ctl_32c.Value = mRsAux!Name
            ctl_32c.Value = 0x4f66c0
            mRsAux.MoveNext
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mSql = "Select * from trantype order by bt,name"
    Else
        "where bt = '".Value = vVar_84
        gVar_18935bc.Value = 4
        "' ".Value = "Select * from trantype "
        "order by bt,name".Value = "Select * from trantype order by bt,name"
        mSql = gVar_18935bc
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open gVar_18935bc, gCon, adOpenDynamic, adLockOptimistic
    ctl_32c.WindowTitle = 1
    ctl_32c.Value = "ALL BOOK"
    ctl_32c.WindowTitle = 1
    mField_54 = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_32c.WindowTitle = ctl_32c.WindowTitle
            ctl_32c.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_32c.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_32c.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_32c.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_32c.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_32c.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_32c.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_32c.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_32c.Value = "CASH/BANK"
            End If
            ctl_32c.WindowTitle = ctl_32c.WindowTitle
            ctl_32c.Value = rs_2c!bt
            ctl_32c.Value = ("     " + rs_2c!Name)
        Else
            ctl_32c.WindowTitle = ctl_32c.Value
            ctl_32c.Value = rs_2c!bt
            ctl_32c.Value = ("     " + rs_2c!Name)
        End If
        ctl_32c.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_54 = rs_2c
    Loop
    ctl_32c.Value = 0
    ctl_32c.Value = 3525
    ctl_32c.Value = 0
End Sub

Private Sub Proc_0125ff70()
    Dim vVar_150 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    mField_44.MoveFirst
    Do
        If Not mField_44.EOF Then
            mField_44.MoveNext
        End If
    Loop
    mRsAux.MoveFirst
    Do
        If Not mRsAux.EOF Then
            mRsAux.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_150) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelPartyItem", "Proc_0125ff70", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1261180()
    Dim sVar_68 As String
    Dim sVar_6c As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim sVar_78 As String
    Dim sVar_7c As String
    Dim sVar_84 As String
    Dim vVar_68 As Variant
    MsgBox "Prise List ?", 36, "Confirmation"
    If MsgBox "Prise List ?", 36, "Confirmation" <> 6 Then
        MsgBox "Data From    SL / PU ?", 36, "Confirmation"
    End If
    sVar_68 = "'"
    Call GetPrintSetup()
    mField_60 = vVar_68
    sVar_68 = 0
    mSql = "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_48, "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno")
    Do
        Do
            Do
                If ctl_314.Text & 0x502c98 & (0 And ctl_314.Text = ctl_314.Text) = ctl_314.Text Then
                    sVar_68 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_70 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_78 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_84 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_68 = 0
                End If
            Loop
            sVar_6c = "####0.000"
            Call Proc_00705fd0()
            sVar_74 = "####0.000"
            Call Proc_00705fd0()
            sVar_7c = "#######0.00"
            Call Proc_00705fd0()
            sVar_68 = 0
        Loop
        sVar_6c = "####0.000"
        Call Proc_00705fd0()
        sVar_74 = "####0.000"
        Call Proc_00705fd0()
        sVar_7c = "#######0.00"
        Call Proc_00705fd0()
        sVar_68 = 0
    Loop
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
    mSql = "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By f.name,c.name"
    Call OpenRecordset(mField_48, "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By f.name,c.name")
    Do
        Do
            If ctl_314.Value = ctl_314.Value Then
                sVar_68 = "####0.000"
                Call Proc_00705fd0()
                sVar_70 = "####0.000"
                Call Proc_00705fd0()
                sVar_7c = "#######0.00"
                Call Proc_00705fd0()
                sVar_68 = 0
            End If
        Loop
        sVar_68 = "####0.000"
        Call Proc_00705fd0()
        sVar_70 = "####0.000"
        Call Proc_00705fd0()
        sVar_78 = "#######0.00"
        Call Proc_00705fd0()
        sVar_68 = 0
    Loop
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_1265cd0()
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_60 As String
    Dim vVar_4c As Variant
    sVar_4c = "'"
    Call GetPrintSetup()
    mField_60 = vVar_4c
    sVar_4c = 0x4f2078
    mSql = "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_48, "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno")
    Do
        If Not mField_48.EOF Then
            Do
                If mField_48!NameI = mField_48!itemcode Then
                    sVar_4c = "####0.000"
                    Call Proc_00705fd0()
                    sVar_54 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_60 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_4c = 0x4f2078
                    mField_48.MoveNext
                End If
            Loop
        End If
        sVar_4c = "####0.000"
        Call Proc_00705fd0()
        sVar_54 = "####0.000"
        Call Proc_00705fd0()
        sVar_5c = "#######0.00"
        Call Proc_00705fd0()
        sVar_4c = 0x4f2078
    Loop
    sVar_4c = "####0.000"
    Call Proc_00705fd0()
    sVar_54 = "####0.000"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    Me = "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name"
    Call OpenRecordset(mField_48, "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name")
    Do
        If Not mField_48.EOF Then
            sVar_50 = "#######0.00"
            Call Proc_00705fd0()
            sVar_4c = 0x4f2078
            mField_48.MoveNext
        End If
    Loop
    sVar_4c = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_1269940()
    Dim rs_5c As ADODB.Recordset
    Dim sVar_8c As String
    Dim vVar_8c As Variant
    MsgBox "Party wise New Page ?", 36, "Confirmation"
    sVar_8c = "'"
    Call GetPrintSetup()
    mField_60 = vVar_8c
    mSql = "select * from priselist"
    Call OpenRecordset(rs_5c, "select * from priselist")
    If -1 = 0 Then
        sVar_8c = 0
    End If
    mSql = "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,b.unit,f.acc_code " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and format(d.VchDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & _
        "  and format(d.VchDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_48, "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,b.unit,f.acc_code " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and format(d.VchDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & _
        "  and format(d.VchDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno")
    Do
        If -1 <> 0 Then
            sVar_8c = 0
        End If
        Do
            sVar_8c = "#####0.00"
            Call Proc_00705fd0()
            sVar_8c = 0
        Loop
    Loop
End Sub

Private Sub QueryData_126b8b0()
    Dim sVar_88 As String
    Dim vVar_88 As Variant
    MsgBox "Party wise New Page ?", 36, "Confirmation"
    sVar_88 = "'"
    Call GetPrintSetup()
    Me = vVar_88
    If -1 = 0 Then
        sVar_88 = 0
    End If
    Me = "select f.name,c.name as nameI,b.* " & "from ldr2 a, priselist b, item c, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = '" & _
        gVar_18935bc & "' " & "  and b.acc_code = f.acc_code " & "  and g.acc_code = f.acc_code " & _
        "  and format(b.lstDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & _
        "  and format(b.lstDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "order by f.name,c.name,b.lstdate"
    Call OpenRecordset(mField_48, "select f.name,c.name as nameI,b.* " & _
        "from ldr2 a, priselist b, item c, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = '" & gVar_18935bc & "' " & _
        "  and b.acc_code = f.acc_code " & "  and g.acc_code = f.acc_code " & _
        "  and format(b.lstDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & _
        "  and format(b.lstDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "order by f.name,c.name,b.lstdate")
    Do
        If -1 <> 0 Then
            sVar_88 = 0
        End If
        mSql = "select * from addr " & "where acc_code = '" & ctl_314.Text & "'"
        Call OpenRecordset("select f.name,c.name as nameI,b.* " & _
            "from ldr2 a, priselist b, item c, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & _
            "  and a.itemcode = c.itemcode " & "  and b.bt = '" & gVar_18935bc & "' " & _
            "  and b.acc_code = f.acc_code " & "  and g.acc_code = f.acc_code " & _
            "  and format(b.lstDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & _
            "  and format(b.lstDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
            "order by f.name,c.name,b.lstdate", "select * from addr " & "where acc_code = '" & ctl_314.Text & _
            "'")
        Do
            sVar_88 = "#####0.00"
            Call Proc_00705fd0()
            mField_6c = 1
            sVar_88 = 0
        Loop
    Loop
End Sub
