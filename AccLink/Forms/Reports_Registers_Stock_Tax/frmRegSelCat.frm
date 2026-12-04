VERSION 5.00
Begin VB.Form frmRegSelCat
   Caption         =   "frmRegSelCat"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin VB.CheckBox chk_320
   End
End
Attribute VB_Name = "frmRegSelCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelCat (Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_68 As Variant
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

Private Sub DeleteRecord_124ae40(ByRef pArg1 As Variant)
    Dim rs_2c As ADODB.Recordset
    Dim sVar_11c As String
    Dim sVar_120 As String
    If pArg1 = 3 Then
    Else
        mField_4e = 1
    End If
    mField_48 = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mField_48 = "select * from ldr2"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from ldr2", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_2c.AddNew
        rs_2c!itemcode = Val(Right(0, 10))
        rs_2c!sr_no = rs_2c
        rs_2c.Update
    Loop
    rs_2c.Requery
    sVar_11c = mSql
    If mSql <> "Sales" Then
        If mSql = "Purchase" Then
            Call Proc_009898b0()
            MsgBox "Under Devlopment", 0
            If pArg1 > 2 Then
                If pArg1 = 3 Then
                    sVar_120 = mSql
                End If
            End If
            Call Proc_00999cc0()
        End If
    End If
End Sub

Private Sub QueryData_124bf40()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_84 As Variant
    Call Proc_00703b80()
    mSql = gDefaultTranType
    mField_48 = "select * from CatMast order by cat_desc"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from CatMast order by cat_desc", gCon, adOpenDynamic, adLockOptimistic
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
        Else
            mField_48 = gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name")
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_48 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_324.WindowTitle = 1
        ctl_324.Value = "ALL CASH / BANK"
        Do
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsAux!Name
            ctl_324.Value = 0x4f66c0
            mRsAux.MoveNext
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_48 = "Select * from trantype order by bt,name"
    Else
        "where bt = '".Value = vVar_84
        gVar_18935bc.Value = 4
        "' ".Value = "Select * from trantype "
        "order by bt,name".Value = "Select * from trantype order by bt,name"
        mField_48 = gVar_18935bc
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open gVar_18935bc, gCon, adOpenDynamic, adLockOptimistic
    ctl_324.WindowTitle = 1
    ctl_324.Value = "ALL BOOK"
    ctl_324.WindowTitle = 1
    mField_4c = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_324.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_324.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_324.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_324.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_324.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_324.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_324.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_324.Value = "CASH/BANK"
            End If
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = rs_2c!bt
            ctl_324.Value = ("     " + rs_2c!Name)
        Else
            ctl_324.WindowTitle = ctl_324.Value
            ctl_324.Value = rs_2c!bt
            ctl_324.Value = ("     " + rs_2c!Name)
        End If
        ctl_324.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_4c = rs_2c
    Loop
    ctl_324.Value = 0
    ctl_324.Value = 3525
    ctl_324.Value = 0
End Sub

Private Sub Proc_012504b0()
    Dim vVar_150 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    mRsTemp.MoveFirst
    Do
        If Not mRsTemp.EOF Then
            mRsTemp.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_150) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelCat", "Proc_012504b0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1250fa0()
    Dim sVar_68 As String
    Dim sVar_6c As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim sVar_78 As String
    Dim sVar_7c As String
    Dim sVar_84 As String
    Dim vVar_68 As Variant
    sVar_68 = "'"
    Call GetPrintSetup()
    mField_58 = vVar_68
    sVar_68 = 0
    Me = "select g.cat_desc,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "order by g.cat_desc,c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_44, "select g.cat_desc,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "order by g.cat_desc,c.name,d.vchdate,d.vchno")
    Do
        Do
            Do
                If ctl_310.Text & 0x502c98 & (0 And ctl_310.Text = ctl_310.Text) = ctl_310.Text Then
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
    Me = "select g.cat_desc,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "group By g.cat_desc,c.name"
    Call OpenRecordset(mField_44, "select g.cat_desc,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "group By g.cat_desc,c.name")
    Do
        Do
            If ctl_310.Value = ctl_310.Value Then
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
    sVar_68 = 0
    mField_48 = "select g.cat_desc,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "group By g.cat_desc"
    Call OpenRecordset(mField_44, "select g.cat_desc,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & _
        "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & _
        "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & _
        "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & _
        "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & _
        Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & _
        Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & _
        "group By g.cat_desc")
    Do
        sVar_68 = "####0.000"
        Call Proc_00705fd0()
        sVar_70 = "####0.000"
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
End Sub

Private Sub QueryData_1256bf0()
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_60 As String
    Dim vVar_4c As Variant
    sVar_4c = "'"
    Call GetPrintSetup()
    mField_58 = vVar_4c
    sVar_4c = 0x4f2078
    mField_48 = "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_44, "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno")
    Do
        If Not mField_44.EOF Then
            Do
                If mField_44!NameI = mField_44!itemcode Then
                    sVar_4c = "####0.000"
                    Call Proc_00705fd0()
                    sVar_54 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_60 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_4c = 0x4f2078
                    mField_44.MoveNext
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
        "  and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_30c.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name"
    Call OpenRecordset(mField_44, "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_30c.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name")
    Do
        If Not mField_44.EOF Then
            sVar_50 = "#######0.00"
            Call Proc_00705fd0()
            sVar_4c = 0x4f2078
            mField_44.MoveNext
        End If
    Loop
    sVar_4c = "#######0.00"
    Call Proc_00705fd0()
End Sub
