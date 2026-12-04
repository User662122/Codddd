VERSION 5.00
Begin VB.Form frmRegSelItem
   Caption         =   "frmRegSelItem"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin VB.CheckBox chk_32c
   End
End
Attribute VB_Name = "frmRegSelItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelItem (Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm)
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
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_123e4a0(ByRef pArg1 As Variant)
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
    If mSql = "Sales" Then
        Do
            Call Proc_00988140()
        Loop
        If mSql = "Journal Voucher" Then
            Call Proc_0098d650()
        Else
            If mSql <> "Debit Note" Then
                If mSql = "Credit Note" Then
                    Call Proc_0098e6e0()
                    Do
                        If mSql = "All Listing" Then
                            Call Proc_0098f690()
                        Else
                            Call Proc_00990e70()
                            Call Proc_00992650()
                            MsgBox "Under Devlopment", 0
                            sVar_120 = mSql
                            Call Proc_0098d650()
                            Call Proc_0098e6e0()
                            Call Proc_0098f690()
                            Call Proc_00990e70()
                            Call Proc_00992650()
                            Call Proc_00999cc0()
                        End If
                    Loop
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_123f830()
    Dim rs_2c As ADODB.Recordset
    Call Proc_00703b80()
    mSql = gDefaultTranType
    mField_48 = "select * from item order by name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from item order by name", gCon, adOpenDynamic, adLockOptimistic
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
        Else
            mField_48 = lvw_310 & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & _
                "order by name"
            Call OpenRecordset(mRsAux, lvw_310 & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "order by name")
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_48 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_330.WindowTitle = 1
        ctl_330.Value = "ALL CASH / BANK"
        Do
            ctl_330.WindowTitle = ctl_330.WindowTitle
            ctl_330.Value = mRsAux!Name
            ctl_330.Value = &H4F66C0
            mRsAux.MoveNext
        Loop
    End If
    If &H505E90 = Left(gDefaultTranType, 3) Then
        mField_48 = "Select * from trantype order by bt,name"
    Else
        mField_48 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_330.WindowTitle = 1
    ctl_330.Value = "ALL BOOK"
    ctl_330.WindowTitle = 1
    mField_4c = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_330.WindowTitle = ctl_330.WindowTitle
            ctl_330.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_330.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_330.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_330.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_330.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_330.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_330.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_330.Value = "DEBIT NOTE"
            End If
            If &H4F66C0 = rs_2c!bt Then
                ctl_330.Value = "CASH/BANK"
            End If
            ctl_330.WindowTitle = ctl_330.WindowTitle
            ctl_330.Value = rs_2c!bt
            ctl_330.Value = ("     " + rs_2c!Name)
        Else
            ctl_330.WindowTitle = ctl_330.Value
            ctl_330.Value = rs_2c!bt
            ctl_330.Value = ("     " + rs_2c!Name)
        End If
        ctl_330.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_4c = rs_2c
    Loop
    ctl_330.Value = 0
    ctl_330.Value = 3525
    ctl_330.Value = 0
End Sub

Private Sub Proc_01243e30()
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
    Call Error_Log("frmRegSelItem", "Proc_01243e30", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1244920()
    Dim sVar_4c As String
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_60 As String
    Dim sVar_68 As String
    sVar_4c = "'"
    Call GetPrintSetup()
    mField_58 = "'"
    sVar_4c = 0
    mField_48 = "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_44, "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno")
    Do
        If Not mField_44.EOF Then
            Do
                If mField_44!NameI = mField_44!itemcode Then
                    sVar_4c = "####0.000"
                    Call Proc_00705fd0()
                    sVar_54 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_5c = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_68 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_4c = 0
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
        sVar_4c = 0
    Loop
    sVar_4c = "####0.000"
    Call Proc_00705fd0()
    sVar_54 = "####0.000"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    mField_48 = "select c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name"
    Call OpenRecordset(mField_44, "select c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name")
    Do
        If Not mField_44.EOF Then
            sVar_4c = "####0.000"
            Call Proc_00705fd0()
            sVar_54 = "####0.000"
            Call Proc_00705fd0()
            sVar_60 = "#######0.00"
            Call Proc_00705fd0()
            sVar_4c = 0
            mField_44.MoveNext
        End If
    Loop
    sVar_4c = "####0.000"
    Call Proc_00705fd0()
    sVar_54 = "####0.000"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_12478b0()
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_60 As String
    Dim vVar_4c As Variant
    sVar_4c = "'"
    Call GetPrintSetup()
    mField_58 = vVar_4c
    sVar_4c = &H4F2078
    mField_48 = "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_44, "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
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
                    sVar_4c = &H4F2078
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
        sVar_4c = &H4F2078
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
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name"
    Call OpenRecordset(mField_44, "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & _
        gVar_18935bc & "' " & "group By c.name")
    Do
        If Not mField_44.EOF Then
            sVar_50 = "#######0.00"
            Call Proc_00705fd0()
            sVar_4c = &H4F2078
            mField_44.MoveNext
        End If
    Loop
    sVar_4c = "#######0.00"
    Call Proc_00705fd0()
End Sub
