VERSION 5.00
Begin VB.Form frmPcl
   Caption         =   "frmPcl"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_334
   End
End
Attribute VB_Name = "frmPcl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPcl (Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_100 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5a As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_830a90(ByRef pArg1 As Variant)
    Dim sVar_40 As String
    Dim vVar_20 As Variant
    Dim vVar_e0 As Variant
    mField_54 = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_54 = "select * from ldr1"
    Call OpenRecordset(mSql, "select * from ldr1")
    mField_5c = ""
    Do
        If VBGlobal <= VBGlobal Then
            If ctl_324.Value <> "Y" Then
                mField_5c = "'" & ctl_324.Value & "'"
                vVar_20 = ctl_324.Value
            End If
            mField_5a = 1
        End If
    Loop
    MsgBox "Selection Must Be Less Then 6", 64, "Message"
    mField_5c = Trim(mField_5c)
    If Len(Trim(mField_5c)) > 2 Then
        mField_5c = Left(Trim(mField_5c), Len(Trim(mField_5c)))
    End If
    Do
        If Me <= Me Then
            If ctl_328.Value <> "Y" Then
                mField_60 = "'" & Format(ctl_328.Value, "O") & "'"
                mField_64 = "({INF.bt} = '" & ctl_328.Value & "' and {INF.tran_type} = '" & _
                    Format(ctl_328.Value, "O") & "') or "
            End If
        End If
    Loop
    mField_60 = Trim("'" & Format(ctl_328.Value, "O") & "'")
    mField_64 = Trim("({INF.bt} = '" & ctl_328.Value & "' and {INF.tran_type} = '" & _
        Format(ctl_328.Value, "O") & "') or ")
    If Len(Trim("'" & Format(ctl_328.Value, "O") & "'")) > 2 Then
        mField_60 = Left(Trim("'" & Format(ctl_328.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_328.Value, "O") & "'")))
    End If
    If Len(Trim("({INF.bt} = '" & ctl_328.Value & "' and {INF.tran_type} = '" & Format(ctl_328.Value, "O") & "') or ")) > 2 Then
        mField_64 = 0x5053b4 & Left(Trim("({INF.bt} = '" & ctl_328.Value & "' and {INF.tran_type} = '" & _
            Format(ctl_328.Value, "O") & "') or "), Len(Trim("({INF.bt} = '" & ctl_328.Value & _
            "' and {INF.tran_type} = '" & Format(ctl_328.Value, "O") & "') or "))) & ")"
    End If
    Do
        If ctl_320.Value <> "Y" Then
            mSql.AddNew
            mSql!acc_code = ctl_320.Value
            mSql.Update
        End If
    Loop
    If Not (mSql.RecordCount) Then
        MsgBox "Invalid Selection", 64, "Message"
    Else
        mSql.Requery
        If pArg1 <= 1 Then
            CrystalReport_334.Value = gConStr
            CrystalReport_334.UserName = "admin"
            CrystalReport_334.Password = "Invalid Selection" & gDbPassword
            CrystalReport_334.DataFiles(0) = gDataPath & "Accurate.mdb"
            CrystalReport_334.ReportFileName = App.Path & "\Reports\PCL.rpt"
            CrystalReport_334.SelectionFormula = 0x5053b4 & Left(Trim("({INF.bt} = '" & ctl_328.Value & _
                "' and {INF.tran_type} = '" & Format(ctl_328.Value, "O") & _
                "') or "), Len(Trim("({INF.bt} = '" & ctl_328.Value & "' and {INF.tran_type} = '" & _
                Format(ctl_328.Value, "O") & "') or "))) & ")" & " and ({inf.taxcode} in [" & _
                Left(Trim(mField_5c), Len(Trim(mField_5c))) & "]) and isnull({INF.CFORM_no})"
            CrystalReport_334.Value = "CompName =  '" & gCompName & "'"
            CrystalReport_334.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
            CrystalReport_334.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & _
                gCompCity & "'"
            CrystalReport_334.Value = vVar_e0
            sVar_40 = 0x505570
            Call Proc_007171b0()
            CrystalReport_334.Action = 1
        End If
    End If
End Sub

Private Sub QueryData_832ca0()
    Call Proc_00703b80()
    mField_54 = "select * from addr "
    Call OpenRecordset(mField_48, "select * from addr ")
    mField_54 = "select * from taxcode order by name"
    Call OpenRecordset(mRsAux, "select * from taxcode order by name")
    ctl_324.WindowTitle = 0
    ctl_324.Value = 800
    ctl_324.Value = 2600
    ctl_324.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsAux!taxcode
            ctl_324.Value = mRsAux!Name
            mRsAux.MoveNext
        End If
    Loop
End Sub

Private Sub AddRecord_834f70()
    mField_60 = ""
    mField_64 = ""
    mField_5a = 1
    Do
        If ctl_328.Value <> "Y" Then
            mField_60 = "'" & Format(ctl_328.Value, "O") & "'"
            mField_64 = "(PTH.bt = '" & ctl_328.Value & "' and PTH.tran_type = '" & _
                Format(ctl_328.Value, "O") & "') or "
        End If
        mField_5a = 1
    Loop
    mField_60 = Trim("'" & Format(ctl_328.Value, "O") & "'")
    mField_64 = Trim("(PTH.bt = '" & ctl_328.Value & "' and PTH.tran_type = '" & Format(ctl_328.Value, "O") & _
        "') or ")
    If Len(Trim("'" & Format(ctl_328.Value, "O") & "'")) > 2 Then
        mField_60 = Left(Trim("'" & Format(ctl_328.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_328.Value, "O") & "'")))
    End If
    If Len(Trim("(PTH.bt = '" & ctl_328.Value & "' and PTH.tran_type = '" & Format(ctl_328.Value, "O") & "') or ")) > 2 Then
        mField_64 = 0x5053b4 & Left(Trim("(PTH.bt = '" & ctl_328.Value & "' and PTH.tran_type = '" & _
            Format(ctl_328.Value, "O") & "') or "), Len(Trim("(PTH.bt = '" & ctl_328.Value & _
            "' and PTH.tran_type = '" & Format(ctl_328.Value, "O") & "') or "))) & ")"
    End If
    Do
        If Me <= Me Then
            If ctl_320.Value <> "Y" Then
                mSql.AddNew
                mSql!acc_code = ctl_320.Value
                mSql.Update
            End If
            mField_5a = 1
        End If
    Loop
    If gVar_18935b4 = "" Then
        MsgBox "Invalid Selection", 64, "Message"
    Else
        mSql.Requery
    End If
End Sub

Private Sub QueryData_836450()
    Dim rs_24 As ADODB.Recordset
    Dim vVar_7c As Variant
    If gDefaultTranType = "CashBank" Then
        mField_54 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mField_44, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_328.WindowTitle = 1
        ctl_328.Value = "ALL CASH / BANK"
        Do
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = mField_44!Name
            ctl_328.Value = 0x4f66c0
            mField_44.MoveNext
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_54 = "Select * from trantype order by bt,name"
    Else
        "Sales".Value = vVar_7c
        "Purchase".Value = 4
        "Purchase".Value = gDefaultTranType
        mField_54 = "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"
        mField_54 = "Purchase" & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"
        mField_54 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.WindowTitle = 1
    ctl_328.Value = "ALL BOOK"
    ctl_328.WindowTitle = 1
    mField_6c = ""
    mField_58 = 1
    Do
        ctl_328.WindowTitle = ctl_328.WindowTitle
        ctl_328.Value = rs_24!bt
        If "SL" = rs_24!bt Then
            ctl_328.Value = "SALES"
        End If
        If "PU" = rs_24!bt Then
            ctl_328.Value = "PURCHASE"
        End If
        If "RE" = rs_24!bt Then
            ctl_328.Value = "RECEIPT"
        End If
        If "PA" = rs_24!bt Then
            ctl_328.Value = "PAYMENT"
        End If
        If "JV" = rs_24!bt Then
            ctl_328.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_24!bt Then
            ctl_328.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_24!bt Then
            ctl_328.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_24!bt Then
            ctl_328.Value = "CASH/BANK"
        End If
        mField_6c = rs_24!bt
        ctl_328.WindowTitle = ctl_328.WindowTitle
        ctl_328.Value = rs_24!bt
        ctl_328.Value = ("     " + rs_24!Name)
        ctl_328.Value = rs_24!tran_type
        ctl_328.WindowTitle = ctl_328.Value
        ctl_328.Value = rs_24!bt
        ctl_328.Value = ("     " + rs_24!Name)
        ctl_328.Value = rs_24!tran_type
        ctl_328.Value = rs_24!ShortName
        rs_24.MoveNext
        mField_58 = rs_24
    Loop
    ctl_328.Value = 0
    ctl_328.Value = 3400
    ctl_328.Value = 0
End Sub

Private Sub QueryData_839460()
    Dim vVar_14 As Variant
    Dim vVar_18 As Variant
    If gDefaultTranType = "Purchase" Then
        mField_54 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and (acc_type = '02' or acc_type = '01') " & "  and sys_flag <> 'Y' " & "order by name"
        mField_54 = "Select * from accmst " & _
            "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    Else
        mField_54 = vVar_18 & vVar_14 & "  and (acc_type = '01'  or acc_type = '02')" & _
            "  and sys_flag <> 'Y' " & "order by name"
        mField_54 = "Select * from accmst " & _
            "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & _
            "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    End If
    Call OpenRecordset(mField_44, "Select * from accmst " & _
        "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name")
    ctl_320.WindowTitle = 0
    ctl_320.Value = 0
    ctl_320.Value = 3200
    ctl_320.Value = 0
    Do
        If Not mField_44.EOF Then
            ctl_320.WindowTitle = ctl_320.WindowTitle
            ctl_320.Value = mField_44!acc_code
            ctl_320.Value = mField_44!Name
            ctl_320.Value = ""
            mField_44.MoveNext
        End If
    Loop
End Sub
