VERSION 5.00
Begin VB.Form frmMhiYera
   Caption         =   "frmMhiYera"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSComctlLib.ProgressBar prg_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmMhiYera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMhiYera (Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_01823520()
    If Not ("" = Trim(CrystalReport1)) Then
        mRsAux.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
        mField_70 = CrystalReport1!acc_code
    End If
End Sub

Private Sub Proc_01823910()
    If Not ("" = Trim(ctl_320)) Then
        If Not (0x4fe388 = Trim(ctl_320.Value)) Then
            mRs.MoveFirst
            MsgBox "Item Not Found", 64, "Message"
            mRsAux.Find "acc_code = '" & ctl_320!acc_code & "'"
        End If
    End If
End Sub

Private Sub PrintReport_18243b0()
    Dim rs_1c As ADODB.Recordset
    Dim vVar_34 As Variant
    Call Proc_00703b80()
    mField_48 = "select * from addons " & "where trim(fieldname) = 'SGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'SGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mSql = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'SGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'SGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mSql = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'CGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'CGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_52 = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'CGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'CGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_52 = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'IGST'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'IGST'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_54 = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'IGST'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'IGST'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_54 = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'GVAT'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'GVAT'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_4c = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'GVAT'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'GVAT'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_4c = rs_1c!addons
        End If
    End If
    mField_48 = "select * from addons " & "where trim(fieldname) = 'ADDVAT'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from addons " & "where trim(fieldname) = 'ADDVAT'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        mField_4e = rs_1c!addons
    End If
    If rs_1c!addons = 0 Then
        mField_48 = "select * from addons " & "where trim(name) = 'ADD VAT'"
        Set rs_1c = New ADODB.Recordset
        rs_1c.Open "select * from addons " & "where trim(name) = 'ADD VAT'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            mField_4e = rs_1c!addons
        End If
    End If
    mField_48 = "select * from accmst " & "order by name,acc_Code"
    Call OpenRecordset(mRsAux, "select * from accmst " & "order by name,acc_Code")
    CrystalReport1.Value = vVar_34
    CrystalReport1.ReportFileName = "acc_code"
    CrystalReport1.Value = vVar_34
    mField_48 = "select * from item " & "order by name"
    Call OpenRecordset(mRs, "select * from item " & "order by name")
    ctl_320.ReportFileName = "Itemcode"
End Sub

Private Sub Proc_018258b0()
    On Error Resume Next
End Sub

Private Sub QueryData_18259c0()
    Dim rs_20 As ADODB.Recordset
    ctl_318.WindowTitle = 1
    ctl_318.Value = "Vch.No"
    ctl_318.Value = "Date"
    ctl_318.Value = "Party"
    ctl_318.Value = "Pur.Qty"
    ctl_318.Value = "Stk.Qty"
    ctl_318.Value = "Basic Rate"
    ctl_318.Value = "TOTAL"
    ctl_318.Value = "GST %"
    ctl_318.Value = 3000
    mField_48 = "select * from comploc " & "where companyno = " & CStr("select * from comploc " & _
        "where companyno = ") & " " & "order by location"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from comploc " & "where companyno = " & CStr("select * from comploc " & _
        "where companyno = ") & " " & "order by location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        Do
            Call OpenConnection()
            If rs_20!location <> 0 Then
                mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                    "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                    "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                    "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                    "  and a.bt = 'PU' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                    Format(ctl_31c.Value, "yyyymmdd") & "' "
                If "" <> Trim(CrystalReport1.Value) Then
                    mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                        "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                        "  and a.bt = 'PU' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                        Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' "
                End If
                mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                    "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                    "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                    "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                    "  and a.bt = 'PU' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                    Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & _
                    "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & _
                    "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
                    "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_320.Value & " " & _
                    "  and a.bt = 'MA' "
                If "" <> Trim(CrystalReport1.Value) Then
                    mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                        "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                        "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                        Format(ctl_31c.Value, "yyyymmdd") & "' "
                    If "" <> Trim(CrystalReport1.Value) Then
                        mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                            "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                            "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                            "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                            Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & _
                            "' "
                    End If
                    mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                        "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                        "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                        "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                        Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & _
                        "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & _
                        "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
                        "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_320.Value & " " & _
                        "  and a.bt = 'ML' "
                    If "" <> Trim(CrystalReport1.Value) Then
                        mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                            "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & _
                            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                            "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                            "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                            Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & _
                            "' " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & _
                            "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
                            "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_320.Value & " " & _
                            "  and a.bt = 'ML' " & "  and b.acc_code = '" & mField_70 & "' "
                    End If
                End If
            End If
            mField_48 = "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & _
                "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & _
                "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & _
                "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & _
                "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & _
                "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'ML' " & "  and b.acc_code = '" & _
                mField_70 & "' " & "order by 1,2"
            Call OpenRecordsetCon(mRsCheck, "select b.refdate,b.refno,a.*,b.vchdate,c.name " & _
                "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & _
                "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & _
                ctl_320.Value & " " & "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & _
                Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & _
                "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & _
                "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & _
                "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'ML' " & "  and b.acc_code = '" & _
                mField_70 & "' " & "order by 1,2", gConTarget)
            Do
                ctl_318.WindowTitle = ctl_318.WindowTitle
                If "" = Trim(mRsCheck!refno) Then
                    ctl_318.Value = mRsCheck!VchNo
                Else
                    ctl_318.Value = mRsCheck!refno
                End If
                ctl_318.Value = Format(mRsCheck!refdate, "dd/mm/yy")
                ctl_318.Value = mRsCheck!Name
                ctl_318.Value = mRsCheck!tran_qty
                If 0 > mRsCheck!tran_qty Then
                    ctl_318.Value = CStr(0)
                Else
                    ctl_318.Value = mRsCheck!tran_qty
                End If
                ctl_318.Value = mRsCheck!unit_rate
                ctl_318.Value = mRsCheck!entry_rate
                If mField_4c <> 0 Then
                    mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                        "  and id_no = '" & mRsCheck!id_no & "' "
                    Call OpenRecordsetCon(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & _
                        "' " & "  and id_no = '" & mRsCheck!id_no & "' ", gConTarget)
                    If Not (mField_44.RecordCount) Then
                        mField_44.MoveFirst
                    End If
                End If
                If mSql <> 0 Then
                    mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                        "  and id_no = '" & mRsCheck!id_no & "' "
                    Call OpenRecordsetCon(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & _
                        "' " & "  and id_no = '" & mRsCheck!id_no & "' ", gConTarget)
                    If Not (mField_44.RecordCount) Then
                        mField_44.MoveFirst
                        If Not mRsCheck.EOF Then
                            mField_68 = mRsCheck!bt
                        End If
                        If Not mRsCheck.EOF Then
                            mField_6a = mRsCheck!uom
                        End If
                    End If
                End If
                If mField_54 <> 0 Then
                    mField_48 = "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & _
                        "  and id_no = '" & mRsCheck!id_no & "' "
                    Call OpenRecordsetCon(mField_44, "select * from pthl " & "where bt = '" & mRsCheck!bt & _
                        "' " & "  and id_no = '" & mRsCheck!id_no & "' ", gConTarget)
                    If Not (mField_44.RecordCount) Then
                        mField_44.MoveFirst
                        If Not mRsCheck.EOF Then
                            mField_6c = mRsCheck!uom
                        End If
                    End If
                End If
                ctl_318.Value = mRsCheck!id_no
                ctl_318.Value = CStr(0)
                mRsCheck.MoveNext
            Loop
        Loop
    Loop
End Sub
