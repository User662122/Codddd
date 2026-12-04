VERSION 5.00
Begin VB.Form frmMpi
   Caption         =   "frmMpi"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmMpi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMpi (Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_7a83d0()
    mRsTemp = "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & _
        "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & _
        "where bt = '" & IIf(0, "PU", "SL") & "' "
    Me = "select format(a.vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(a.vchdate,'MMMM - YY') as [MMMM-YY], " & _
        "       sum(a.goodamt) as [GROSS],sum(a.addamt) as [ADD] ,sum(a.lessamt) as [LESS], " & _
        "       sum(a.netamt) as [NET], sum(b.SGST) as [SGST], " & _
        "       sum(b.CGST) as [CGST], sum(b.IGST) as [IGET] " & " " & _
        "from pth a, querAddonPthlPthCrossTab b " & "where a.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "
    If "" <> Trim(ctl_318.Value) Then
        Me = "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & _
            "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
            "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & _
            "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & mRsCheck!tran_type & "' "
    End If
    mRsTemp = "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & _
        "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & _
        "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "group by format(a.vchdate,'YYYYMM'),format(a.vchdate,'MMMM - YY') " & "Union " & _
        "select '999999','TOTAL ',sum(a.goodamt),sum(a.addamt),sum(a.lessamt),sum(a.netamt), sum(b.SGST), sum(b.CGST), sum(b.IGST) " & _
        " " & "from pth a, querAddonPthlPthCrossTab b " & "where a.bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "
    If "" <> Trim(ctl_318.Value) Then
        mRsTemp = "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & _
            "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
            "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & _
            "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & mRsCheck!tran_type & "' " & _
            "  and a.tran_type = '" & mRsCheck!tran_type & "' "
    End If
    mRsTemp = "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & _
        "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & _
        "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & mRsCheck!tran_type & "' " & _
        "  and a.tran_type = '" & mRsCheck!tran_type & "' " & "order by 1"
    mRsTemp = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
        "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
        "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
        "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
        "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno "
    If "" <> Trim(ctl_318.Value) Then
        Me = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
            "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
            "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
            "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
            "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
            "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
            "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
            "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & _
            IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
            "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & _
            "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno " & _
            "       and a.tran_type = '" & mRsCheck!tran_type & "' "
    End If
    Me = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
        "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
        "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
        "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
        "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno " & _
        "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union "
    mRsTemp = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
        "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
        "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
        "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
        "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno " & _
        "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "select '999999' as [YYYYMM], " & "       'TOTAL' as [MMMM-YY], " & _
        "       sum(goodamt) as [GROSS], " & "       sum(addamt) as [ADD] , " & _
        "       sum(lessamt) as [LESS], " & "       sum(netamt)  as [NET], " & _
        "       sum(SGST) AS [SGST1] , " & "       sum(CGST) AS [CGST1] , " & _
        "       sum(IGST) AS [IGST1] , " & "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno "
    If "" <> Trim(ctl_318.Value) Then
        mRsTemp = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
            "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
            "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
            "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
            "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
            "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
            "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
            "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & _
            IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
            "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & _
            "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno " & _
            "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
            ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
            "      and a.tran_type = '" & mRsCheck!tran_type & "' "
    End If
    mRsTemp = "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
        "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
        "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
        "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
        "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno " & _
        "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "      and a.tran_type = '" & mRsCheck!tran_type & "' " & _
        "group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") "
    Call OpenRecordset(mRs, "select format(vchdate,'YYYYMM') as [YYYYMM], " & _
        "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & _
        "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & _
        "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & _
        "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & _
        "       sum(tranqty) As TRAN_QTY " & "From " & "(" & _
        "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & _
        "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & _
        "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & _
        "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & _
        "      and a.vchno = c.vchno " & _
        "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & _
        "      and a.tran_type = '" & mRsCheck!tran_type & "' " & _
        "group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & _
        ") ")
    If Not (mRs.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    End If
End Sub

Private Sub Proc_007abab0()
    If mRsCheck.RecordCount > 0 Then
        mRsCheck.MoveFirst
    Else
        MsgBox "Transection Type Not Define", 0
    End If
    mRsCheck.Find "name = '" & ctl_318.Value & "'"
    If mRsCheck.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    End If
End Sub

Private Sub Proc_007abe60()
    Dim sVar_20 As String
    Dim sVar_24 As String
    sVar_24 = 0
    sVar_20 = 0
    Call ExportGridToExcel()
End Sub

Private Sub DeleteRecord_7ac090()
    Dim vVar_30 As Variant
    Dim vVar_d0 As Variant
    mRsTemp = "delete from tmpgraph"
    gCon.Execute "delete from tmpgraph"
    mRsTemp = "select * from tmpgraph"
    Call OpenRecordset(mRsAux, "select * from tmpgraph")
    mRs.MoveFirst
    Do
        Do
            If -452 <> 0 Then
                mRsAux.AddNew
                mRsAux!field_1 = Format("TOTAL" <> Trim(0.Fields(1)), 0x4fb094) & mRs.Fields(1)
                mRsAux!field_2 = mRs.Fields(5)
                mRsAux.Update
            End If
        Loop
    Loop
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = mRs.Fields(5) & gDbPassword
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\salPurGrapth.rpt"
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport1.Value = "mChrttitle =  'Monthly " & gDefaultTranType & " Report'"
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_d0
    CrystalReport1.Value = vVar_30
    CrystalReport1.Value = vVar_d0
    CrystalReport1.Action = 1
End Sub

Private Sub PrintReport_7ad3f0()
    Dim rs_28 As ADODB.Recordset
    Call Proc_00703b80()
    mField_44 = "SL"
    mRsTemp = "Select * from trantype " & "where bt = '" & "SL" & "' " & "order by bt,name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from trantype " & "where bt = '" & "SL" & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_318.ReportFileName = 0x4f783c
End Sub
