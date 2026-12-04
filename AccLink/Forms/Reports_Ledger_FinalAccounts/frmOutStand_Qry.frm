VERSION 5.00
Begin VB.Form frmOutStand_Qry
   Caption         =   "frmOutStand_Qry"
   Begin VB.TextBox txt_prog_name
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin MSComctlLib.ProgressBar prg_338
   End
   Begin MSComctlLib.ProgressBar prg_340
   End
   Begin MSComctlLib.ProgressBar prg_350
   End
End
Attribute VB_Name = "frmOutStand_Qry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOutStand_Qry (Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 23)
' =============================================================================

Private mField_100 As Variant
Private mField_30 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_92 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_ba As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_12e7580()
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_1c = New ADODB.Recordset
    Set rs_18 = New ADODB.Recordset
    If prg_350 <> 0 Then
        gCon.Execute "Delete from TmpOutstanding"
        mField_c8 = "QueryHP"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, PayHist.BT AS BT1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, 0 AS bill_amt, PayHist.Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS TOTAL_amt, '' AS grp_flag, PayHist.VchDate AS payhist_vchdate, '2' AS MyOrder"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, PayHist.BT AS BT1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, 0 AS bill_amt, PayHist.Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS TOTAL_amt, '' AS grp_flag, PayHist.VchDate AS payhist_vchdate, '2' AS MyOrder" & _
            " FROM TmpSelectionAcc INNER JOIN (BillHist INNER JOIN PayHist ON (BillHist.BT = PayHist.BT2) AND (BillHist.VchNo = PayHist.VchNo) AND (BillHist.Tran_Type = PayHist.Tran_Type)) ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, PayHist.BT AS BT1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, 0 AS bill_amt, PayHist.Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS TOTAL_amt, '' AS grp_flag, PayHist.VchDate AS payhist_vchdate, '2' AS MyOrder" & _
            " FROM TmpSelectionAcc INNER JOIN (BillHist INNER JOIN PayHist ON (BillHist.BT = PayHist.BT2) AND (BillHist.VchNo = PayHist.VchNo) AND (BillHist.Tran_Type = PayHist.Tran_Type)) ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code" & _
            " where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & _
            Format(0, "yyyymmdd") & " "
        mField_c8 = "QueryNeha"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, '' AS bt1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, BillHist.Tran_amt AS bill_amt, '' AS Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS grp_flag, '' AS payhist_vchdate, '1' AS MyOrder, QueryOutstand_SUM.SumOfAdj_Amt AS Total_Amt"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, '' AS bt1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, BillHist.Tran_amt AS bill_amt, '' AS Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS grp_flag, '' AS payhist_vchdate, '1' AS MyOrder, QueryOutstand_SUM.SumOfAdj_Amt AS Total_Amt" & _
            " FROM (TmpSelectionAcc INNER JOIN BillHist ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code) INNER JOIN QueryOutstand_SUM ON (BillHist.BT = QueryOutstand_SUM.BT) AND (BillHist.ID_NO = QueryOutstand_SUM.ID_NO)"
        mField_cc = "SELECT BillHist.ID_NO, BillHist.BT, '' AS bt1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, BillHist.Tran_amt AS bill_amt, '' AS Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS grp_flag, '' AS payhist_vchdate, '1' AS MyOrder, QueryOutstand_SUM.SumOfAdj_Amt AS Total_Amt" & _
            " FROM (TmpSelectionAcc INNER JOIN BillHist ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code) INNER JOIN QueryOutstand_SUM ON (BillHist.BT = QueryOutstand_SUM.BT) AND (BillHist.ID_NO = QueryOutstand_SUM.ID_NO)" & _
            " where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & _
            Format(0, "yyyymmdd") & " "
        mField_c8 = "QueryUnAdj"
        mField_cc = " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder"
        mField_cc = " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder" & _
            " FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type)"
        If gDefaultTranType = "Payment" Then
        Else
            If gDefaultTranType = "Receipt" Then
                mField_cc = " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder" & _
                    " FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type)" & _
                    " Where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and eff.tran_type <> '00'))"
            End If
        End If
        mField_cc = " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder" & _
            " FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type)" & _
            " Where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and eff.tran_type <> '00'))" & _
            " AND (([EFF].[Tran_amt]-IIf(IsNull([QuerySumCr].[SumOfAdj_Amt]),0,[QuerySumCr].[SumOfAdj_Amt])) > 0)"
        mField_cc = " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder" & _
            " FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type)" & _
            " Where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and eff.tran_type <> '00'))" & _
            " AND (([EFF].[Tran_amt]-IIf(IsNull([QuerySumCr].[SumOfAdj_Amt]),0,[QuerySumCr].[SumOfAdj_Amt])) > 0)" & _
            " And (format(EFF.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & _
            Format(0, "yyyymmdd") & " "
        mField_c8 = "QueryOpPay"
        mField_cc = "SELECT OpPayhist.ID_NO, OpPayhist.BT, '' AS BT1, OpPayhist.VchNo AS Bill_No, OpPayhist.VchDate AS Bill_Date, OpPayhist.Acc_Code, 0 as bill_amt, 0 as adj_amt,  (TOTAL_AMT-ADJ_AMT) AS Pnd_Amt, '' as comp_nm, 0 as days, '' as agent_Name,'hp' as tran_type, 0 as Total_Amt, 0 as Grp_flag, Now as payhist_vchdate, '4' as MyOrder "
        mField_cc = "SELECT OpPayhist.ID_NO, OpPayhist.BT, '' AS BT1, OpPayhist.VchNo AS Bill_No, OpPayhist.VchDate AS Bill_Date, OpPayhist.Acc_Code, 0 as bill_amt, 0 as adj_amt,  (TOTAL_AMT-ADJ_AMT) AS Pnd_Amt, '' as comp_nm, 0 as days, '' as agent_Name,'hp' as tran_type, 0 as Total_Amt, 0 as Grp_flag, Now as payhist_vchdate, '4' as MyOrder " & _
            "FROM OpPayhist INNER JOIN TmpSelectionAcc ON OpPayhist.Acc_Code = TmpSelectionAcc.Acc_Code"
        mField_cc = "SELECT OpPayhist.ID_NO, OpPayhist.BT, '' AS BT1, OpPayhist.VchNo AS Bill_No, OpPayhist.VchDate AS Bill_Date, OpPayhist.Acc_Code, 0 as bill_amt, 0 as adj_amt,  (TOTAL_AMT-ADJ_AMT) AS Pnd_Amt, '' as comp_nm, 0 as days, '' as agent_Name,'hp' as tran_type, 0 as Total_Amt, 0 as Grp_flag, Now as payhist_vchdate, '4' as MyOrder " & _
            "FROM OpPayhist INNER JOIN TmpSelectionAcc ON OpPayhist.Acc_Code = TmpSelectionAcc.Acc_Code" & _
            " Where (([TOTAL_AMT] - [ADJ_AMT]) > 0)"
        gCon.Execute "insert into TmpOutstanding Select * from [QueryOutUnion]"
        gCon.Execute "update tmpoutstanding set yourorder = 1 where yourorder = 0"
        gCon.Execute "insert into TmpOutstanding Select * from [QueryUnAdj]"
        gCon.Execute "update TmpOutstanding set yourorder = 4 where yourorder = 0 "
        gCon.Execute "update TmpOutstanding set Adj_Amt = Total_Amt where Adj_Amt is null"
        gCon.Execute "update TmpOutstanding set Adj_Amt = 0 where isnull(Adj_amt)"
        gCon.Execute "update TmpOutstanding set Pnd_Amt = Bill_Amt - Adj_Amt "
        gCon.Execute "update TmpOutstanding set BT1 = BT where BT1 is null or BT1 = ''"
        gCon.Execute "insert into TmpOutstanding Select * from [QueryOpPay]"
        gCon.Execute "update tmpoutstanding set yourorder = 4 where yourorder = 0"
        rs_1c.Open "Select * from TmpSelectionAcc", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_1c.RecordCount) Then
            rs_1c.MoveFirst
            Do
                Do
                    If Not rs_1c.EOF Then
                        If Not (rs_1c.RecordCount) Then
                            gCon.Execute "INSERT INTO TmpOutstanding( Acc_Code, YourOrder) values ('" & _
                                rs_1c!acc_code & "',3)"
                        Else
                        End If
                        rs_18.Close
                    End If
                Loop
            Loop
        End If
        gCon.Execute "UPDATE TmpOutstanding INNER JOIN AccMst ON TmpOutstanding.Acc_Code = AccMst.Acc_code SET TmpOutstanding.Party_Name = [AccMst]![Name]"
    Else
    End If
    sSqlQuery = " Where (bt = 'PA' or bt = 'DN' or bt = 'SL' or (bt = 'JV' and dbcr = 'D' and eff.tran_type <> '00'))"
    sSqlQuery = "Select * from  tmpoutstanding where Acc_Code = '"
End Sub

Private Sub AddRecord_12e8e80()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_1c As Variant
    Call Proc_00703b80()
    mField_8c = "select * from control " & "where prog_name = 'SLVCHDOC'"
    Call OpenRecordset(mField_88, "select * from control " & "where prog_name = 'SLVCHDOC'")
    If Not (mField_88.RecordCount) Then
        mField_88.AddNew
        mField_88!prog_name = "SLVCHDOC"
        mField_88!no_1 = 0
        mField_88.Update
        mField_88.Requery
    End If
    If 1 = mField_88!no_1 Then
        mField_c4 = 65535
    End If
    mField_8c = "select * from addr"
    Call OpenRecordset(mField_7c, "select * from addr")
    If gDefaultTranType = "Payment" Then
        mField_8c = "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"
    Else
        mField_8c = vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"
    End If
    Set rs_28 = New ADODB.Recordset
    rs_28.Open vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_364.WindowTitle = 1
    ctl_364.Value = "ALL BOOK"
    ctl_364.WindowTitle = 1
    mField_92 = 1
    Do
        If rs_28!bt <> "" Then
            ctl_364.WindowTitle = ctl_364.WindowTitle
            ctl_364.Value = rs_28!bt
            If "SL" = rs_28!bt Then
                ctl_364.Value = "SALES"
            End If
            If "PU" = rs_28!bt Then
                ctl_364.Value = "PURCHASE"
            End If
            If "RE" = rs_28!bt Then
                ctl_364.Value = "RECEIPT"
            End If
            If "PA" = rs_28!bt Then
                ctl_364.Value = "PAYMENT"
            End If
            If "JV" = rs_28!bt Then
                ctl_364.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_28!bt Then
                ctl_364.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_28!bt Then
                ctl_364.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_28!bt Then
                ctl_364.Value = "CASH/BANK"
            End If
            ctl_364.WindowTitle = ctl_364.WindowTitle
            ctl_364.Value = rs_28!bt
            ctl_364.Value = ("     " + rs_28!Name)
        Else
            ctl_364.WindowTitle = ctl_364.Value
            ctl_364.Value = rs_28!bt
            ctl_364.Value = ("     " + rs_28!Name)
        End If
        ctl_364.Value = rs_28!tran_type
        rs_28.MoveNext
        mField_92 = rs_28
    Loop
    ctl_364.Value = 0
    ctl_364.Value = 3525
    ctl_364.Value = 0
    mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mField_48, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
    mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mField_4c, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and sys_flag <> 'Y' " & "order by name")
End Sub

Private Sub QueryData_12ec430()
    Dim vVar_34 As Variant
    If prg_338 <> 0 Then
        If gDefaultTranType = "Payment" Then
            mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' "
        Else
            mField_8c = vVar_34 & "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' "
        End If
        mField_8c = vVar_34 & "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & _
            "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mField_48, vVar_34 & "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & _
            "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_368.WindowTitle = 0
        ctl_368.Value = 0
        ctl_368.Value = 3800
        ctl_368.Value = 0
        Do
            If Not mField_48.EOF Then
                ctl_368.WindowTitle = ctl_368.WindowTitle
                ctl_368.Value = mField_48!acc_code
                ctl_368.Value = mField_48!Name
                ctl_368.Value = ""
                mField_48.MoveNext
            End If
        Loop
    End If
    If gDefaultTranType = "Payment" Then
        -228 = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') "
    Else
        -228 = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & _
            "where (acc_type = '01' or acc_type = '51') "
    End If
    -228 = "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & _
        "where (acc_type = '01' or acc_type = '51') " & "order by name"
    Call OpenRecordset(-256, "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & _
        "where (acc_type = '01' or acc_type = '51') " & "order by name")
    ctl_368.WindowTitle = 0
    ctl_368.Value = 0
    ctl_368.Value = 3200
    ctl_368.Value = 0
    Do
        If Not -256.EOF Then
            ctl_368.WindowTitle = ctl_368.WindowTitle
            ctl_368.Value = -256!grp_code
            ctl_368.Value = -256!Name
            ctl_368.Value = ""
            -256.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_012edbf0()
    Dim rs_94 As ADODB.Recordset
    Dim sVar_60 As String
    Dim sVar_68 As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim sVar_7c As String
    Dim vVar_60 As Variant
    Dim vVar_ec As Variant
    mField_8c = "select a.*,b.name AS ANAME,c.shortname " & "from tmpout a, accmst b, trantype c " & _
        "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & _
        "order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
    Set rs_94 = New ADODB.Recordset
    If rs_94 < 0 Then
        mField_8c = "select a.*,b.name AS ANAME,c.shortname,d.city " & _
            "from tmpout a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & _
            "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code " & _
            "order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
        Set rs_94 = New ADODB.Recordset
    End If
    sVar_60 = 0x51f864
    Call GetPrintSetup()
    mField_b0 = vVar_60
    Do
        If 1 <> 1 Then
            Call Proc_00998c10()
        End If
        Do
            If 1 = vVar_ec Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
                sVar_68 = "########.00"
                Call Proc_00705fd0()
                sVar_70 = "########.00"
                Call Proc_00705fd0()
                sVar_7c = "JV"
                Call Proc_00705fd0()
            End If
            If 2 = 0 Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
            End If
            If 4 = 0 Then
                sVar_60 = "########.00"
                Call Proc_00705fd0()
                sVar_68 = "########.00"
                Call Proc_00705fd0()
                sVar_74 = "JV"
                Call Proc_00705fd0()
            End If
        Loop
        sVar_60 = "########.00"
        Call Proc_00705fd0()
        sVar_68 = "########.00"
        Call Proc_00705fd0()
        sVar_70 = "########.00"
        Call Proc_00705fd0()
        Call Proc_00998c10()
        Call Proc_0070dde0()
    Loop
    Do
        Do
            If 1 <> 1 Then
                Call Proc_00998c10()
            End If
            Do
                If 1 = ctl_358.Text Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                    sVar_68 = "########.00"
                    Call Proc_00705fd0()
                    sVar_70 = "########.00"
                    Call Proc_00705fd0()
                    sVar_7c = "JV"
                    Call Proc_00705fd0()
                End If
                If 2 = 0 Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                End If
                If 4 = 0 Then
                    sVar_60 = "########.00"
                    Call Proc_00705fd0()
                    sVar_68 = "########.00"
                    Call Proc_00705fd0()
                    sVar_74 = "JV"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_60 = "########.00"
            Call Proc_00705fd0()
            sVar_68 = "########.00"
            Call Proc_00705fd0()
            sVar_70 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00998c10()
            Call Proc_0070dde0()
        Loop
    Loop
    sVar_60 = "########.00"
    Call Proc_00705fd0()
    sVar_68 = "########.00"
    Call Proc_00705fd0()
    sVar_70 = "########.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_012f5340()
    Dim rs_bc As ADODB.Recordset
    Dim sVar_88 As String
    Dim sVar_90 As String
    Dim sVar_98 As String
    Dim sVar_9c As String
    Dim sVar_a4 As String
    Dim vVar_114 As Variant
    mField_8c = "select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME " & _
        "from tmpout a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & _
        "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & _
        "order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"
    Set rs_bc = New ADODB.Recordset
    sVar_88 = 0x521e90
    Call GetPrintSetup()
    mField_b0 = 0x521e90
    Do
        Do
            If 1 <> 1 Then
                Call Proc_00998c10()
            End If
            Do
                If 1 = vVar_114 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                    sVar_90 = "########.00"
                    Call Proc_00705fd0()
                    sVar_98 = "########.00"
                    Call Proc_00705fd0()
                    sVar_a4 = "JV"
                    Call Proc_00705fd0()
                End If
                If 2 = 0 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                End If
                If 4 = 0 Then
                    sVar_88 = "########.00"
                    Call Proc_00705fd0()
                    sVar_90 = "########.00"
                    Call Proc_00705fd0()
                    sVar_9c = "JV"
                    Call Proc_00705fd0()
                End If
            Loop
            sVar_88 = "########.00"
            Call Proc_00705fd0()
            sVar_90 = "########.00"
            Call Proc_00705fd0()
            sVar_98 = "########.00"
            Call Proc_00705fd0()
            Call Proc_00998c10()
            Call Proc_0070dde0()
        Loop
        sVar_88 = "########.00"
        Call Proc_00705fd0()
        sVar_90 = "########.00"
        Call Proc_00705fd0()
        sVar_98 = "########.00"
        Call Proc_00705fd0()
    Loop
    sVar_88 = "########.00"
    Call Proc_00705fd0()
    sVar_90 = "########.00"
    Call Proc_00705fd0()
    sVar_98 = "########.00"
    Call Proc_00705fd0()
End Sub

Private Sub Proc_012fa480()
    Dim rs_1c As ADODB.Recordset
    Set rs_1c = New ADODB.Recordset
End Sub
