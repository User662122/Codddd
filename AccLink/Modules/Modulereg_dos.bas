Attribute VB_Name = "Modulereg_dos"
Option Explicit

' =============================================================================
' Module/Object : Modulereg_dos (Modules/Modulereg_dos.bas)
' SQL/ADO Procs : 23 (Total Procedures in Binary: 25)
' =============================================================================

Private Sub DeleteRecord_993de0(ByRef pArg1 As Variant)
    Dim rs_5c As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim sSql_7c As String
    Call OpenRecordset(rs_5c, "Select * from accmst " & _
        "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & _
        "order by name")
    sSql_7c = "delete from tmpprn1"
    gCon.Execute "delete from tmpprn1"
    sSql_7c = "select * from tmpprn1 "
    Call OpenRecordset(rs_a4, "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & _
        "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & _
        "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & _
        "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(pArg1.Value, "yyyymmdd") & "' " & _
        "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno")
    Call OpenRecordset(rs_a4, "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & _
        "where a.acc_code in (select acc_code from ldr1) " & _
        "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 ")
End Sub

Private Sub Proc_00999cc0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    If pArg3 = 0 Then
        MsgBox "Print File Name : " & gVar_189326c, 0
        Call Proc_01034bf0()
    Else
        Call Proc_01034bf0()
    End If
End Sub

Private Sub QueryData_99a130(ByRef pArg1 As Variant)
    Dim rs_24 As ADODB.Recordset
    Dim rs_34 As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Dim rs_60 As ADODB.Recordset
    Dim rs_64 As ADODB.Recordset
    Dim rs_88 As ADODB.Recordset
    Dim rs_8c As ADODB.Recordset
    Dim sSql_b8 As String
    Dim sVar_cc As String
    Dim sVar_d4 As String
    Dim vVar_178 As Variant
    Dim vVar_44 As Variant
    sSql_b8 = "select * from company"
    Set rs_38 = New ADODB.Recordset
    Call OpenRecordset(rs_38, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_64, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_8c = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_8c, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_34 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_34, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type, sum(PTHL.Amount) AS [Total] " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type " & _
        "UNION  " & "SELECT AddOns1.AddOns, AddOns1.NAME,PTHL1.type, sum(PTHL1.Amount) AS [Total] " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type")
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Set rs_24 = New ADODB.Recordset
    Call OpenRecordset(rs_24, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_64!acc_code & "'")
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Set rs_60 = New ADODB.Recordset
    Call OpenRecordset(rs_60, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_64!acc_code & "'")
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Set rs_88 = New ADODB.Recordset
    Call OpenRecordset(rs_88, "select name from AgentMst " & " where AgentCode=" & rs_64!AgentCode)
    sVar_cc = "5406.10"
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
    If Not rs_88.BOF Then
    Else
        If rs_88 = 0 Then
            Set rs_88 = New ADODB.Recordset
        End If
    End If
    Call Proc_0070c930()
    If rs_24 = 0 Then
        Set rs_24 = New ADODB.Recordset
    End If
    If rs_60 = 0 Then
        Set rs_60 = New ADODB.Recordset
    End If
    If rs_60 = 0 Then
        Set rs_60 = New ADODB.Recordset
    End If
    If rs_60.EOF Then
        If rs_60 = 0 Then
            Set rs_60 = New ADODB.Recordset
        End If
        If rs_60 = 0 Then
            Set rs_60 = New ADODB.Recordset
        End If
        If rs_60 = 0 Then
            Set rs_60 = New ADODB.Recordset
        End If
        If rs_60 = 0 Then
            Set rs_60 = New ADODB.Recordset
        End If
    Else
        Call Proc_0070c930()
    End If
    Call Proc_0070c930()
    If rs_8c = 0 Then
        Set rs_8c = New ADODB.Recordset
    End If
    rs_8c.MoveFirst
    Do
        Do
            If rs_8c = 0 Then
                Set rs_8c = New ADODB.Recordset
            End If
            If Not rs_8c.EOF Then
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                Call Proc_0070c930()
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
                If rs_8c = 0 Then
                    Set rs_8c = New ADODB.Recordset
                End If
            End If
        Loop
    Loop
    Call Proc_0070c930()
    Do
        If rs_34 = 0 Then
            Set rs_34 = New ADODB.Recordset
        End If
        If Not rs_34.EOF Then
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            vVar_44 = rs_34!Type & " " & rs_34!Name
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            If rs_34!Type <> 0 Then
                If rs_34 = 0 Then
                    Set rs_34 = New ADODB.Recordset
                End If
            Else
                Set rs_34 = New ADODB.Recordset
            End If
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            rs_34.MoveNext
        End If
    Loop
    Do
        If rs_34 = 0 Then
            Set rs_34 = New ADODB.Recordset
        End If
        If Not rs_34.EOF Then
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            If 1 = rs_34!addons Then
                If rs_34 = 0 Then
                    Set rs_34 = New ADODB.Recordset
                End If
                If rs_34 < 0 Then
                    If 2 = rs_34!addons Then
                        If rs_34 = 0 Then
                            Set rs_34 = New ADODB.Recordset
                        End If
                    Else
                        If 3 = rs_34!addons Then
                            If rs_34 = 0 Then
                                Set rs_34 = New ADODB.Recordset
                            End If
                        Else
                            If 4 = rs_34!addons Then
                                Set rs_34 = New ADODB.Recordset
                            Else
                                Set rs_34 = New ADODB.Recordset
                            End If
                            If rs_34 < 0 Then
                                Set rs_34 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
            End If
            If rs_34 = 0 Then
                Set rs_34 = New ADODB.Recordset
            End If
            rs_34.MoveNext
        End If
    Loop
    sVar_d4 = "######0"
    Call Proc_00705fd0()
    Do
        If 1 <= vVar_178 Then
            sVar_d4 = "######0"
            Call Proc_00705fd0()
        End If
    Loop
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_64 = 0 Then
        Set rs_64 = New ADODB.Recordset
    End If
    If rs_8c = 0 Then
        Set rs_8c = New ADODB.Recordset
    End If
    If rs_34 = 0 Then
        Set rs_34 = New ADODB.Recordset
    End If
    If rs_24 = 0 Then
        Set rs_24 = New ADODB.Recordset
    End If
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
End Sub

Private Sub QueryData_9a1fe0(ByRef pArg1 As Variant)
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim sSql_24 As String
    Set rs_18 = New ADODB.Recordset
    Call OpenRecordset(rs_18, "select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,c.acc_code as PartyCode,a.qty,a.value " & _
        " from jobissue a,item b,accmst c " & " where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code " & _
        " and a.BILLNO='" & pArg1 & "'")
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    MsgBox "Issue Doc not found", 0
    sSql_24 = "select * from company"
    Set rs_20 = New ADODB.Recordset
    Call OpenRecordset(rs_20, "select * from company")
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    Set rs_14 = New ADODB.Recordset
    Call OpenRecordset(rs_14, "select * from AccMst where acc_code='" & 0!partycode & "'")
    If rs_14 = 0 Then
        Set rs_14 = New ADODB.Recordset
    End If
    Set rs_1c = New ADODB.Recordset
    Call OpenRecordset(rs_1c, "select * from addr where acc_code='" & rs_14!acc_code & "'")
    Call Proc_0070c930()
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_14 = 0 Then
        Set rs_14 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_1c = 0 Then
        Set rs_1c = New ADODB.Recordset
    End If
    If rs_1c = 0 Then
        Set rs_1c = New ADODB.Recordset
    End If
    If Not rs_1c.EOF Then
        Call Proc_0070c930()
    Else
        Call Proc_0070c930()
        If rs_1c = 0 Then
            Set rs_1c = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_1c = 0 Then
            Set rs_1c = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_1c = 0 Then
            Set rs_1c = New ADODB.Recordset
        End If
        Call Proc_0070c930()
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_20 = 0 Then
        Set rs_20 = New ADODB.Recordset
    End If
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    If rs_14 = 0 Then
        Set rs_14 = New ADODB.Recordset
    End If
    If rs_1c = 0 Then
        Set rs_1c = New ADODB.Recordset
    End If
End Sub

Private Sub QueryData_9a4850(ByRef pArg1 As Variant)
    Dim rs_38 As ADODB.Recordset
    Dim rs_44 As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim rs_54 As ADODB.Recordset
    Dim rs_58 As ADODB.Recordset
    Dim rs_68 As ADODB.Recordset
    Dim rs_6c As ADODB.Recordset
    Dim rs_98 As ADODB.Recordset
    Dim sSql_74 As String
    Dim sVar_60 As String
    Dim sVar_a4 As String
    Dim sVar_b0 As String
    Dim sVar_c4 As String
    Dim sVar_d0 As String
    Dim sVar_e4 As String
    Dim sVar_f0 As String
    sSql_74 = "select * from company"
    Set rs_48 = New ADODB.Recordset
    Call OpenRecordset(rs_48, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_58 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_58, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT= '" & _
        IIf(0, "PU", "SL") & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_6c = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_6c, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_44 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_44, "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & _
        "FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & _
        "WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 ) " & _
        "  AND PTHL.AddOns=[AddOns].[ADDONS]" & " AND PTHL.BT= '" & IIf(0, "PU", "SL") & _
        "' and  PTHL.ID_NO='" & pArg1 & "'")
    Set rs_98 = New ADODB.Recordset
    Call OpenRecordset(rs_98, "select * from takadet " & "where id_no='" & pArg1 & "' " & "order by line_no,line")
    If rs_58 = 0 Then
        Set rs_58 = New ADODB.Recordset
    End If
    Set rs_38 = New ADODB.Recordset
    Call OpenRecordset(rs_38, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_58!acc_code & "'")
    If rs_58 = 0 Then
        Set rs_58 = New ADODB.Recordset
    End If
    Set rs_54 = New ADODB.Recordset
    Call OpenRecordset(rs_54, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_58!acc_code & "'")
    If rs_58 = 0 Then
        Set rs_58 = New ADODB.Recordset
    End If
    Set rs_68 = New ADODB.Recordset
    Call OpenRecordset(rs_68, "select name from AgentMst " & " where AgentCode=" & rs_58!AgentCode)
    sVar_60 = "M.M. Fabrics Gray"
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_58 = 0 Then
        Set rs_58 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_58 = 0 Then
        Set rs_58 = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_54.BOF Then
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
    Else
        Call Proc_0070c930()
    End If
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_54.BOF Then
        If rs_54 = 0 Then
            Set rs_54 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
    Else
        Call Proc_0070c930()
    End If
    If rs_68 = 0 Then
        Set rs_68 = New ADODB.Recordset
    End If
    If rs_68 = 0 Then
        Set rs_68 = New ADODB.Recordset
    End If
    If rs_68.BOF Then
        If rs_68 = 0 Then
            Set rs_68 = New ADODB.Recordset
        End If
        Call Proc_0070c930()
    Else
        Call Proc_0070c930()
    End If
    Call Proc_0070c930()
    If rs_6c = 0 Then
        Set rs_6c = New ADODB.Recordset
    End If
    Call Proc_0070c930()
    If rs_98 = 0 Then
        Set rs_98 = New ADODB.Recordset
    End If
    If rs_98.RecordCount > 0 Then
        If rs_98 = 0 Then
            Set rs_98 = New ADODB.Recordset
        End If
        rs_98.MoveFirst
    End If
    Do
        If rs_98 = 0 Then
            Set rs_98 = New ADODB.Recordset
        End If
        If Not rs_98.EOF Then
            If rs_98 = 0 Then
                Set rs_98 = New ADODB.Recordset
            End If
            If rs_98 = 0 Then
                Set rs_98 = New ADODB.Recordset
            End If
            If rs_98 = 0 Then
                Set rs_98 = New ADODB.Recordset
            End If
            rs_98.MoveNext
        End If
    Loop
    Do
        If 1 <= 12 Then
            Call Proc_0070c930()
            sVar_a4 = "####.00"
            Call Proc_00705fd0()
            Call Proc_0070c930()
            sVar_b0 = "####.000"
            Call Proc_00705fd0()
            Call Proc_0070c930()
            sVar_c4 = "####.00"
            Call Proc_00705fd0()
            Call Proc_0070c930()
            sVar_d0 = "####.000"
            Call Proc_00705fd0()
            Call Proc_0070c930()
            sVar_e4 = "####.00"
            Call Proc_00705fd0()
            Call Proc_0070c930()
            sVar_f0 = "####.000"
            Call Proc_00705fd0()
            Call Proc_0070c930()
        End If
    Loop
    Call Proc_0070c930()
    Set rs_98 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_48 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_48 = New ADODB.Recordset
    Set rs_58 = New ADODB.Recordset
    Set rs_6c = New ADODB.Recordset
    Set rs_44 = New ADODB.Recordset
    Set rs_38 = New ADODB.Recordset
    Set rs_68 = New ADODB.Recordset
End Sub

Private Sub QueryData_9ab800(ByRef pArg1 As Variant)
    Dim rs_1c As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_3c As ADODB.Recordset
    Dim rs_40 As ADODB.Recordset
    Dim rs_44 As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_70 As String
    Dim sVar_74 As String
    Dim sVar_7c As String
    Dim vVar_58 As Variant
    If gDefaultTranType = "Purchase" Then
        Set rs_44 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_44, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT= '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    Set rs_3c = New ADODB.Recordset
    Call OpenRecordset(rs_3c, "select * from transport " & "where transportcode = " & _
        IIf(rs_44, 0, rs_44!TransportCode))
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    If rs_3c.RecordCount > 0 Then
        If rs_3c = 0 Then
            Set rs_3c = New ADODB.Recordset
        End If
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_48 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_48, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value,ptl.naration,PTL.UNIT " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    sSql_70 = "select * from unitmst "
    Set rs_1c = New ADODB.Recordset
    Call OpenRecordset(rs_1c, "select * from unitmst ")
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    Set rs_28 = New ADODB.Recordset
    Call OpenRecordset(rs_28, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_44!acc_code & "'")
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    Set rs_40 = New ADODB.Recordset
    Call OpenRecordset(rs_40, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_44!acc_code & "'")
    If rs_40 = 0 Then
        Set rs_40 = New ADODB.Recordset
    End If
    If rs_40.RecordCount > 0 Then
        If rs_40 = 0 Then
            Set rs_40 = New ADODB.Recordset
        End If
        If rs_40 = 0 Then
            Set rs_40 = New ADODB.Recordset
        End If
        If rs_40 = 0 Then
            Set rs_40 = New ADODB.Recordset
        End If
        If rs_40 = 0 Then
            Set rs_40 = New ADODB.Recordset
        End If
    End If
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    Set rs_24 = New ADODB.Recordset
    If rs_24 = 0 Then
        Set rs_24 = New ADODB.Recordset
    End If
    rs_24.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If rs_24 = 0 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If Not rs_24.EOF Then
                If rs_24 = 0 Then
                    Set rs_24 = New ADODB.Recordset
                End If
                If rs_24 = 0 Then
                    Set rs_24 = New ADODB.Recordset
                End If
                vVar_58 = rs_24!remark
                If rs_24 = 0 Then
                    Set rs_24 = New ADODB.Recordset
                End If
            End If
        Loop
    Loop
    Do
        If 1 <= rs_24 Then
            Call Proc_0070c930()
            Set rs_28 = New ADODB.Recordset
            Set rs_44 = New ADODB.Recordset
            Set rs_48 = New ADODB.Recordset
            rs_48.MoveFirst
            Do
                Do
                    Set rs_48 = New ADODB.Recordset
                    If Not rs_48.EOF Then
                        Set rs_1c = New ADODB.Recordset
                        rs_1c.MoveFirst
                        Set rs_1c = New ADODB.Recordset
                        Set rs_48 = New ADODB.Recordset
                        rs_1c.Find "unit = '" & rs_48!UNIT & "'"
                        Set rs_48 = New ADODB.Recordset
                        Set rs_1c = New ADODB.Recordset
                        Set rs_48 = New ADODB.Recordset
                        sVar_74 = "####0.00"
                        Call Proc_00705fd0()
                        Set rs_48 = New ADODB.Recordset
                        sVar_7c = "#####0.00"
                        Call Proc_00705fd0()
                        Set rs_48 = New ADODB.Recordset
                    End If
                Loop
            Loop
        End If
        Set rs_44 = New ADODB.Recordset
    Loop
    Do
        If 1 <= 1 Then
            Call Proc_0070c930()
            Set rs_28 = New ADODB.Recordset
            Set rs_44 = New ADODB.Recordset
            Set rs_48 = New ADODB.Recordset
            rs_48.MoveFirst
            Do
                Do
                    Set rs_48 = New ADODB.Recordset
                    If Not rs_48.EOF Then
                        Set rs_48 = New ADODB.Recordset
                        sVar_74 = "####0.00"
                        Call Proc_00705fd0()
                        Set rs_48 = New ADODB.Recordset
                        sVar_7c = "#####0.00"
                        Call Proc_00705fd0()
                        Set rs_48 = New ADODB.Recordset
                    End If
                Loop
            Loop
        End If
        Set rs_44 = New ADODB.Recordset
    Loop
    Set rs_44 = New ADODB.Recordset
    Set rs_48 = New ADODB.Recordset
    Set rs_28 = New ADODB.Recordset
    Set rs_24 = New ADODB.Recordset
    Set rs_3c = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub QueryData_9afd90(ByRef pArg1 As Variant)
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_80 As ADODB.Recordset
    Dim rs_84 As ADODB.Recordset
    Dim rs_b0 As ADODB.Recordset
    Dim rs_b4 As ADODB.Recordset
    Dim rs_b8 As ADODB.Recordset
    Dim rs_e0 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_108 As String
    Dim sVar_114 As String
    Dim sVar_11c As String
    Dim sVar_124 As String
    Dim sVar_128 As String
    Dim vVar_230 As Variant
    Dim vVar_64 As Variant
    Dim vVar_9c As Variant
    Dim vVar_f4 As Variant
    sSql_108 = "select * from company"
    Set rs_84 = New ADODB.Recordset
    Call OpenRecordset(rs_84, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_b8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_b8, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_b8 = New ADODB.Recordset
    If Not (IsNull(rs_b8!TransportCode)) Then
        Set rs_b8 = New ADODB.Recordset
    End If
    Set rs_b0 = New ADODB.Recordset
    Call OpenRecordset(rs_b0, "select * from transport " & "where transportcode = " & _
        IIf(rs_b8, 0, rs_b8!TransportCode))
    Set rs_b0 = New ADODB.Recordset
    If Not (rs_b0.RecordCount) Then
        Set rs_b0 = New ADODB.Recordset
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_e0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e0, "SELECT Item.Name, Item.HSN_Code, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_80 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_80, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_80 = New ADODB.Recordset
        If Not rs_80.EOF Then
            Set rs_80 = New ADODB.Recordset
            vVar_64 = rs_80!Type
            If rs_80!addons = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            vVar_9c = rs_80!Name
            If rs_80!addons = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            If rs_80!addons = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            If rs_80!addons = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            rs_80.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_80 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_80, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, rs_80!amount, rs_80!amount) & "' " & _
        "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        Set rs_80 = New ADODB.Recordset
        If Not rs_80.EOF Then
            Set rs_80 = New ADODB.Recordset
            vVar_64 = rs_80!Type
            If (rs_80!addons + 50) = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            vVar_9c = rs_80!Name
            If (rs_80!addons + 50) = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            If (rs_80!addons + 50) = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            If (rs_80!addons + 50) = 101 Then
                Set rs_80 = New ADODB.Recordset
            End If
            rs_80.MoveNext
        End If
    Loop
    sSql_108 = "select * from unitmst "
    Set rs_24 = New ADODB.Recordset
    Call OpenRecordset(rs_24, "select * from unitmst ")
    Set rs_b8 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_b8!acc_code & "'")
    Set rs_b8 = New ADODB.Recordset
    Set rs_b4 = New ADODB.Recordset
    Call OpenRecordset(rs_b4, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_NO " & _
        "from addr b " & "where b.acc_code='" & rs_b8!acc_code & "'")
    Set rs_b8 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_b8!acc_code & "'")
    Set rs_b8 = New ADODB.Recordset
    Set rs_b4 = New ADODB.Recordset
    Call OpenRecordset(rs_b4, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_No " & _
        "from addr b " & "where b.acc_code='" & rs_b8!acc_code & "'")
    Set rs_b4 = New ADODB.Recordset
    If Not (rs_b4.RecordCount) Then
        Set rs_b4 = New ADODB.Recordset
    End If
    Set rs_b8 = New ADODB.Recordset
    Do
        vVar_f4 = vVar_230.Value
    Loop
    Set rs_e0 = New ADODB.Recordset
    rs_e0.MoveFirst
    Set rs_78 = New ADODB.Recordset
    Set rs_b8 = New ADODB.Recordset
    Set rs_e0 = New ADODB.Recordset
    rs_e0.MoveFirst
    Do
        Set rs_e0 = New ADODB.Recordset
        If Not rs_e0.EOF Then
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveFirst
            Set rs_24 = New ADODB.Recordset
            Set rs_e0 = New ADODB.Recordset
            rs_24.Find "unit = '" & rs_e0!UNIT & "'"
            Set rs_e0 = New ADODB.Recordset
            Set rs_24 = New ADODB.Recordset
            Set rs_e0 = New ADODB.Recordset
            sVar_114 = "####0.00"
            Call Proc_00705fd0()
            Set rs_e0 = New ADODB.Recordset
            sVar_11c = "#####0.00"
            Call Proc_00705fd0()
            Set rs_e0 = New ADODB.Recordset
            sVar_124 = "#####0.00"
            Call Proc_00705fd0()
            Set rs_e0 = New ADODB.Recordset
        End If
        Set rs_e0 = New ADODB.Recordset
        rs_e0.MoveNext
    Loop
    sVar_114 = "#####0.00"
    Call Proc_00705fd0()
    sVar_11c = "###0.00"
    Call Proc_00705fd0()
    sVar_128 = "#####0.00"
    Call Proc_00705fd0()
    sVar_11c = "###0.00"
    Call Proc_00705fd0()
    sVar_128 = "#####0.00"
    Call Proc_00705fd0()
    Set rs_b8 = New ADODB.Recordset
    If 0x517bac = rs_b8!taxcode Then
        Set rs_b8 = New ADODB.Recordset
    End If
    Set rs_b8 = New ADODB.Recordset
    sVar_114 = "#####0.00"
    Call Proc_00705fd0()
    Set rs_84 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_84 = New ADODB.Recordset
    Set rs_b8 = New ADODB.Recordset
    Set rs_e0 = New ADODB.Recordset
    Set rs_80 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub QueryData_9b65c0(ByRef pArg1 As Variant)
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_88 As ADODB.Recordset
    Dim rs_8c As ADODB.Recordset
    Dim rs_b8 As ADODB.Recordset
    Dim rs_bc As ADODB.Recordset
    Dim rs_c0 As ADODB.Recordset
    Dim rs_c4 As ADODB.Recordset
    Dim rs_e4 As ADODB.Recordset
    Dim rs_e8 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_110 As String
    Dim sVar_11c As String
    Dim sVar_124 As String
    Dim sVar_12c As String
    Dim vVar_238 As Variant
    Dim vVar_64 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_fc As Variant
    sSql_110 = "select * from company"
    Set rs_8c = New ADODB.Recordset
    Call OpenRecordset(rs_8c, "select * from company")
    If gDefaultTranType = "Debit Note" Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c0, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "CN", "DN") & "'")
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_e4 = New ADODB.Recordset
    Call OpenRecordset(rs_e4, "select * from agentmst " & "where agentcode = " & _
        IIf(rs_c0!agentcode, 0, rs_c0!agentcode))
    If rs_e4 = 0 Then
        Set rs_e4 = New ADODB.Recordset
    End If
    If rs_e4.RecordCount > 0 Then
        If rs_e4 = 0 Then
            Set rs_e4 = New ADODB.Recordset
        End If
    End If
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_b8 = New ADODB.Recordset
    Call OpenRecordset(rs_b8, "select * from transport " & "where transportcode = " & _
        IIf(rs_c0!TransportCode, 0, rs_c0!TransportCode))
    If rs_b8 = 0 Then
        Set rs_b8 = New ADODB.Recordset
    End If
    If rs_b8.RecordCount > 0 Then
        If rs_b8 = 0 Then
            Set rs_b8 = New ADODB.Recordset
        End If
    End If
    If gDefaultTranType = "Debit Note" Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e8, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit, PTL.Acc_Code " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "CN", "DN") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    If rs_e8.RecordCount > 0 Then
        If rs_e8 = 0 Then
            Set rs_e8 = New ADODB.Recordset
        End If
        rs_e8.MoveFirst
        If rs_e8 = 0 Then
            Set rs_e8 = New ADODB.Recordset
        End If
        Set rs_78 = New ADODB.Recordset
        Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & _
            rs_e8!acc_code & "'")
        If rs_78 = 0 Then
            Set rs_78 = New ADODB.Recordset
        End If
    End If
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_c4 = New ADODB.Recordset
    Call OpenRecordset(rs_c4, "select * from TranType " & "WHERE bt ='" & rs_c0!bt & "' " & _
        "  AND tran_type = '" & rs_c0!tran_type & "'")
    If gDefaultTranType = "Debit Note" Then
        Set rs_88 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_88, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        If rs_88 = 0 Then
            Set rs_88 = New ADODB.Recordset
        End If
        If Not rs_88.EOF Then
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            Set rs_88 = New ADODB.Recordset
            vVar_64 = "CN"
            If "CN" = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            vVar_a4 = "CN"
            If "CN" = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If "CN" = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            rs_88.MoveNext
        End If
    Loop
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_88, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        If rs_88 = 0 Then
            Set rs_88 = New ADODB.Recordset
        End If
        If Not rs_88.EOF Then
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            Set rs_88 = New ADODB.Recordset
            vVar_64 = "CN"
            If ("CN" + 50) = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            vVar_a4 = "CN"
            If ("CN" + 50) = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If ("CN" + 50) = 101 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            rs_88.MoveNext
        End If
    Loop
    sSql_110 = "select * from unitmst "
    Set rs_24 = New ADODB.Recordset
    Call OpenRecordset(rs_24, "select * from unitmst ")
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    If rs_78 = 0 Then
        Set rs_78 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_c0!acc_code & "'")
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_bc = New ADODB.Recordset
    Call OpenRecordset(rs_bc, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_c0!acc_code & "'")
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    If rs_78 = 0 Then
        Set rs_78 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_c0!acc_code & "'")
    If rs_c0 = 0 Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_bc = New ADODB.Recordset
    Call OpenRecordset(rs_bc, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_c0!acc_code & "'")
    Set rs_bc = New ADODB.Recordset
    If Not (rs_bc.RecordCount) Then
        Set rs_bc = New ADODB.Recordset
    End If
    Set rs_c0 = New ADODB.Recordset
    Do
        vVar_fc = vVar_238.Value
    Loop
    Set rs_c4 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_78 = New ADODB.Recordset
    Set rs_c0 = New ADODB.Recordset
    If Not ("DN" = rs_c0!bt) Then
        Set rs_e8 = New ADODB.Recordset
    End If
    rs_e8.MoveFirst
    Do
        Set rs_e8 = New ADODB.Recordset
        If Not rs_e8.EOF Then
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveFirst
            Set rs_24 = New ADODB.Recordset
            Set rs_e8 = New ADODB.Recordset
            rs_24.Find "unit = '" & rs_e8!UNIT & "'"
            Set rs_e8 = New ADODB.Recordset
            Set rs_24 = New ADODB.Recordset
            Set rs_e8 = New ADODB.Recordset
            sVar_11c = "####0.00"
            Call Proc_00705fd0()
            Set rs_e8 = New ADODB.Recordset
            sVar_124 = "#####0.00"
            Call Proc_00705fd0()
            Set rs_e8 = New ADODB.Recordset
            sVar_12c = "#####0.00"
            Call Proc_00705fd0()
            Set rs_e8 = New ADODB.Recordset
        End If
        Set rs_e8 = New ADODB.Recordset
        rs_e8.MoveNext
    Loop
    sVar_11c = "#####0.00"
    Call Proc_00705fd0()
    Do
        sVar_11c = "#####0.00"
        Call Proc_00705fd0()
    Loop
    Set rs_c0 = New ADODB.Recordset
    sVar_11c = "#####0.00"
    Call Proc_00705fd0()
    Set rs_c0 = New ADODB.Recordset
    Call Proc_00711b20()
    Set rs_8c = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_8c = New ADODB.Recordset
    Set rs_c0 = New ADODB.Recordset
    Set rs_e8 = New ADODB.Recordset
    Set rs_88 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_b8 = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub QueryData_9bcfb0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim rs_108 As ADODB.Recordset
    Dim rs_74 As ADODB.Recordset
    Dim rs_9c As ADODB.Recordset
    Dim rs_a0 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_b0 As ADODB.Recordset
    Dim rs_d4 As ADODB.Recordset
    Dim rs_d8 As ADODB.Recordset
    Dim rs_dc As ADODB.Recordset
    Dim rs_e0 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_138 As String
    Dim sVar_14c As String
    Dim sVar_154 As String
    Dim sVar_15c As String
    Dim vVar_124 As Variant
    Dim vVar_260 As Variant
    Dim vVar_60 As Variant
    Dim vVar_c0 As Variant
    sSql_138 = "select * from company"
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_dc = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_dc, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_b0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_b0, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_b0 = New ADODB.Recordset
    If Not (rs_b0.RecordCount) Then
        Set rs_b0 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    If Not (IsNull(rs_dc!TransportCode)) Then
        Set rs_dc = New ADODB.Recordset
    End If
    Set rs_d4 = New ADODB.Recordset
    Call OpenRecordset(rs_d4, "select * from transport " & "where transportcode = " & _
        IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode))
    If rs_d4 = 0 Then
        Set rs_d4 = New ADODB.Recordset
    End If
    If Not (rs_d4.RecordCount) Then
        Set rs_d4 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    If Not (IsNull(rs_dc!agentcode)) Then
        Set rs_dc = New ADODB.Recordset
    End If
    Set rs_9c = New ADODB.Recordset
    Call OpenRecordset(rs_9c, "select * from agentmst " & "where agentcode = " & _
        IIf(rs_dc!agentcode, 0, rs_dc!agentcode))
    If rs_9c = 0 Then
        Set rs_9c = New ADODB.Recordset
    End If
    If Not (rs_9c.RecordCount) Then
        Set rs_9c = New ADODB.Recordset
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_108 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_108, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_a0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a0, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_a0 = New ADODB.Recordset
        If Not rs_a0.EOF Then
            Set rs_a0 = New ADODB.Recordset
            vVar_60 = rs_a0!Type
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            vVar_c0 = rs_a0!Name
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If "-" = rs_a0!Name Then
                Set rs_a0 = New ADODB.Recordset
            Else
                Set rs_a0 = New ADODB.Recordset
            End If
            Set rs_a0 = New ADODB.Recordset
            rs_a0.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_a0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a0, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        Set rs_a0 = New ADODB.Recordset
        If Not rs_a0.EOF Then
            Set rs_a0 = New ADODB.Recordset
            vVar_60 = rs_a0!Type
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            vVar_c0 = rs_a0!Name
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If "-" = rs_a0!Name Then
                Set rs_a0 = New ADODB.Recordset
            Else
                Set rs_a0 = New ADODB.Recordset
            End If
            Set rs_a0 = New ADODB.Recordset
            rs_a0.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_e0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e0, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_e0 = New ADODB.Recordset
        If Not rs_e0.EOF Then
            Set rs_e0 = New ADODB.Recordset
            If "-" = "PU" Then
                Set rs_e0 = New ADODB.Recordset
            Else
                Set rs_e0 = New ADODB.Recordset
            End If
            Set rs_e0 = New ADODB.Recordset
            rs_e0.MoveNext
        End If
    Loop
    Set rs_dc = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Call OpenRecordset(rs_74, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_d8 = New ADODB.Recordset
    Call OpenRecordset(rs_d8, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Call OpenRecordset(rs_74, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_d8 = New ADODB.Recordset
    Call OpenRecordset(rs_d8, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'")
    Set rs_d8 = New ADODB.Recordset
    If Not (rs_d8.RecordCount) Then
        Set rs_d8 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    Do
        vVar_124 = vVar_260.Value
    Loop
    If Not (IsNull(pArg2)) Then
        Call Proc_0070c930()
    Else
    End If
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Set rs_dc = New ADODB.Recordset
    If "" = rs_dc!Naration Then
    Else
        Set rs_dc = New ADODB.Recordset
    End If
    Set rs_108 = New ADODB.Recordset
    rs_108.MoveFirst
    Do
        Set rs_108 = New ADODB.Recordset
        If 2 = 0 Then
            Set rs_e0 = New ADODB.Recordset
            If Not (rs_d8.RecordCount) Then
                Set rs_108 = New ADODB.Recordset
            Else
                Set rs_108 = New ADODB.Recordset
            End If
            Set rs_108 = New ADODB.Recordset
            sVar_14c = "####0.00"
            Call Proc_00705fd0()
            Set rs_108 = New ADODB.Recordset
            sVar_154 = "#####0.00"
            Call Proc_00705fd0()
            sVar_15c = "######0.00"
            Call Proc_00705fd0()
            Set rs_108 = New ADODB.Recordset
            rs_108.MoveNext
        End If
    Loop
    sVar_14c = "###0"
    Call Proc_00705fd0()
    sVar_154 = "####0.00"
    Call Proc_00705fd0()
    sVar_15c = "#####0.00"
    Call Proc_00705fd0()
    sVar_154 = "#####0.00"
    Call Proc_00705fd0()
    sVar_154 = "#####0.00"
    Call Proc_00705fd0()
    sVar_14c = "#####0.00"
    Call Proc_00705fd0()
    Call Proc_00711b20()
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Set rs_dc = New ADODB.Recordset
    Set rs_108 = New ADODB.Recordset
    Set rs_a0 = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Set rs_d4 = New ADODB.Recordset
    Set rs_9c = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub QueryData_9c5720(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim rs_10c As ADODB.Recordset
    Dim rs_74 As ADODB.Recordset
    Dim rs_9c As ADODB.Recordset
    Dim rs_a0 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_b0 As ADODB.Recordset
    Dim rs_d4 As ADODB.Recordset
    Dim rs_d8 As ADODB.Recordset
    Dim rs_dc As ADODB.Recordset
    Dim rs_e4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_13c As String
    Dim sVar_154 As String
    Dim sVar_15c As String
    Dim sVar_164 As String
    Dim vVar_128 As Variant
    Dim vVar_268 As Variant
    Dim vVar_60 As Variant
    Dim vVar_c0 As Variant
    sSql_13c = "select * from company"
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_dc = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_dc, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_b0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_b0, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_b0 = 0 Then
        Set rs_b0 = New ADODB.Recordset
    End If
    If Not (rs_b0.RecordCount) Then
        Set rs_b0 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    If Not (IsNull(rs_dc!TransportCode)) Then
        Set rs_dc = New ADODB.Recordset
    End If
    Set rs_d4 = New ADODB.Recordset
    Call OpenRecordset(rs_d4, "select * from transport " & "where transportcode = " & _
        IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode))
    If rs_d4 = 0 Then
        Set rs_d4 = New ADODB.Recordset
    End If
    If Not (rs_d4.RecordCount) Then
        Set rs_d4 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    If Not (IsNull(rs_dc!agentcode)) Then
        Set rs_dc = New ADODB.Recordset
    End If
    Set rs_9c = New ADODB.Recordset
    Call OpenRecordset(rs_9c, "select * from agentmst " & "where agentcode = " & _
        IIf(rs_dc!agentcode, 0, rs_dc!agentcode))
    If rs_9c = 0 Then
        Set rs_9c = New ADODB.Recordset
    End If
    If Not (rs_9c.RecordCount) Then
        Set rs_9c = New ADODB.Recordset
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_10c = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_10c, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_a0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a0, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_a0 = New ADODB.Recordset
        If Not rs_a0.EOF Then
            Set rs_a0 = New ADODB.Recordset
            vVar_60 = rs_a0!Type
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            vVar_c0 = rs_a0!Name
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If rs_a0!addons = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If "-" = rs_a0!Name Then
                Set rs_a0 = New ADODB.Recordset
            Else
                Set rs_a0 = New ADODB.Recordset
            End If
            Set rs_a0 = New ADODB.Recordset
            rs_a0.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_a0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a0, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        Set rs_a0 = New ADODB.Recordset
        If Not rs_a0.EOF Then
            Set rs_a0 = New ADODB.Recordset
            vVar_60 = rs_a0!Type
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            vVar_c0 = rs_a0!Name
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_a0 = New ADODB.Recordset
            End If
            If "-" = rs_a0!Name Then
                Set rs_a0 = New ADODB.Recordset
            Else
                Set rs_a0 = New ADODB.Recordset
            End If
            Set rs_a0 = New ADODB.Recordset
            rs_a0.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_e4 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e4, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_e4 = New ADODB.Recordset
        If Not rs_e4.EOF Then
            Set rs_e4 = New ADODB.Recordset
            If "-" = "PU" Then
                Set rs_e4 = New ADODB.Recordset
            Else
                Set rs_e4 = New ADODB.Recordset
            End If
            Set rs_e4 = New ADODB.Recordset
            rs_e4.MoveNext
        End If
    Loop
    Set rs_dc = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Call OpenRecordset(rs_74, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_d8 = New ADODB.Recordset
    Call OpenRecordset(rs_d8, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Call OpenRecordset(rs_74, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'")
    Set rs_dc = New ADODB.Recordset
    Set rs_d8 = New ADODB.Recordset
    Call OpenRecordset(rs_d8, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & _
        "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'")
    Set rs_d8 = New ADODB.Recordset
    If Not (rs_d8.RecordCount) Then
        Set rs_d8 = New ADODB.Recordset
    End If
    Set rs_dc = New ADODB.Recordset
    Do
        vVar_128 = vVar_268.Value
    Loop
    If Not (IsNull(pArg2)) Then
        Call Proc_0070c930()
    Else
    End If
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Set rs_dc = New ADODB.Recordset
    If "" = rs_dc!Naration Then
    Else
        Set rs_dc = New ADODB.Recordset
    End If
    If rs_10c = 0 Then
        Set rs_10c = New ADODB.Recordset
    End If
    rs_10c.MoveFirst
    Do
        Set rs_10c = New ADODB.Recordset
        If 2 = 0 Then
            Set rs_e4 = New ADODB.Recordset
            If Not (rs_d8.RecordCount) Then
                Set rs_10c = New ADODB.Recordset
            Else
                Set rs_10c = New ADODB.Recordset
            End If
            Set rs_10c = New ADODB.Recordset
            sVar_154 = "####0.00"
            Call Proc_00705fd0()
            Set rs_10c = New ADODB.Recordset
            sVar_15c = "#####0.00"
            Call Proc_00705fd0()
            sVar_164 = "#########0.00"
            Call Proc_00705fd0()
            Set rs_10c = New ADODB.Recordset
            rs_10c.MoveNext
        End If
    Loop
    sVar_154 = "0"
    Call Proc_00705fd0()
    Set rs_a4 = New ADODB.Recordset
    sVar_154 = "###0"
    Call Proc_00705fd0()
    sVar_15c = "####0.00"
    Call Proc_00705fd0()
    sVar_164 = "########0.00"
    Call Proc_00705fd0()
    sVar_154 = "########0.00"
    Call Proc_00705fd0()
    sVar_154 = "########0.00"
    Call Proc_00705fd0()
    Set rs_dc = New ADODB.Recordset
    sVar_154 = "########0.00"
    Call Proc_00705fd0()
    Call Proc_00711b20()
    Call Proc_0070c930()
    Set rs_a4 = New ADODB.Recordset
    Set rs_dc = New ADODB.Recordset
    Set rs_10c = New ADODB.Recordset
    Set rs_a0 = New ADODB.Recordset
    Set rs_74 = New ADODB.Recordset
    Set rs_d4 = New ADODB.Recordset
    Set rs_9c = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub QueryData_9cd920(ByRef pArg1 As Variant)
    Dim rs_124 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_a8 As ADODB.Recordset
    Dim rs_ac As ADODB.Recordset
    Dim rs_c4 As ADODB.Recordset
    Dim rs_e8 As ADODB.Recordset
    Dim rs_ec As ADODB.Recordset
    Dim rs_f0 As ADODB.Recordset
    Dim rs_f8 As ADODB.Recordset
    Dim rs_fc As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_15c As String
    Dim sVar_170 As String
    Dim sVar_178 As String
    Dim sVar_180 As String
    Dim vVar_140 As Variant
    Dim vVar_2fc As Variant
    Dim vVar_64 As Variant
    Dim vVar_d4 As Variant
    sSql_15c = "select * from company"
    Set rs_ac = New ADODB.Recordset
    Call OpenRecordset(rs_ac, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_f0, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_f8 = New ADODB.Recordset
    Call OpenRecordset(rs_f8, "select * from trantype " & "where bt = '" & rs_f0!bt & "' " & _
        "  and tran_type = '" & rs_f0!tran_type & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_c4 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c4, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_c4 = 0 Then
        Set rs_c4 = New ADODB.Recordset
    End If
    If rs_c4.RecordCount > 0 Then
        If rs_c4 = 0 Then
            Set rs_c4 = New ADODB.Recordset
        End If
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_e8 = New ADODB.Recordset
    Call OpenRecordset(rs_e8, "select * from transport " & "where transportcode = " & _
        IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode))
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    If rs_e8.RecordCount > 0 Then
        If rs_e8 = 0 Then
            Set rs_e8 = New ADODB.Recordset
        End If
    End If
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e8, "select * from control " & "where prog_name = 'TRANSPORT'")
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_e8, "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and id_no = '" & pArg1 & "' " & "  and remcode = '" & Format(rs_e8!no_2, "O") & "'")
    If rs_e8 = 0 Then
        Set rs_e8 = New ADODB.Recordset
    End If
    If rs_e8.RecordCount > 0 Then
        If rs_e8 = 0 Then
            Set rs_e8 = New ADODB.Recordset
        End If
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from agentmst " & "where agentcode = " & IIf(rs_f0, 0, rs_f0!agentcode))
    If rs_a4 = 0 Then
        Set rs_a4 = New ADODB.Recordset
    End If
    If rs_a4.RecordCount > 0 Then
        If rs_a4 = 0 Then
            Set rs_a4 = New ADODB.Recordset
        End If
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_124 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_124, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_a8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a8, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_a8 = New ADODB.Recordset
        If Not rs_a8.EOF Then
            Set rs_a8 = New ADODB.Recordset
            vVar_64 = "PU"
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            vVar_d4 = "PU"
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_a8 = New ADODB.Recordset
            Else
                Set rs_a8 = New ADODB.Recordset
            End If
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_24 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_24, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        Set rs_24 = New ADODB.Recordset
        If Not rs_24.EOF Then
            Set rs_24 = New ADODB.Recordset
            vVar_64 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            vVar_d4 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_24 = New ADODB.Recordset
            Else
                Set rs_24 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_fc = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_fc, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_fc = New ADODB.Recordset
        If Not rs_fc.EOF Then
            Set rs_fc = New ADODB.Recordset
            If "-" = rs_fc!Type Then
                Set rs_fc = New ADODB.Recordset
            Else
                Set rs_fc = New ADODB.Recordset
            End If
            Set rs_fc = New ADODB.Recordset
            rs_fc.MoveNext
        End If
    Loop
    Set rs_f0 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & _
        "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    If Not (rs_ec.RecordCount) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & _
        "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    If Not (rs_ec.RecordCount) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    Do
        vVar_140 = vVar_2fc.Value
    Loop
    Set rs_f8 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Call Proc_009d5ff0()
    Set rs_124 = New ADODB.Recordset
    rs_124.MoveFirst
    Do
        Set rs_124 = New ADODB.Recordset
        If Not rs_124.EOF Then
            Set rs_fc = New ADODB.Recordset
            If Not (rs_ec.RecordCount) Then
                Set rs_124 = New ADODB.Recordset
            Else
                Set rs_124 = New ADODB.Recordset
            End If
            Set rs_124 = New ADODB.Recordset
            sVar_170 = "####0"
            Call Proc_00705fd0()
            Set rs_124 = New ADODB.Recordset
            sVar_178 = "####0.00"
            Call Proc_00705fd0()
            Set rs_124 = New ADODB.Recordset
            sVar_180 = "#####0.00"
            Call Proc_00705fd0()
            Set rs_124 = New ADODB.Recordset
            If "" <> Trim(rs_124!Naration) Then
                Set rs_124 = New ADODB.Recordset
            Else
            End If
            Set rs_78 = New ADODB.Recordset
            Set rs_f0 = New ADODB.Recordset
            Set rs_ac = New ADODB.Recordset
            Call Proc_009d5ff0()
            Set rs_124 = New ADODB.Recordset
            rs_124.MoveNext
        End If
    Loop
    sVar_170 = "######0.00"
    Call Proc_00705fd0()
    Set rs_a8 = New ADODB.Recordset
    If Not (rs_a8.RecordCount) Then
        Set rs_a8 = New ADODB.Recordset
        rs_a8.MoveFirst
    End If
    Do
        Set rs_a8 = New ADODB.Recordset
        If Not rs_124.EOF Then
            Set rs_a8 = New ADODB.Recordset
            sVar_170 = "######0.00"
            Call Proc_00705fd0()
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MoveNext
            Set rs_a8 = New ADODB.Recordset
            If Not rs_a8.EOF Then
                Set rs_a8 = New ADODB.Recordset
                rs_a8.MovePrevious
                Set rs_a8 = New ADODB.Recordset
                If 0x4f9a8c = Trim(rs_124!Type) Then
                    Set rs_a8 = New ADODB.Recordset
                Else
                    Set rs_a8 = New ADODB.Recordset
                End If
                Set rs_a8 = New ADODB.Recordset
                rs_a8.MoveNext
            End If
        End If
    Loop
    Set rs_78 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Call Proc_009d5ff0()
    Set rs_78 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Call Proc_009d5ff0()
    Set rs_ac = New ADODB.Recordset
    Set rs_c4 = New ADODB.Recordset
    Call Proc_009d76b0()
    Set rs_ac = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Set rs_124 = New ADODB.Recordset
    Set rs_a8 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_e8 = New ADODB.Recordset
    Set rs_a4 = New ADODB.Recordset
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_009d5ff0()
    Call Proc_0070c930()
End Sub

Private Sub Proc_009d76b0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim sVar_14 As String
    Call Proc_007069f0(0, 1)
    If pArg7 = 1 Then
        sVar_14 = "#####0.00"
        Call Proc_00705fd0()
        Call Proc_00711b20()
    End If
    Call Proc_0070c930()
End Sub

Private Sub QueryData_9d87d0(ByRef pArg1 As Variant)
    Dim rs_124 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_7c As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_a8 As ADODB.Recordset
    Dim rs_ac As ADODB.Recordset
    Dim rs_c0 As ADODB.Recordset
    Dim rs_e8 As ADODB.Recordset
    Dim rs_ec As ADODB.Recordset
    Dim rs_f0 As ADODB.Recordset
    Dim rs_f8 As ADODB.Recordset
    Dim rs_fc As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_168 As String
    Dim sVar_17c As String
    Dim sVar_184 As String
    Dim sVar_18c As String
    Dim sVar_c4 As String
    Dim vVar_150 As Variant
    Dim vVar_184 As Variant
    Dim vVar_308 As Variant
    Dim vVar_68 As Variant
    Dim vVar_d4 As Variant
    sSql_168 = "select * from company"
    Set rs_ac = New ADODB.Recordset
    Call OpenRecordset(rs_ac, "select * from company")
    If gDefaultTranType = "Debit Note" Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_f0, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "CN", "DN") & "'")
    Set rs_f0 = New ADODB.Recordset
    Set rs_f8 = New ADODB.Recordset
    Call OpenRecordset(rs_f8, "select * from trantype " & "where bt = '" & rs_f0!bt & "' " & _
        "  and tran_type = '" & rs_f0!tran_type & "'")
    If gDefaultTranType = "Debit Note" Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c0, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "CN", "DN") & "'")
    Set rs_c0 = New ADODB.Recordset
    If Not (rs_c0.RecordCount) Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    If Not (IsNull(rs_f0!TransportCode)) Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_e8 = New ADODB.Recordset
    Call OpenRecordset(rs_e8, "select * from transport " & "where transportcode = " & _
        IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode))
    Set rs_e8 = New ADODB.Recordset
    If Not (rs_e8.RecordCount) Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    If Not (IsNull(rs_f0!agentcode)) Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from agentmst " & "where agentcode = " & IIf(rs_f0, 0, rs_f0!agentcode))
    Set rs_a4 = New ADODB.Recordset
    If Not (rs_a4.RecordCount) Then
        Set rs_a4 = New ADODB.Recordset
    End If
    If gDefaultTranType = "Debit Note" Then
        Set rs_124 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_124, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "CN", "DN") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Debit Note" Then
        Set rs_a8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a8, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_a8 = New ADODB.Recordset
        If Not rs_a8.EOF Then
            Set rs_a8 = New ADODB.Recordset
            vVar_68 = "CN"
            If "CN" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            vVar_d4 = "CN"
            If "CN" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "CN" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "CN" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "-" = "CN" Then
                Set rs_a8 = New ADODB.Recordset
            Else
                Set rs_a8 = New ADODB.Recordset
            End If
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MoveNext
        End If
    Loop
    If gDefaultTranType = "Debit Note" Then
        Set rs_24 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_24, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_24 = New ADODB.Recordset
        If Not rs_24.EOF Then
            Set rs_24 = New ADODB.Recordset
            vVar_68 = "CN"
            If ("CN" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            vVar_d4 = "CN"
            If ("CN" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("CN" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("CN" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If "-" = "CN" Then
                Set rs_24 = New ADODB.Recordset
            Else
                Set rs_24 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
        End If
    Loop
    If gDefaultTranType = "Debit Note" Then
        Set rs_fc = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_fc, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_fc = New ADODB.Recordset
        If Not rs_fc.EOF Then
            Set rs_fc = New ADODB.Recordset
            If "-" = "CN" Then
                Set rs_fc = New ADODB.Recordset
            Else
                Set rs_fc = New ADODB.Recordset
            End If
            Set rs_fc = New ADODB.Recordset
            rs_fc.MoveNext
        End If
    Loop
    Set rs_f0 = New ADODB.Recordset
    Set rs_7c = New ADODB.Recordset
    Call OpenRecordset(rs_7c, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & _
        "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    If Not (rs_ec.RecordCount) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    Set rs_7c = New ADODB.Recordset
    Call OpenRecordset(rs_7c, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & _
        "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    If Not (rs_ec.RecordCount) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_f0 = New ADODB.Recordset
    Do
        vVar_150 = vVar_308.Value
    Loop
    Set rs_f8 = New ADODB.Recordset
    sVar_c4 = "C/N No  : "
    If rs_124 = 0 Then
        Set rs_124 = New ADODB.Recordset
    Else
    End If
    If rs_7c = 0 Then
        Set rs_7c = New ADODB.Recordset
    End If
    If rs_f0 = 0 Then
        Set rs_f0 = New ADODB.Recordset
    End If
    If rs_ac = 0 Then
        Set rs_ac = New ADODB.Recordset
    End If
    Call Proc_009e23f0()
    If rs_124 = 0 Then
        Set rs_124 = New ADODB.Recordset
    End If
    rs_124.MoveFirst
    Do
        Set rs_124 = New ADODB.Recordset
        Set rs_fc = New ADODB.Recordset
        If Not (rs_ec.RecordCount) Then
            Set rs_124 = New ADODB.Recordset
        Else
            Set rs_124 = New ADODB.Recordset
        End If
        Set rs_124 = New ADODB.Recordset
        If 0x51a174 = Trim(0) Then
            Set rs_124 = New ADODB.Recordset
            If 68 < Len("") Then
                sVar_17c = "#####0.00"
                Call Proc_00705fd0()
            Else
            End If
            Set rs_124 = New ADODB.Recordset
            If 68 > Len("") Then
                Set rs_124 = New ADODB.Recordset
                If 136 < Len("") Then
                    sVar_17c = "#####0.00"
                    Call Proc_00705fd0()
                Else
                End If
            End If
            Set rs_124 = New ADODB.Recordset
            If 136 > Len("") Then
                Set rs_124 = New ADODB.Recordset
                sVar_17c = "#####0.00"
                Call Proc_00705fd0()
                Set rs_124 = New ADODB.Recordset
                sVar_17c = "####0"
                Call Proc_00705fd0()
                Set rs_124 = New ADODB.Recordset
                sVar_184 = "####0.00"
                Call Proc_00705fd0()
                Set rs_124 = New ADODB.Recordset
                sVar_18c = "#####0.00"
                Call Proc_00705fd0()
            Else
            End If
        End If
        Set rs_124 = New ADODB.Recordset
        If Not (0x51a174 = Trim(rs_f8!Name)) Then
            Set rs_124 = New ADODB.Recordset
            If "" <> Trim(rs_124!Naration) Then
                Set rs_124 = New ADODB.Recordset
            Else
            End If
        End If
        If Mid(gSql, 41, Len(gSql)) > 60 Then
            Set rs_124 = New ADODB.Recordset
            Set rs_7c = New ADODB.Recordset
            Set rs_f0 = New ADODB.Recordset
            Set rs_ac = New ADODB.Recordset
            Call Proc_009e23f0()
        Else
        End If
        Set rs_124 = New ADODB.Recordset
    Loop
    sVar_17c = "######0.00"
    Call Proc_00705fd0()
    Set rs_a8 = New ADODB.Recordset
    If Not (rs_a8.RecordCount) Then
        Set rs_a8 = New ADODB.Recordset
        rs_a8.MoveFirst
        Do
            Do
                Set rs_a8 = New ADODB.Recordset
                If Not rs_a8.EOF Then
                    Set rs_a8 = New ADODB.Recordset
                    sVar_17c = "######0.00"
                    Call Proc_00705fd0()
                    Set rs_a8 = New ADODB.Recordset
                    rs_a8.MoveNext
                    Set rs_a8 = New ADODB.Recordset
                End If
            Loop
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MovePrevious
            Set rs_a8 = New ADODB.Recordset
            If 0x4f9a8c = Trim(rs_a8!Type) Then
                Set rs_a8 = New ADODB.Recordset
            Else
                Set rs_a8 = New ADODB.Recordset
            End If
            sVar_17c = "######0.00"
            Call Proc_00705fd0()
            Set rs_a8 = New ADODB.Recordset
        Loop
    End If
    Call Proc_007069f0(vVar_184, 1)
    Set rs_c0 = New ADODB.Recordset
    sVar_17c = "#####0.00"
    Call Proc_00705fd0()
    Call Proc_00711b20()
    Call Proc_0070c930()
    Set rs_ac = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Set rs_124 = New ADODB.Recordset
    Set rs_a8 = New ADODB.Recordset
    Set rs_7c = New ADODB.Recordset
    Set rs_e8 = New ADODB.Recordset
    Set rs_a4 = New ADODB.Recordset
    sSqlQuery = "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount "
    sSqlQuery = "WHERE PTHL1.bt = '"
    sSqlQuery = "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_009e23f0()
    Call Proc_0070c930()
End Sub

Private Sub QueryData_9e3830(ByRef pArg1 As Variant)
    Dim rs_120 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_a8 As ADODB.Recordset
    Dim rs_ac As ADODB.Recordset
    Dim rs_c0 As ADODB.Recordset
    Dim rs_e4 As ADODB.Recordset
    Dim rs_e8 As ADODB.Recordset
    Dim rs_ec As ADODB.Recordset
    Dim rs_f4 As ADODB.Recordset
    Dim rs_f8 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_158 As String
    Dim sVar_16c As String
    Dim sVar_174 As String
    Dim sVar_17c As String
    Dim vVar_13c As Variant
    Dim vVar_288 As Variant
    Dim vVar_64 As Variant
    Dim vVar_d0 As Variant
    sSql_158 = "select * from company"
    Set rs_ac = New ADODB.Recordset
    Call OpenRecordset(rs_ac, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_ec = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_ec, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_ec = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Call OpenRecordset(rs_f4, "select * from trantype " & "where bt = '" & rs_ec!bt & "' " & _
        "  and tran_type = '" & rs_ec!tran_type & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c0, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_c0 = New ADODB.Recordset
    If Not (rs_c0.RecordCount) Then
        Set rs_c0 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    If Not (IsNull(rs_ec!TransportCode)) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_e4 = New ADODB.Recordset
    Call OpenRecordset(rs_e4, "select * from transport " & "where transportcode = " & _
        IIf(rs_ec!TransportCode, 0, rs_ec!TransportCode))
    Set rs_e4 = New ADODB.Recordset
    If Not (rs_e4.RecordCount) Then
        Set rs_e4 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    If Not (IsNull(rs_ec!agentcode)) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from agentmst " & "where agentcode = " & IIf(rs_ec, 0, rs_ec!agentcode))
    Set rs_a4 = New ADODB.Recordset
    If Not (rs_a4.RecordCount) Then
        Set rs_a4 = New ADODB.Recordset
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_120 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_120, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & _
        "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_a8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_a8, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_a8 = New ADODB.Recordset
        If Not rs_a8.EOF Then
            Set rs_a8 = New ADODB.Recordset
            vVar_64 = "PU"
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            vVar_d0 = "PU"
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_a8 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_a8 = New ADODB.Recordset
            Else
                Set rs_a8 = New ADODB.Recordset
            End If
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_24 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_24, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_24 = New ADODB.Recordset
        If Not rs_24.EOF Then
            Set rs_24 = New ADODB.Recordset
            vVar_64 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            vVar_d0 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_24 = New ADODB.Recordset
            Else
                Set rs_24 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_f8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_f8, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_f8 = New ADODB.Recordset
        If Not rs_f8.EOF Then
            Set rs_f8 = New ADODB.Recordset
            If "-" = "PU" Then
                Set rs_f8 = New ADODB.Recordset
            Else
                Set rs_f8 = New ADODB.Recordset
            End If
            Set rs_f8 = New ADODB.Recordset
            rs_f8.MoveNext
        End If
    Loop
    Set rs_ec = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_ec!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    Set rs_e8 = New ADODB.Recordset
    Call OpenRecordset(rs_e8, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & _
        "from addr b " & "where b.acc_code='" & rs_ec!acc_code & "'")
    Set rs_e8 = New ADODB.Recordset
    If Not (rs_e8.RecordCount) Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_ec!acc_code & "'")
    Set rs_ec = New ADODB.Recordset
    Set rs_e8 = New ADODB.Recordset
    Call OpenRecordset(rs_e8, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & _
        "from addr b " & "where b.acc_code='" & rs_ec!acc_code & "'")
    Set rs_e8 = New ADODB.Recordset
    If Not (rs_e8.RecordCount) Then
        Set rs_e8 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    Do
        vVar_13c = vVar_288.Value
    Loop
    If rs_78 = 0 Then
        Set rs_78 = New ADODB.Recordset
    Else
    End If
    If rs_ec = 0 Then
        Set rs_ec = New ADODB.Recordset
    End If
    If rs_ac = 0 Then
        Set rs_ac = New ADODB.Recordset
    End If
    Call Proc_009eb410()
    If rs_120 = 0 Then
        Set rs_120 = New ADODB.Recordset
    End If
    rs_120.MoveFirst
    Do
        Set rs_120 = New ADODB.Recordset
        If Not rs_120.EOF Then
            Set rs_f8 = New ADODB.Recordset
            If Not (rs_e8.RecordCount) Then
                Set rs_120 = New ADODB.Recordset
            Else
                Set rs_120 = New ADODB.Recordset
            End If
            Set rs_120 = New ADODB.Recordset
            sVar_16c = "####0"
            Call Proc_00705fd0()
            Set rs_120 = New ADODB.Recordset
            sVar_174 = "####0.00"
            Call Proc_00705fd0()
            Set rs_120 = New ADODB.Recordset
            sVar_17c = "#####0.00"
            Call Proc_00705fd0()
            Set rs_120 = New ADODB.Recordset
            If "" <> Trim(rs_120!Naration) Then
                Set rs_120 = New ADODB.Recordset
            Else
            End If
            Set rs_78 = New ADODB.Recordset
            Set rs_ec = New ADODB.Recordset
            Set rs_ac = New ADODB.Recordset
            Call Proc_009eb410()
            Set rs_120 = New ADODB.Recordset
            rs_120.MoveNext
        End If
    Loop
    sVar_16c = "#####0.00"
    Call Proc_00705fd0()
    Set rs_a8 = New ADODB.Recordset
    If Not (rs_a8.RecordCount) Then
        Set rs_a8 = New ADODB.Recordset
        rs_a8.MoveFirst
    End If
    Do
        Set rs_a8 = New ADODB.Recordset
        If Not rs_a8.EOF Then
            Set rs_a8 = New ADODB.Recordset
            sVar_16c = "#####0.00"
            Call Proc_00705fd0()
            Set rs_a8 = New ADODB.Recordset
            rs_a8.MoveNext
            Set rs_a8 = New ADODB.Recordset
            If Not rs_a8.EOF Then
                Set rs_a8 = New ADODB.Recordset
                rs_a8.MovePrevious
                Set rs_a8 = New ADODB.Recordset
                If 0x4f9a8c = Trim(rs_a8!Type) Then
                    Set rs_a8 = New ADODB.Recordset
                Else
                    Set rs_a8 = New ADODB.Recordset
                End If
                sVar_16c = "#####0.00"
                Call Proc_00705fd0()
                Set rs_a8 = New ADODB.Recordset
                rs_a8.MoveNext
            End If
        End If
    Loop
    Set rs_78 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Call Proc_009eb410()
    Set rs_78 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Call Proc_009eb410()
    Set rs_ac = New ADODB.Recordset
    Set rs_c0 = New ADODB.Recordset
    Call Proc_009ebe70()
    Set rs_ac = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_120 = New ADODB.Recordset
    Set rs_a8 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_e4 = New ADODB.Recordset
    Set rs_a4 = New ADODB.Recordset
    sSqlQuery = "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount "
    sSqlQuery = "WHERE PTHL1.bt = '"
    sSqlQuery = "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_009eb410()
    Call Proc_0070c930()
End Sub

Private Sub Proc_009ebe70(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim sVar_14 As String
    Call Proc_007069f0(0, 1)
    If pArg7 = 1 Then
        sVar_14 = "#####0.00"
        Call Proc_00705fd0()
    Else
    End If
End Sub

Private Sub QueryData_9ec210(ByRef pArg1 As Variant)
    Dim rs_100 As ADODB.Recordset
    Dim rs_104 As ADODB.Recordset
    Dim rs_12c As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_a8 As ADODB.Recordset
    Dim rs_ac As ADODB.Recordset
    Dim rs_b0 As ADODB.Recordset
    Dim rs_c8 As ADODB.Recordset
    Dim rs_ec As ADODB.Recordset
    Dim rs_f0 As ADODB.Recordset
    Dim rs_f4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_164 As String
    Dim sVar_164 As String
    Dim sVar_180 As String
    Dim sVar_188 As String
    Dim sVar_190 As String
    Dim sVar_b4 As String
    Dim vVar_148 As Variant
    Dim vVar_2c0 As Variant
    Dim vVar_2f4 As Variant
    Dim vVar_64 As Variant
    Dim vVar_d8 As Variant
    sSql_164 = "select * from company"
    Set rs_b0 = New ADODB.Recordset
    Call OpenRecordset(rs_b0, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_f4, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Set rs_100 = New ADODB.Recordset
    Call OpenRecordset(rs_100, "select * from trantype " & "where bt = '" & rs_f4!bt & "' " & _
        "  and tran_type = '" & rs_f4!tran_type & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_c8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c8, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    If rs_c8 = 0 Then
        Set rs_c8 = New ADODB.Recordset
    End If
    If rs_c8.RecordCount > 0 Then
        If rs_c8 = 0 Then
            Set rs_c8 = New ADODB.Recordset
        End If
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select * from transport " & "where transportcode = " & _
        IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode))
    If rs_ec = 0 Then
        Set rs_ec = New ADODB.Recordset
    End If
    If rs_ec.RecordCount > 0 Then
        If rs_ec = 0 Then
            Set rs_ec = New ADODB.Recordset
        End If
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from agentmst " & "where agentcode = " & IIf(rs_f4, 0, rs_f4!agentcode))
    If rs_a4 = 0 Then
        Set rs_a4 = New ADODB.Recordset
    End If
    If rs_a4.RecordCount > 0 Then
        If rs_a4 = 0 Then
            Set rs_a4 = New ADODB.Recordset
        End If
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_12c = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_12c, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, LRH.LR_NO,LRH.LR_DATE,ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno " & _
        "FROM PTL, Item , LRH " & "WHERE PTL.ItemCode = Item.ItemCode " & "  AND PTL.BT= '" & _
        IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "' " & "  AND PTL.BT = LRH.BT " & _
        "  AND PTL.VCHNO = LRH.VCHNO " & "  AND PTL.TRAN_TYPE = LRH.TRAN_TYPE " & _
        "  AND PTL.LINE_NO = LRH.LINE_NO " & "ORDER BY format(val(LRH.LR_NO),'0000000'),PTL.LINE_NO")
    If gDefaultTranType = "Purchase" Then
        Set rs_ac = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_ac, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_ac = New ADODB.Recordset
        If Not rs_ac.EOF Then
            Set rs_ac = New ADODB.Recordset
            vVar_64 = "PU"
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            vVar_d8 = "PU"
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_ac = New ADODB.Recordset
            Else
                Set rs_ac = New ADODB.Recordset
            End If
            Set rs_ac = New ADODB.Recordset
            rs_ac.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_24 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_24, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & _
        pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Do
        Set rs_24 = New ADODB.Recordset
        If Not rs_24.EOF Then
            Set rs_24 = New ADODB.Recordset
            vVar_64 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            vVar_d8 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_24 = New ADODB.Recordset
            Else
                Set rs_24 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_104 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_104, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_104 = New ADODB.Recordset
        If Not rs_104.EOF Then
            Set rs_104 = New ADODB.Recordset
            If "-" = rs_104!Type Then
                Set rs_104 = New ADODB.Recordset
            Else
                Set rs_104 = New ADODB.Recordset
            End If
            Set rs_104 = New ADODB.Recordset
            rs_104.MoveNext
        End If
    Loop
    Set rs_f4 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f4 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Call OpenRecordset(rs_f0, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & _
        "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    If Not (rs_f0.RecordCount) Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_f4 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f4 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Call OpenRecordset(rs_f0, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no " & _
        "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    If Not (rs_f0.RecordCount) Then
        Set rs_f0 = New ADODB.Recordset
        If "" <> Trim(rs_f0!mobile_no) Then
            Set rs_f0 = New ADODB.Recordset
        End If
    End If
    Set rs_f4 = New ADODB.Recordset
    Do
        vVar_148 = vVar_2f4.Value
    Loop
    Set rs_100 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_009f5180()
    Set rs_12c = New ADODB.Recordset
    rs_12c.MoveFirst
    sVar_b4 = 0x51a944
    Do
        Set rs_12c = New ADODB.Recordset
        Set rs_a8 = New ADODB.Recordset
        Call OpenRecordset(rs_a8, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
            "From PTLL, AddOns " & "WHERE PTLL.bt = '" & rs_100!report_name & "' " & _
            "  and PTLL.tran_type = '" & rs_f4!tran_type & "' " & "  and PTLL.vchno = '" & rs_f4!VchNo & _
            "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "  and ptll.line_no = " & vVar_2c0 & " " & _
            "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
        Do
            Set rs_a8 = New ADODB.Recordset
            If Not rs_12c.EOF Then
                Set rs_a8 = New ADODB.Recordset
                If "-" = rs_100!report_name Then
                    Set rs_a8 = New ADODB.Recordset
                End If
                Set rs_a8 = New ADODB.Recordset
            End If
        Loop
    Loop
    sVar_180 = "#0.00"
    Call Proc_00705fd0()
    sVar_164 = 0x51a9e4
    Set rs_12c = New ADODB.Recordset
    If Left(rs_12c!lr_no, 5) <> 0x51a944 Then
        Set rs_12c = New ADODB.Recordset
    End If
    Set rs_12c = New ADODB.Recordset
    sVar_180 = "####0.000"
    Call Proc_00705fd0()
    Set rs_12c = New ADODB.Recordset
    sVar_188 = "####0.00"
    Call Proc_00705fd0()
    Set rs_12c = New ADODB.Recordset
    sVar_190 = "#####0.00"
    Call Proc_00705fd0()
    Set rs_12c = New ADODB.Recordset
    If "" <> Trim(rs_12c!Naration) Then
        Set rs_12c = New ADODB.Recordset
    Else
    End If
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_009f5180()
    Set rs_12c = New ADODB.Recordset
    rs_12c.MoveNext
    sVar_180 = "######0.00"
    Call Proc_00705fd0()
    Set rs_ac = New ADODB.Recordset
    If Not (rs_ac.RecordCount) Then
        Set rs_ac = New ADODB.Recordset
        rs_ac.MoveFirst
    End If
    Do
        Set rs_ac = New ADODB.Recordset
        If Not rs_ac.EOF Then
            Set rs_ac = New ADODB.Recordset
            sVar_180 = "######0.00"
            Call Proc_00705fd0()
            Set rs_ac = New ADODB.Recordset
            If 0x4f9a8c = Trim(rs_ac!Type) Then
                Set rs_ac = New ADODB.Recordset
            Else
                Set rs_ac = New ADODB.Recordset
            End If
            Set rs_ac = New ADODB.Recordset
            rs_ac.MoveNext
        End If
    Loop
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_009f5180()
    sVar_180 = "######0.00"
    Call Proc_00705fd0()
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_009f5180()
    Set rs_b0 = New ADODB.Recordset
    Set rs_c8 = New ADODB.Recordset
    Call Proc_009f6150()
    Set rs_b0 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_12c = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_a4 = New ADODB.Recordset
    sSqlQuery = "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode "
    sSqlQuery = "WHERE PTL.BT= '"
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_009f6150(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim sVar_14 As String
    Call Proc_007069f0(0, 1)
    If pArg7 = 1 Then
        sVar_14 = "#####0.00"
        Call Proc_00705fd0()
        Call Proc_00711b20()
    End If
End Sub

Private Sub QueryData_9f7980(ByRef pArg1 As Variant)
    Dim rs_100 As ADODB.Recordset
    Dim rs_104 As ADODB.Recordset
    Dim rs_12c As ADODB.Recordset
    Dim rs_130 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_78 As ADODB.Recordset
    Dim rs_a4 As ADODB.Recordset
    Dim rs_a8 As ADODB.Recordset
    Dim rs_ac As ADODB.Recordset
    Dim rs_b0 As ADODB.Recordset
    Dim rs_c8 As ADODB.Recordset
    Dim rs_ec As ADODB.Recordset
    Dim rs_f0 As ADODB.Recordset
    Dim rs_f4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_168 As String
    Dim sVar_184 As String
    Dim sVar_18c As String
    Dim sVar_194 As String
    Dim sVar_19c As String
    Dim sVar_1a4 As String
    Dim sVar_1ac As String
    Dim sVar_1b4 As String
    Dim sVar_1bc As String
    Dim sVar_1c4 As String
    Dim sVar_1cc As String
    Dim sVar_b4 As String
    Dim vVar_14c As Variant
    Dim vVar_338 As Variant
    Dim vVar_36c As Variant
    Dim vVar_64 As Variant
    Dim vVar_d8 As Variant
    sSql_168 = "select * from company"
    Set rs_b0 = New ADODB.Recordset
    Call OpenRecordset(rs_b0, "select * from company")
    If gDefaultTranType = "Purchase" Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_f4, "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_f4 = New ADODB.Recordset
    Set rs_100 = New ADODB.Recordset
    Call OpenRecordset(rs_100, "select * from trantype " & "where bt = '" & rs_f4!bt & "' " & _
        "  and tran_type = '" & rs_f4!tran_type & "'")
    If gDefaultTranType = "Purchase" Then
        Set rs_c8 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_c8, "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & _
        IIf(0, "PU", "SL") & "'")
    Set rs_c8 = New ADODB.Recordset
    If Not (rs_c8.RecordCount) Then
        Set rs_c8 = New ADODB.Recordset
    End If
    Set rs_f4 = New ADODB.Recordset
    If Not (IsNull(rs_f4!TransportCode)) Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Set rs_ec = New ADODB.Recordset
    Call OpenRecordset(rs_ec, "select * from transport " & "where transportcode = " & _
        IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode))
    Set rs_ec = New ADODB.Recordset
    If Not (rs_ec.RecordCount) Then
        Set rs_ec = New ADODB.Recordset
    End If
    Set rs_f4 = New ADODB.Recordset
    If Not (IsNull(rs_f4!agentcode)) Then
        Set rs_f4 = New ADODB.Recordset
    End If
    Set rs_a4 = New ADODB.Recordset
    Call OpenRecordset(rs_a4, "select * from agentmst " & "where agentcode = " & IIf(rs_f4, 0, rs_f4!agentcode))
    Set rs_a4 = New ADODB.Recordset
    If Not (rs_a4.RecordCount) Then
        Set rs_a4 = New ADODB.Recordset
    End If
    If gDefaultTranType = "Purchase" Then
        Set rs_130 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_130, "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno,ptl.cut " & _
        "FROM PTL, Item  " & "WHERE PTL.ItemCode = Item.ItemCode " & "  AND PTL.BT= '" & IIf(0, "PU", "SL") & _
        "' " & "  AND PTL.ID_NO='" & pArg1 & "' " & "ORDER BY PTL.LINE_NO")
    If gDefaultTranType = "Purchase" Then
        Set rs_ac = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_ac, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_ac = New ADODB.Recordset
        If Not rs_ac.EOF Then
            Set rs_ac = New ADODB.Recordset
            vVar_64 = "PU"
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            vVar_d8 = "PU"
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "PU" = 101 Then
                Set rs_ac = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_ac = New ADODB.Recordset
            Else
                Set rs_ac = New ADODB.Recordset
            End If
            Set rs_ac = New ADODB.Recordset
            rs_ac.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_24 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_24, "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
        "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & _
        pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
        "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Do
        Set rs_24 = New ADODB.Recordset
        If Not rs_24.EOF Then
            Set rs_24 = New ADODB.Recordset
            vVar_64 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            vVar_d8 = "PU"
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If ("PU" + 50) = 101 Then
                Set rs_24 = New ADODB.Recordset
            End If
            If "-" = "PU" Then
                Set rs_24 = New ADODB.Recordset
            Else
                Set rs_24 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
        End If
    Loop
    If gDefaultTranType = "Purchase" Then
        Set rs_104 = New ADODB.Recordset
    End If
    Call OpenRecordset(rs_104, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & _
        pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    Do
        Set rs_104 = New ADODB.Recordset
        If Not rs_104.EOF Then
            Set rs_104 = New ADODB.Recordset
            If "-" = "PU" Then
                Set rs_104 = New ADODB.Recordset
            Else
                Set rs_104 = New ADODB.Recordset
            End If
            Set rs_104 = New ADODB.Recordset
            rs_104.MoveNext
        End If
    Loop
    Set rs_f4 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f4 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Call OpenRecordset(rs_f0, "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & _
        "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    If Not (rs_f0.RecordCount) Then
        Set rs_f0 = New ADODB.Recordset
    End If
    Set rs_f4 = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Call OpenRecordset(rs_78, "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f4 = New ADODB.Recordset
    Set rs_f0 = New ADODB.Recordset
    Call OpenRecordset(rs_f0, "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no " & _
        "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'")
    Set rs_f0 = New ADODB.Recordset
    If Not (rs_f0.RecordCount) Then
        Set rs_f0 = New ADODB.Recordset
        If "" <> Trim(rs_f0!mobile_no) Then
            Set rs_f0 = New ADODB.Recordset
        End If
    End If
    Set rs_f4 = New ADODB.Recordset
    Set rs_12c = New ADODB.Recordset
    rs_12c.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_f4 = New ADODB.Recordset
    Do
        vVar_14c = vVar_36c.Value
    Loop
    Set rs_100 = New ADODB.Recordset
    If rs_a4 = 0 Then
        Set rs_a4 = New ADODB.Recordset
    Else
    End If
    If rs_ec = 0 Then
        Set rs_ec = New ADODB.Recordset
    End If
    If rs_78 = 0 Then
        Set rs_78 = New ADODB.Recordset
    End If
    If rs_f4 = 0 Then
        Set rs_f4 = New ADODB.Recordset
    End If
    If rs_b0 = 0 Then
        Set rs_b0 = New ADODB.Recordset
    End If
    Call Proc_00a01730()
    If rs_130 = 0 Then
        Set rs_130 = New ADODB.Recordset
    End If
    If rs_130 = 0 Then
        Set rs_130 = New ADODB.Recordset
    End If
    rs_130.MoveFirst
    sVar_b4 = 0x51a944
    Do
        Set rs_130 = New ADODB.Recordset
        Set rs_a8 = New ADODB.Recordset
        Call OpenRecordset(rs_a8, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
            "From PTLL, AddOns " & "WHERE PTLL.bt = '" & rs_100!report_name & "' " & _
            "  and PTLL.tran_type = '" & Trim(rs_f0!City) & " " & rs_f0!State & "' " & _
            "  and PTLL.vchno = '" & 0!VchNo & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
            "  and ptll.line_no = " & vVar_338 & " " & _
            "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
        Do
            Set rs_a8 = New ADODB.Recordset
            If Not rs_104.EOF Then
                Set rs_a8 = New ADODB.Recordset
                If "-" = rs_100!report_name Then
                    Set rs_a8 = New ADODB.Recordset
                End If
                Set rs_a8 = New ADODB.Recordset
            End If
        Loop
    Loop
    Set rs_130 = New ADODB.Recordset
    sVar_184 = "JV"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_18c = "##0.#0"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_194 = "#####0.00"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_19c = "####0.00"
    Call Proc_00705fd0()
    sVar_1a4 = "#####0.00"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_1ac = "JV"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_1b4 = "##0.#0"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_1bc = "#####0.00"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    sVar_1c4 = "####0.00"
    Call Proc_00705fd0()
    sVar_1cc = "#####0.00"
    Call Proc_00705fd0()
    Set rs_130 = New ADODB.Recordset
    If "" <> Trim(0x51b0d4) Then
        Set rs_130 = New ADODB.Recordset
    Else
    End If
    Set rs_a4 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_00a01730()
    Set rs_130 = New ADODB.Recordset
    rs_130.MoveNext
    sVar_184 = "######0.00"
    Call Proc_00705fd0()
    sVar_18c = "######0.00"
    Call Proc_00705fd0()
    Set rs_ac = New ADODB.Recordset
    If Not (rs_130.RecordCount) Then
        Set rs_ac = New ADODB.Recordset
    End If
    Do
        Set rs_ac = New ADODB.Recordset
        If Not rs_104.EOF Then
            Set rs_ac = New ADODB.Recordset
            sVar_184 = "######0.00"
            Call Proc_00705fd0()
            Set rs_ac = New ADODB.Recordset
            sVar_18c = "######0.00"
            Call Proc_00705fd0()
            Set rs_ac = New ADODB.Recordset
            rs_ac.MoveNext
            Set rs_ac = New ADODB.Recordset
            If Not rs_ac.EOF Then
                Set rs_ac = New ADODB.Recordset
                rs_ac.MovePrevious
                Set rs_ac = New ADODB.Recordset
                If 0x4f9a8c = Trim(rs_130!Type) Then
                    Set rs_ac = New ADODB.Recordset
                Else
                    Set rs_ac = New ADODB.Recordset
                End If
                sVar_184 = "######0.00"
                Call Proc_00705fd0()
                sVar_18c = "######0.00"
                Call Proc_00705fd0()
                Set rs_ac = New ADODB.Recordset
                rs_ac.MoveNext
            End If
        End If
    Loop
    Set rs_a4 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_00a01730()
    Set rs_a4 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Call Proc_00a01730()
    Set rs_f4 = New ADODB.Recordset
    Set rs_b0 = New ADODB.Recordset
    Set rs_c8 = New ADODB.Recordset
    Call Proc_00a030d0()
    Set rs_b0 = New ADODB.Recordset
    Set rs_f4 = New ADODB.Recordset
    Set rs_130 = New ADODB.Recordset
    Set rs_ac = New ADODB.Recordset
    Set rs_78 = New ADODB.Recordset
    Set rs_ec = New ADODB.Recordset
    Set rs_a4 = New ADODB.Recordset
    sSqlQuery = "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode "
    sSqlQuery = "WHERE PTL.BT= '"
    sSqlQuery = "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount "
    sSqlQuery = "WHERE PTHL1.bt = '"
    sSqlQuery = "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"
    sSqlQuery = "select * from infremcrosstab "
    sSqlQuery = "where infremuid = "
    sSqlQuery = "Select * from infrem "
    sSqlQuery = "order by bt,vchno"
End Sub

Private Sub Proc_00a01730()
    Call Proc_0070c930()
End Sub

Private Sub Proc_00a030d0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim sVar_14 As String
    Dim sVar_1c As String
    Dim sVar_24 As String
    Dim sVar_2c As String
    Dim sVar_34 As String
    Dim sVar_3c As String
    Call Proc_007069f0(0, 1)
    If pArg7 = 1 Then
        sVar_14 = "JV"
        Call Proc_00705fd0()
        sVar_1c = "#####0.00"
        Call Proc_00705fd0()
        sVar_24 = "#####0.00"
        Call Proc_00705fd0()
        sVar_2c = "JV"
        Call Proc_00705fd0()
        sVar_34 = "#####0.00"
        Call Proc_00705fd0()
        sVar_3c = "#####0.00"
        Call Proc_00705fd0()
        Call Proc_00711b20()
    End If
End Sub
