-- =============================================================================
-- Core Standard Modules (MainModule.bas, modulereg.bas, Modulereg_dos.bas) — SQL Queries
-- Shared database helpers, voucher posting, BOM tree, and register SQL builders
-- Total Reconstructed SQL Logic Entries: 232
-- =============================================================================

-- [Source: Modules/MainModule.bas :: GetPrintSetup @ 0x00703df0]
select * from print where prog_name = '${pArg1}';
-- VB6 Expression: "select * from print where prog_name = '" & pArg1 & "'"

-- [Source: Modules/MainModule.bas :: OpenRecordset @ 0x007087c0]
8;
-- VB6 Expression: 8

-- [Source: Modules/MainModule.bas :: OpenRecordsetCon @ 0x00708860]
8;
-- VB6 Expression: 8

-- [Source: Modules/MainModule.bas :: CheckUserFormRights @ 0x0070b100]
where companyno =;

-- [Source: Modules/MainModule.bas :: LoadSysSetup @ 0x0070cc30]
select * from Addons;

-- [Source: Modules/MainModule.bas :: LoadSysSetup @ 0x0070cc30]
select * from syssetupo;

-- [Source: Modules/MainModule.bas :: LoadSysSetup @ 0x0070cc30]
[Recordset.Find] "field_name = 'A.E.D';
-- VB6 Expression: [Recordset.Find] "field_name = 'A.E.D'"

-- [Source: Modules/MainModule.bas :: LoadSysSetup @ 0x0070cc30]
[Recordset.Find] "field_name = 'B.E.D';
-- VB6 Expression: [Recordset.Find] "field_name = 'B.E.D'"

-- [Source: Modules/MainModule.bas :: LoadSysSetup @ 0x0070cc30]
[Recordset.Find] "field_name = 'S.E.D';
-- VB6 Expression: [Recordset.Find] "field_name = 'S.E.D'"

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Master @ 0x0070dea0]
select max(lVL) from accmst where grp_flag = 'Y';

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Master @ 0x0070dea0]
Select a.*, B.* from accmst a, accbom b  Where Grp_Flag = 'Y' and a.Acc_Code = b.Compon_Code  And right(a.Final_Grp,1) in (${pArg5})   and a.lvl = ${CStr(1)}  order by Acc_code  order by bls_code,name,Acc_code;
-- VB6 Expression: "Select a.*, B.* from accmst a, accbom b " & " Where Grp_Flag = 'Y' and a.Acc_Code = b.Compon_Code  " & "And right(a.Final_Grp,1) in (" & pArg5 & ") " & "  and a.lvl = " & CStr(1) & " " & " order by Acc_code " & " order by bls_code,name,Acc_code "

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Master @ 0x0070dea0]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Tree @ 0x00710310]
update AccMst set LVL = 0;

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Tree @ 0x00710310]
where Acc_Code = 'A000000001';

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Tree @ 0x00710310]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Tree @ 0x00710310]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Modules/MainModule.bas :: UpdateBOMLevel_Tree @ 0x00710310]
order by Acc_code;

-- [Source: Modules/MainModule.bas :: RebuildAccountHierarchy @ 0x00712ba0]
select max(lVL) from accmst where grp_flag = 'Y';

-- [Source: Modules/MainModule.bas :: RebuildAccountHierarchy @ 0x00712ba0]
Select a.*, B.* from accmst a, accbom b  Where (a.Acc_Code = b.Compon_Code  And a.Grp_Flag = 'Y'  And ${pArg6}  And right(a.Final_Grp,1) in (${pArg5})   and a.lvl = ${CStr(1)})  order by Acc_code  order by bls_code,name,Acc_code;
-- VB6 Expression: "Select a.*, B.* from accmst a, accbom b " & " Where (a.Acc_Code = b.Compon_Code  " & "And a.Grp_Flag = 'Y' " & " And " & pArg6 & " " & " And right(a.Final_Grp,1) in (" & pArg5 & ") " & "  and a.lvl = " & CStr(1) & ") " & " order by Acc_code " & " order by bls_code,name,Acc_code "

-- [Source: Modules/MainModule.bas :: InitDefaultTranTypes @ 0x00714cd0]
Select * from TranType;

-- [Source: Modules/MainModule.bas :: GetHelpNar @ 0x007176b0]
select description from HelpNar where shortkey = ';

-- [Source: Modules/MainModule.bas :: GetHelpToolTip @ 0x00717ce0]
Select Description from HelpToolTip where TranType = ';

-- [Source: Modules/MainModule.bas :: IsRecordExist @ 0x00718810]
gSql;
-- VB6 Expression: gSql

-- [Source: Modules/MainModule.bas :: IsRecordExist @ 0x00718810]
select * from;

-- [Source: Modules/MainModule.bas :: IsRecordExist @ 0x00718810]
where;

-- [Source: Modules/MainModule.bas :: FillComboSQL @ 0x00718ae0]
gVar_18930a0;
-- VB6 Expression: gVar_18930a0

-- [Source: Modules/MainModule.bas :: FillComboSQL @ 0x00718ae0]
SELECT;

-- [Source: Modules/MainModule.bas :: FillComboSQL @ 0x00718ae0]
WHERE;

-- [Source: Modules/MainModule.bas :: FillComboSQL @ 0x00718ae0]
ORDER BY;

-- [Source: Modules/MainModule.bas :: GetNextUID @ 0x00718fe0]
select uid from uid;

-- [Source: Modules/MainModule.bas :: GetNextUID_Con @ 0x007194c0]
select uid from uid;

-- [Source: Modules/modulereg.bas :: Proc_0098d650 @ 0x0098d650]
delete from ldr1;

-- [Source: Modules/modulereg.bas :: Proc_0098e6e0 @ 0x0098e6e0]
delete from ldr1;

-- [Source: Modules/modulereg.bas :: Proc_00992650 @ 0x00992650]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Modules/modulereg.bas :: Proc_00992650 @ 0x00992650]
select * from ldr1 order by acc_code;

-- [Source: Modules/modulereg.bas :: Proc_00992650 @ 0x00992650]
[Recordset.Find] "Name = '${pArg1.Value}';
-- VB6 Expression: [Recordset.Find] "Name = '" & pArg1.Value & "'"

-- [Source: Modules/modulereg.bas :: Proc_00992650 @ 0x00992650]
delete from ldr1;

-- [Source: Modules/Modulereg_dos.bas :: Proc_00993de0 @ 0x00993de0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Modules/Modulereg_dos.bas :: Proc_00993de0 @ 0x00993de0]
delete from tmpprn1;

-- [Source: Modules/Modulereg_dos.bas :: Proc_00993de0 @ 0x00993de0]
select * from tmpprn1;

-- [Source: Modules/Modulereg_dos.bas :: Proc_00993de0 @ 0x00993de0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(pArg1.Value, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(pArg1.Value, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Modules/Modulereg_dos.bas :: Proc_00993de0 @ 0x00993de0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type, sum(PTHL.Amount) AS [Total] From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type UNION  SELECT AddOns1.AddOns, AddOns1.NAME,PTHL1.type, sum(PTHL1.Amount) AS [Total] From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type, sum(PTHL.Amount) AS [Total] " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type " & "UNION  " & "SELECT AddOns1.AddOns, AddOns1.NAME,PTHL1.type, sum(PTHL1.Amount) AS [Total] " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type"

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
select a.name from AccMst a where a.acc_code='${rs_64!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_64!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_64!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_64!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_0099a130 @ 0x0099a130]
select name from AgentMst  where AgentCode=${rs_64!AgentCode};
-- VB6 Expression: "select name from AgentMst " & " where AgentCode=" & rs_64!AgentCode

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a1fe0 @ 0x009a1fe0]
select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,c.acc_code as PartyCode,a.qty,a.value  from jobissue a,item b,accmst c  where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code  and a.BILLNO='${pArg1}';
-- VB6 Expression: "select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,c.acc_code as PartyCode,a.qty,a.value " & " from jobissue a,item b,accmst c " & " where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code " & " and a.BILLNO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a1fe0 @ 0x009a1fe0]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a1fe0 @ 0x009a1fe0]
select * from AccMst where acc_code='${0!partycode}';
-- VB6 Expression: "select * from AccMst where acc_code='" & 0!partycode & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a1fe0 @ 0x009a1fe0]
select * from addr where acc_code='${rs_14!acc_code}';
-- VB6 Expression: "select * from addr where acc_code='" & rs_14!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT= '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT= '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )   AND PTHL.AddOns=[AddOns].[ADDONS] AND PTHL.BT= '" & IIf(0, "PU", "SL") & "' and  PTHL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & "FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & "WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 ) " & "  AND PTHL.AddOns=[AddOns].[ADDONS]" & " AND PTHL.BT= '" & IIf(0, "PU", "SL") & "' and  PTHL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select * from takadet where id_no='${pArg1}' order by line_no,line;
-- VB6 Expression: "select * from takadet " & "where id_no='" & pArg1 & "' " & "order by line_no,line"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select a.name from AccMst a where a.acc_code='${rs_58!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_58!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_58!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_58!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009a4850 @ 0x009a4850]
select name from AgentMst  where AgentCode=${rs_58!AgentCode};
-- VB6 Expression: "select name from AgentMst " & " where AgentCode=" & rs_58!AgentCode

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT= '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT= '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
select * from transport where transportcode = ${IIf(rs_44, 0, rs_44!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_44, 0, rs_44!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value,ptl.naration,PTL.UNIT FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value,ptl.naration,PTL.UNIT " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
select * from unitmst;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
select a.name from AccMst a where a.acc_code='${rs_44!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_44!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_44!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_44!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
gSql;
-- VB6 Expression: gSql

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
[Recordset.Find] "unit = '${rs_48!UNIT}';
-- VB6 Expression: [Recordset.Find] "unit = '" & rs_48!UNIT & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
where bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ab800 @ 0x009ab800]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select * from transport where transportcode = ${IIf(rs_b8, 0, rs_b8!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_b8, 0, rs_b8!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
SELECT Item.Name, Item.HSN_Code, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, Item.HSN_Code, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '${IIf(0, rs_80!amount, rs_80!amount)}'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, rs_80!amount, rs_80!amount) & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select * from unitmst;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select a.name from AccMst a where a.acc_code='${rs_b8!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_b8!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_NO from addr b where b.acc_code='${rs_b8!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_NO " & "from addr b " & "where b.acc_code='" & rs_b8!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_No from addr b where b.acc_code='${rs_b8!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,b.Tin_No " & "from addr b " & "where b.acc_code='" & rs_b8!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
[Recordset.Find] "unit = '${rs_e0!UNIT}';
-- VB6 Expression: [Recordset.Find] "unit = '" & rs_e0!UNIT & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
where bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009afd90 @ 0x009afd90]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "CN", "DN") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "CN", "DN") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from agentmst where agentcode = ${IIf(rs_c0!agentcode, 0, rs_c0!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_c0!agentcode, 0, rs_c0!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from transport where transportcode = ${IIf(rs_c0!TransportCode, 0, rs_c0!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_c0!TransportCode, 0, rs_c0!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit, PTL.Acc_Code FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "CN", "DN") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration, PTL.Unit, PTL.Acc_Code " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "CN", "DN") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select a.name from AccMst a where a.acc_code='${rs_e8!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_e8!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from TranType WHERE bt ='${rs_c0!bt}'   AND tran_type = '${rs_c0!tran_type}';
-- VB6 Expression: "select * from TranType " & "WHERE bt ='" & rs_c0!bt & "' " & "  AND tran_type = '" & rs_c0!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "CN", "DN") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select * from unitmst;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select a.name from AccMst a where a.acc_code='${rs_c0!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_c0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_c0!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_c0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
[Recordset.Find] "unit = '${rs_e8!UNIT}';
-- VB6 Expression: [Recordset.Find] "unit = '" & rs_e8!UNIT & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
where bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009b65c0 @ 0x009b65c0]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select * from transport where transportcode = ${IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select * from agentmst where agentcode = ${IIf(rs_dc!agentcode, 0, rs_dc!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_dc!agentcode, 0, rs_dc!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select a.name from AccMst a where a.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
where bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009bcfb0 @ 0x009bcfb0]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select * from transport where transportcode = ${IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_dc!TransportCode, 0, rs_dc!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select * from agentmst where agentcode = ${IIf(rs_dc!agentcode, 0, rs_dc!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_dc!agentcode, 0, rs_dc!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select a.name from AccMst a where a.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll from addr b where b.acc_code='${rs_dc!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll " & "from addr b " & "where b.acc_code='" & rs_dc!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
where bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009c5720 @ 0x009c5720]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from trantype where bt = '${rs_f0!bt}'   and tran_type = '${rs_f0!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_f0!bt & "' " & "  and tran_type = '" & rs_f0!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from transport where transportcode = ${IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from control where prog_name = 'TRANSPORT';
-- VB6 Expression: "select * from control " & "where prog_name = 'TRANSPORT'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from infrem where bt = '" & IIf(0, "PU", "SL") & "'   and id_no = '${pArg1}'   and remcode = '" & Format(rs_e8!no_2, "O") & "';
-- VB6 Expression: "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no = '" & pArg1 & "' " & "  and remcode = '" & Format(rs_e8!no_2, "O") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select * from agentmst where agentcode = ${IIf(rs_f0, 0, rs_f0!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_f0, 0, rs_f0!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select a.name from AccMst a where a.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day from addr b where b.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no from addr b where b.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009cd920 @ 0x009cd920]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "CN", "DN") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "CN", "DN") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from trantype where bt = '${rs_f0!bt}'   and tran_type = '${rs_f0!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_f0!bt & "' " & "  and tran_type = '" & rs_f0!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "CN", "DN") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "CN", "DN") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from transport where transportcode = ${IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_f0!TransportCode, 0, rs_f0!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select * from agentmst where agentcode = ${IIf(rs_f0, 0, rs_f0!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_f0, 0, rs_f0!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "CN", "DN") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "CN", "DN") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "CN", "DN") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "CN", "DN") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select a.name from AccMst a where a.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day from addr b where b.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no from addr b where b.acc_code='${rs_f0!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & "from addr b " & "where b.acc_code='" & rs_f0!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
WHERE PTHL1.bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009d87d0 @ 0x009d87d0]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from trantype where bt = '${rs_ec!bt}'   and tran_type = '${rs_ec!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_ec!bt & "' " & "  and tran_type = '" & rs_ec!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from transport where transportcode = ${IIf(rs_ec!TransportCode, 0, rs_ec!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_ec!TransportCode, 0, rs_ec!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select * from agentmst where agentcode = ${IIf(rs_ec, 0, rs_ec!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_ec, 0, rs_ec!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code " & "FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "WHERE PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select a.name from AccMst a where a.acc_code='${rs_ec!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_ec!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day from addr b where b.acc_code='${rs_ec!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & "from addr b " & "where b.acc_code='" & rs_ec!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no from addr b where b.acc_code='${rs_ec!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no " & "from addr b " & "where b.acc_code='" & rs_ec!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
WHERE PTHL1.bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009e3830 @ 0x009e3830]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from trantype where bt = '${rs_f4!bt}'   and tran_type = '${rs_f4!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_f4!bt & "' " & "  and tran_type = '" & rs_f4!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from transport where transportcode = ${IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select * from agentmst where agentcode = ${IIf(rs_f4, 0, rs_f4!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_f4, 0, rs_f4!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, LRH.LR_NO,LRH.LR_DATE,ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno FROM PTL, Item , LRH WHERE PTL.ItemCode = Item.ItemCode   AND PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}'   AND PTL.BT = LRH.BT   AND PTL.VCHNO = LRH.VCHNO   AND PTL.TRAN_TYPE = LRH.TRAN_TYPE   AND PTL.LINE_NO = LRH.LINE_NO ORDER BY format(val(LRH.LR_NO),'0000000'),PTL.LINE_NO;
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, LRH.LR_NO,LRH.LR_DATE,ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno " & "FROM PTL, Item , LRH " & "WHERE PTL.ItemCode = Item.ItemCode " & "  AND PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "' " & "  AND PTL.BT = LRH.BT " & "  AND PTL.VCHNO = LRH.VCHNO " & "  AND PTL.TRAN_TYPE = LRH.TRAN_TYPE " & "  AND PTL.LINE_NO = LRH.LINE_NO " & "ORDER BY format(val(LRH.LR_NO),'0000000'),PTL.LINE_NO"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL1.id_no = '${pArg1}'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL1.id_no = '" & pArg1 & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select a.name from AccMst a where a.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day from addr b where b.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no from addr b where b.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no " & "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '${rs_100!report_name}'   and PTLL.tran_type = '${rs_f4!tran_type}'   and PTLL.vchno = '${rs_f4!VchNo}'   and PTLL.AddOns=AddOns.ADDONS   and ptll.line_no = ${vVar_2c0} GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & rs_100!report_name & "' " & "  and PTLL.tran_type = '" & rs_f4!tran_type & "' " & "  and PTLL.vchno = '" & rs_f4!VchNo & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "  and ptll.line_no = " & vVar_2c0 & " " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
WHERE PTL.BT= ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009ec210 @ 0x009ec210]
order by bt,vchno;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from company;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from INF WHERE INF.ID_NO='${pArg1}'   AND INF.BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from INF " & "WHERE INF.ID_NO='" & pArg1 & "' " & "  AND INF.BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from trantype where bt = '${rs_f4!bt}'   and tran_type = '${rs_f4!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_f4!bt & "' " & "  and tran_type = '" & rs_f4!tran_type & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from PTH WHERE ID_NO='${pArg1}'   AND BT = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from PTH " & "WHERE ID_NO='" & pArg1 & "' " & "  AND BT = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from transport where transportcode = ${IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode)};
-- VB6 Expression: "select * from transport " & "where transportcode = " & IIf(rs_f4!TransportCode, 0, rs_f4!TransportCode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from agentmst where agentcode = ${IIf(rs_f4, 0, rs_f4!agentcode)};
-- VB6 Expression: "select * from agentmst " & "where agentcode = " & IIf(rs_f4, 0, rs_f4!agentcode)

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno,ptl.cut FROM PTL, Item  WHERE PTL.ItemCode = Item.ItemCode   AND PTL.BT= '" & IIf(0, "PU", "SL") & "'   AND PTL.ID_NO='${pArg1}' ORDER BY PTL.LINE_NO;
-- VB6 Expression: "SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value, PTL.naration,PTL.UNIT, item.hsn_code, ptl.line_no,ptl.bt,ptl.tran_type,ptl.vchno,ptl.cut " & "FROM PTL, Item  " & "WHERE PTL.ItemCode = Item.ItemCode " & "  AND PTL.BT= '" & IIf(0, "PU", "SL") & "' " & "  AND PTL.ID_NO='" & pArg1 & "' " & "ORDER BY PTL.LINE_NO"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.id_no = '${pArg1}'   and PTHL.AddOns=AddOns.ADDONS GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.id_no = '" & pArg1 & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY line,AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "'   and PTLL.id_no = '${pArg1}'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTLL.id_no = '" & pArg1 & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select a.name from AccMst a where a.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select a.name " & "from AccMst a " & "where a.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day from addr b where b.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,cr_day " & "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no from addr b where b.acc_code='${rs_f4!acc_code}';
-- VB6 Expression: "select address_1,address_2,address_3,city,state,sst_no,cst_no,exc_range,exc_division,ecc_no,b.exc_coll,tin_no,phone_1,mobile_no " & "from addr b " & "where b.acc_code='" & rs_f4!acc_code & "'"

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
gSql;
-- VB6 Expression: gSql

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '${rs_100!report_name}'   and PTLL.tran_type = '${Trim(rs_f0!City)} ${rs_f0!State}'   and PTLL.vchno = '${0!VchNo}'   and PTLL.AddOns=AddOns.ADDONS   and ptll.line_no = ${vVar_338} GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & rs_100!report_name & "' " & "  and PTLL.tran_type = '" & Trim(rs_f0!City) & " " & rs_f0!State & "' " & "  and PTLL.vchno = '" & 0!VchNo & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "  and ptll.line_no = " & vVar_338 & " " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
WHERE PTL.BT= ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
WHERE PTHL1.bt = ';

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
select * from infremcrosstab;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
where infremuid =;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
Select * from infrem;

-- [Source: Modules/Modulereg_dos.bas :: Proc_009f7980 @ 0x009f7980]
order by bt,vchno;

-- [Source: UserControls/AccLT.ctl :: Proc_012a0570 @ 0x012a0570]
Delete from Ldr1;

-- [Source: UserControls/AccLT.ctl :: Proc_012a0570 @ 0x012a0570]
Insert into Ldr1(Acc_code) values('${vVar_34.Value}');
-- VB6 Expression: "Insert into Ldr1(Acc_code) values('" & vVar_34.Value & "')"

-- [Source: UserControls/AccLT.ctl :: Proc_012a0970 @ 0x012a0970]
Delete from Ldr1;

-- [Source: UserControls/AccLT.ctl :: Proc_012a0970 @ 0x012a0970]
Delete from TmpSelectionAcc;

-- [Source: UserControls/AccLT.ctl :: Proc_012a0970 @ 0x012a0970]
Insert into Ldr1(Acc_code) values('${vVar_34.Value}');
-- VB6 Expression: "Insert into Ldr1(Acc_code) values('" & vVar_34.Value & "')"

-- [Source: UserControls/AccLT.ctl :: Proc_012a0970 @ 0x012a0970]
Insert into TmpSelectionAcc(Acc_code) values('${vVar_34.Value}');
-- VB6 Expression: "Insert into TmpSelectionAcc(Acc_code) values('" & vVar_34.Value & "')"

-- [Source: UserControls/AccLT.ctl :: AddSrNo @ 0x012a2ae0]
select Acc_Code,Name from AccMst;

-- [Source: UserControls/AccLT.ctl :: AddSrNo @ 0x012a2ae0]
Insert into Ldr1(Acc_Code) values('${ctl_3ac!acc_code}');
-- VB6 Expression: "Insert into Ldr1(Acc_Code) values('" & ctl_3ac!acc_code & "')"
