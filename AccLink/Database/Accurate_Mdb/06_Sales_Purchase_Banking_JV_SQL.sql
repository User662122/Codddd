-- =============================================================================
-- Sales, Purchase, Sauda/Orders, Banking, Cash, Receipt/Payment & Journal Voucher SQL Queries
-- Accounting & Commercial Transaction SQL logic
-- Total Reconstructed SQL Logic Entries: 1493
-- =============================================================================

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083a0e0 @ 0x0083a0e0]
Select * from inf where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083ab20 @ 0x0083ab20]
delete * from TmpSelectionVchNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083ab20 @ 0x0083ab20]
Select Tran_type from TranType WHERE BT = 'DN' and Name = '${ctl_318.Value}';
-- VB6 Expression: "Select Tran_type from TranType WHERE BT = '" & "DN" & "' and Name = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083ab20 @ 0x0083ab20]
Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( 'DN', '${ctl_310.Value}','${rs_40!tran_type}');
-- VB6 Expression: "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "DN" & "', '" & ctl_310.Value & "','" & rs_40!tran_type & "')"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083ab20 @ 0x0083ab20]
Select * from pth where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083c400 @ 0x0083c400]
select * from control where series = 'BILL';
-- VB6 Expression: "select * from control " & "where series = 'BILL' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083c400 @ 0x0083c400]
Select * from inf where bt = '" & IIf(0, "CN", "DN") & "' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
Select * from pth where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name " & "from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
select * from accmst where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
select * from addr where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
Select * from infrem where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}'   and vchno = '${rs_20!VchNo}' order by bt,vchno;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
[Recordset.Find] "vchno = 'CN';
-- VB6 Expression: [Recordset.Find] "vchno = '" & "CN" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_0083cdf0 @ 0x0083cdf0]
[Recordset.Find] "vchno = '${rs_20!VchNo}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
delete from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
select * from billprn order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprn " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
select * from billprnH order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprnH " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
Select * from pth where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
Select a.*,b.name from pthl1 a, addons1 b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Process_Pro @ 0x00841c30]
select * from infrem where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${pArg1}'   and vchno = 'Select a.*,b.name from pthl1 a, addons1 b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' " & "order by remCode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_00848d40 @ 0x00848d40]
Select * from trantype where bt = '" & IIf(0, "DN", "CN") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "DN", "CN") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
delete from TEMPCHALLAN1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
delete from TEMPCHALLAN2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
select * from TEMPCHALLAN1 order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
select * from TEMPCHALLAN2 order by bt,id_no;
-- VB6 Expression: "select * from TEMPCHALLAN2 " & "order by bt,id_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
Select * from pth where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "CN", "DN") & "'   and a.tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
Select * from takadet where bt = '" & IIf(0, "CN", "DN") & "'   and tran_type = '${ctl_318.Value}'   and vchno='${rs_24!VchNo} order by bt,vchno;
-- VB6 Expression: "Select * from takadet " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm :: Proc_008491a0 @ 0x008491a0]
select * from tempchallan2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_00925b30 @ 0x00925b30]
select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD from billhist where acc_code = '${ctl_330.Value}'   and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and bt = '" & IIf("SL", "SL", "PU") & "'   and tran_amt - adj_amt > 0 order by vchdate,vchno;
-- VB6 Expression: "select vchdate,vchno,RefNo,RefDate,tran_amt,adj_amt,(tran_amt-adj_amt),tran_type as OUTSTD " & "from billhist " & "where acc_code = '" & ctl_330.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf("SL", "SL", "PU") & "' " & "  and tran_amt - adj_amt > 0 " & "order by vchdate,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_00927990 @ 0x00927990]
select * from trantype where bt = '" & IIf("SL", "SL", "PU") & "'   and tran_type = '';
-- VB6 Expression: "select * from trantype " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & "  and tran_type = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_00927990 @ 0x00927990]
[Recordset.Find] "name = '${ctl_330.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_330.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_009291c0 @ 0x009291c0]
select * from trantype where bt = '" & IIf("RE", "RE", "PA") & "'   and tran_type = '';
-- VB6 Expression: "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & "  and tran_type = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_009291c0 @ 0x009291c0]
[Recordset.Find] "name = '${ctl_330.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_330.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_0092ae70 @ 0x0092ae70]
Select * from accmst where (acc_type = '02' or acc_type  = '01'        or acc_type = '52' or acc_type  = '51') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type  = '01' " & "       or acc_type = '52' or acc_type  = '51') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPoi.frm :: Proc_0092b1e0 @ 0x0092b1e0]
select Our_vchno,Our_vchdate,Total_amt,adj_amt,Our_tran_type from payhist where vchno = ''   and bt2 = '" & IIf("SL", "SL", "PU") & "'   and tran_type = '' order by our_vchno;
-- VB6 Expression: "select Our_vchno,Our_vchdate,Total_amt,adj_amt,Our_tran_type " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & IIf("SL", "SL", "PU") & "' " & "  and tran_type = '" & "' " & "order by our_vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
select * from por2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
IIf("SL", "SL", "PU") & "';
-- VB6 Expression: IIf("SL", "SL", "PU") & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
delete from por1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
delete from por2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
UPDATE BillHist SET Print_flag = '0';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
select a.*;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00951f50 @ 0x00951f50]
where a.acc_code = c.acc_code;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00954020 @ 0x00954020]
select * from Control where prog_name = 'POR';
-- VB6 Expression: "select * from Control " & "where prog_name = 'POR'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00954020 @ 0x00954020]
select * from por1 order by acc_code;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00954020 @ 0x00954020]
Select * from accmst where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00954020 @ 0x00954020]
select * FROM TRANTYPE  where bt = '" & IIf("SL", "SL", "PU") & "' order by tran_type;
-- VB6 Expression: "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & "order by tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00956120 @ 0x00956120]
Select * from accmst where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00956120 @ 0x00956120]
Select * from accmst where (acc_type = '02' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00956120 @ 0x00956120]
select * FROM TRANTYPE  where bt = '" & IIf("SL", "SL", "PU") & "' order by tran_type;
-- VB6 Expression: "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & "order by tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00956ab0 @ 0x00956ab0]
select a.*,b.name from billHist a, accmst b, por1 c where a.acc_code = c.acc_code   and a.acc_code = b.acc_code   and a.tran_amt - a.adj_amt > 0 order by b.name,a.vchno;
-- VB6 Expression: "select a.*,b.name " & "from billHist a, accmst b, por1 c " & "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code " & "  and a.tran_amt - a.adj_amt > 0 " & "order by b.name,a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPor.frm :: Proc_00956ab0 @ 0x00956ab0]
select a.*,b.name from billHist a, accmst b, por1 c where a.acc_code = c.acc_code   and a.acc_code = b.acc_code;
-- VB6 Expression: "select a.*,b.name " & "from billHist a, accmst b, por1 c " & "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: CboSupplier_Validate @ 0x00b25c50]
[Recordset.Find] "name = '${CrystalReport_354.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_354.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: CboSupplier_Validate @ 0x00b25c50]
[Recordset.Find] "Agentcode = ${CStr(Val(vVar_40))};
-- VB6 Expression: [Recordset.Find] "Agentcode = " & CStr(Val(vVar_40))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
Select * from Sauda order by SaudaDocNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
Select * from AgentMst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
Select * from AccMst where (Acc_type = '02' or acc_type = '01' or Acc_type = '52' or acc_type = '51')   And Grp_flag = 'N' order by name;
-- VB6 Expression: "Select * from AccMst " & "where (Acc_type = '02' or acc_type = '01' or Acc_type = '52' or acc_type = '51') " & "  And Grp_flag = 'N' " & "order by name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
Select * from AccMst where (Acc_type = '02')   And Grp_flag = 'N' order by name;
-- VB6 Expression: "Select * from AccMst " & "where (Acc_type = '02') " & "  And Grp_flag = 'N' " & "order by name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
mSql;
-- VB6 Expression: mSql

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Form_Load @ 0x00b28d90]
Select * from Item;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Data_Assign @ 0x00b2ab50]
[Recordset.Find] "AgentCode = '';
-- VB6 Expression: [Recordset.Find] "AgentCode = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Data_Assign @ 0x00b2ab50]
[Recordset.Find] "Acc_Code = '';
-- VB6 Expression: [Recordset.Find] "Acc_Code = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Data_Assign @ 0x00b2ab50]
[Recordset.Find] "ItemCode = '';
-- VB6 Expression: [Recordset.Find] "ItemCode = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Add_Pro @ 0x00b2cf40]
[Recordset.Find] "Prog_Name = 'SaudaDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "SaudaDocNo" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Proc_00b2e900 @ 0x00b2e900]
select * from Sauda where SaudaNo = '${cbo_SaudaDocNo.Text}';
-- VB6 Expression: "select * from Sauda where SaudaNo = '" & cbo_SaudaDocNo.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm :: Proc_00b2e900 @ 0x00b2e900]
Select * from Sauda where SaudaNo = '${Trim(cbo_SaudaNo)}'   and SaudaDocNo <> ${mRsAux!SaudaDocNo};
-- VB6 Expression: "Select * from Sauda " & "where SaudaNo = '" & Trim(cbo_SaudaNo) & "' " & "  and SaudaDocNo <> " & mRsAux!SaudaDocNo

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleDet.frm :: Proc_00b79050 @ 0x00b79050]
Select * from ColorMst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleDet.frm :: Proc_00b79050 @ 0x00b79050]
SELECT DesignTaka.DesignDocNo, DesignTaka.Type, DesignTaka.SrNo, DesignTaka.ColorNo, ColorMst.Color_Desc, DesignTaka.RecMeter, DesignTaka.SaleMeter, DesignDet.DesignNo FROM ((DesignMst INNER JOIN DesignDet ON DesignMst.DesignDocNo = DesignDet.DesignDocNo) INNER JOIN DesignTaka ON DesignDet.DesignDocNo = DesignTaka.DesignDocNo) INNER JOIN ColorMst ON DesignTaka.ColorNo = ColorMst.ColorNo WHERE DesignDet.DesignNo = ${CStr(Val(CStr(0)))} ORDER BY DesignTaka.DesignDocNo,DesignTaka.SrNo;
-- VB6 Expression: "SELECT DesignTaka.DesignDocNo, DesignTaka.Type, DesignTaka.SrNo, DesignTaka.ColorNo, ColorMst.Color_Desc, DesignTaka.RecMeter, DesignTaka.SaleMeter, DesignDet.DesignNo " & "FROM ((DesignMst INNER JOIN DesignDet ON DesignMst.DesignDocNo = DesignDet.DesignDocNo) INNER JOIN DesignTaka ON DesignDet.DesignDocNo = DesignTaka.DesignDocNo) INNER JOIN ColorMst ON DesignTaka.ColorNo = ColorMst.ColorNo " & "WHERE DesignDet.DesignNo = " & CStr(Val(CStr(0))) & " " & "ORDER BY DesignTaka.DesignDocNo,DesignTaka.SrNo"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b894a0 @ 0x00b894a0]
[Recordset.Find] "acc_code = '${ctl_394!acc_code_sl}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_394!acc_code_sl & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from control where prog_name = 'LBRCHG_Y';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from addons where addons = ${CStr(rs_24!no_1)};
-- VB6 Expression: "select * from addons " & "where addons = " & CStr(rs_24!no_1)

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from PTH where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from PTL where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from inf where bt = 'SL'   and id_no < '9000000000' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'SL' " & "  and id_no < '9000000000' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from eff where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from ItemTrn where bt = 'SL'   and tran_type = '01' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = 'SL' " & "  and tran_type = '01' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from SalMst order by saldocdate,serialno,saldocno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from SalDet order by SalDocNo,SrNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from ColorMst order by ColorNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from Item order by Name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8ab10 @ 0x00b8ab10]
select * from AccMst where (Acc_type = '01' or Acc_type = '51') order by Name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
Select * from SalDet where SalDocNo = ${CStr(Val(cbo_saldocno.Text))};
-- VB6 Expression: "Select * from SalDet where SalDocNo = " & CStr(Val(cbo_saldocno.Text)) & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - ${CStr(Val(rs_74!GrsWgt))}, Sal_TareWgt = Sal_TareWgt - ${CStr(Val(rs_74!TareWgt))}, Sal_NetWgt = Sal_NetWgt - ${CStr(Val(rs_74!NetWgt))} ,Sal_Pcs = Sal_Pcs - ${CStr(Val(rs_74!qty))} where RecDocNo = ${CrystalReport1.Value} and  SrNo = ${CrystalReport1.Value};
-- VB6 Expression: "Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - " & CStr(Val(rs_74!GrsWgt)) & ", Sal_TareWgt = Sal_TareWgt - " & CStr(Val(rs_74!TareWgt)) & ", Sal_NetWgt = Sal_NetWgt - " & CStr(Val(rs_74!NetWgt)) & " ,Sal_Pcs = Sal_Pcs - " & CStr(Val(rs_74!qty)) & " " & "where RecDocNo = " & CrystalReport1.Value & " and  SrNo = " & CrystalReport1.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
Update RecDet Set Sal_GrsWgt =Sal_GrsWgt +  ${CrystalReport1.Value}, Sal_TareWgt =Sal_TareWgt +  ${CrystalReport1.Value}, Sal_NetWgt = Sal_NetWgt + ${CrystalReport1.Value} ,Sal_Pcs = Sal_Pcs + ${CrystalReport1.Value},RecDocNo= ${CrystalReport1.Value} where RecDocNo = ${CrystalReport1.Value}  and SrNo = ${CrystalReport1.Value};
-- VB6 Expression: "Update RecDet Set Sal_GrsWgt =Sal_GrsWgt +  " & CrystalReport1.Value & ", Sal_TareWgt =Sal_TareWgt +  " & CrystalReport1.Value & ", Sal_NetWgt = Sal_NetWgt + " & CrystalReport1.Value & " ,Sal_Pcs = Sal_Pcs + " & CrystalReport1.Value & ",RecDocNo= " & CrystalReport1.Value & " where RecDocNo = " & CrystalReport1.Value & "  and SrNo = " & CrystalReport1.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
[Recordset.Find] "ItemCode = ${ctl_394.Value};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & ctl_394.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
Delete * from SalDet where SalDocNo = ${cbo_saldocno.Text};
-- VB6 Expression: "Delete * from SalDet " & "where SalDocNo = " & cbo_saldocno.Text & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
[Recordset.Find] "prog_Name = 'SL';
-- VB6 Expression: [Recordset.Find] "prog_Name = 'SL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
select * from pthl where bt = 'SL'   and id_no = '" & Format((mField_74!no_1 + 1), "0000000000") & "';
-- VB6 Expression: "select * from pthl " & "where bt = 'SL' " & "  and id_no = '" & Format((mField_74!no_1 + 1), "0000000000") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
select * from billhist where bt = 'SL'   and tran_type = '01'   and vchno = '${cbo_saldocno.Text}';
-- VB6 Expression: "select * from billhist " & "where bt = 'SL' " & "  and tran_type = '01' " & "  and vchno = '" & cbo_saldocno.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
[Recordset.Find] "itemcode = ${ctl_394.Value};
-- VB6 Expression: [Recordset.Find] "itemcode = " & ctl_394.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b8c8d0 @ 0x00b8c8d0]
select * from SalDet order by SalDocNo,SrNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b99c60 @ 0x00b99c60]
[Recordset.Find] "Prog_Name = 'SalDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "SalDocNo" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9a3b0 @ 0x00b9a3b0]
Select * from SalDet where SalDocNo = ${CStr(Val(cbo_saldocno.Text))};
-- VB6 Expression: "Select * from SalDet where SalDocNo = " & CStr(Val(cbo_saldocno.Text)) & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9a3b0 @ 0x00b9a3b0]
Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - ${CStr(Val(rs_70!GrsWgt))}, Sal_TareWgt = Sal_TareWgt - ${CStr(Val(rs_70!TareWgt))}, Sal_NetWgt = Sal_NetWgt - ${CStr(Val(rs_70!NetWgt))} ,Sal_Pcs = Sal_Pcs - ${CStr(Val(rs_70!qty))} where RecDocNo = ${CrystalReport1.Value} and  SrNo = ${CrystalReport1.Value};
-- VB6 Expression: "Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - " & CStr(Val(rs_70!GrsWgt)) & ", Sal_TareWgt = Sal_TareWgt - " & CStr(Val(rs_70!TareWgt)) & ", Sal_NetWgt = Sal_NetWgt - " & CStr(Val(rs_70!NetWgt)) & " ,Sal_Pcs = Sal_Pcs - " & CStr(Val(rs_70!qty)) & " " & "where RecDocNo = " & CrystalReport1.Value & " and  SrNo = " & CrystalReport1.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9a3b0 @ 0x00b9a3b0]
Delete * from SalDet where SalDocNo = ${cbo_saldocno.Text};
-- VB6 Expression: "Delete * from SalDet " & "where SalDocNo = " & cbo_saldocno.Text & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9b9c0 @ 0x00b9b9c0]
select * from SalMst where SalDocNo = ${cbo_saldocno.Text};
-- VB6 Expression: "select * from SalMst where SalDocNo = " & cbo_saldocno.Text

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9b9c0 @ 0x00b9b9c0]
[Recordset.Find] "Prog_Name = 'SalDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "SalDocNo" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9f5d0 @ 0x00b9f5d0]
select * from inf where bt = 'SL'   and tran_type = '01'   and vchno = '" & Trim(Format(0, "#########0")) & "';
-- VB6 Expression: "select * from inf " & "where bt = 'SL' " & "  and tran_type = '01' " & "  and vchno = '" & Trim(Format(0, "#########0")) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9f5d0 @ 0x00b9f5d0]
select * from eff where bt = ''   and id_no = 'select * from inf where bt = 'SL'   and tran_type = '01'   and vchno = '" & Trim(Format(0, "#########0")) & "';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from inf " & "where bt = 'SL' " & "  and tran_type = '01' " & "  and vchno = '" & Trim(Format(0, "#########0")) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9f5d0 @ 0x00b9f5d0]
select * from ItemTrn where bt = ''   and doc_no = '" & ((0 + ("acc_code = '" - 0)) - "select * from eff where bt = ''   and id_no = '") & "'   and tran_type = '${vVar_e4}' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & "' " & "  and doc_no = '" & ((0 + ("acc_code = '" - 0)) - "select * from eff " & "where bt = '" & "' " & "  and id_no = '") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9f5d0 @ 0x00b9f5d0]
delete * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm :: Proc_00b9f5d0 @ 0x00b9f5d0]
delete * from pthl;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
select * from company;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
select * from INF WHERE INF.ID_NO='${pArg1}' AND INF.BT='SL';
-- VB6 Expression: "select * from INF WHERE INF.ID_NO='" & pArg1 & "' AND INF.BT='SL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value  FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode  WHERE PTL.BT='SL' AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: " SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & " FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & " WHERE PTL.BT='SL' AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount  FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns  WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS] AND PTHL.BT='SL' and  PTHL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & " FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & " WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS]" & " AND PTHL.BT='SL' and  PTHL.ID_NO='" & pArg1 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
select name,address_1,address_2,address_3,city from AccMst a,addr b  where a.acc_code=b.acc_code and a.acc_code='${rs_48!acc_code}';
-- VB6 Expression: "select name,address_1,address_2,address_3,city from AccMst a,addr b " & " where a.acc_code=b.acc_code and a.acc_code='" & rs_48!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintBill @ 0x00c9b810]
select name from AgentMst  where AgentCode=${rs_48!AgentCode};
-- VB6 Expression: "select name from AgentMst " & " where AgentCode=" & rs_48!AgentCode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
select * from company;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
select * from INF WHERE INF.ID_NO='${pArg1}' AND INF.BT='SL';
-- VB6 Expression: "select * from INF WHERE INF.ID_NO='" & pArg1 & "' AND INF.BT='SL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value  FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode  WHERE PTL.BT='SL' AND PTL.ID_NO='${pArg1}';
-- VB6 Expression: " SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & " FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & " WHERE PTL.BT='SL' AND PTL.ID_NO='" & pArg1 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount  FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns  WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS] AND PTHL.BT='SL' and  PTHL.ID_NO='${pArg1}';
-- VB6 Expression: "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & " FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & " WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS]" & " AND PTHL.BT='SL' and  PTHL.ID_NO='" & pArg1 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
select * from takadet where id_no='${pArg1}';
-- VB6 Expression: "select * from takadet where id_no='" & pArg1 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
select name,address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no from AccMst a,addr b  where a.acc_code=b.acc_code and a.acc_code='${rs_54!acc_code}';
-- VB6 Expression: "select name,address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no from AccMst a,addr b " & " where a.acc_code=b.acc_code and a.acc_code='" & rs_54!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: PrintChallan @ 0x00ca26d0]
select name from AgentMst  where AgentCode=${rs_54!AgentCode};
-- VB6 Expression: "select name from AgentMst " & " where AgentCode=" & rs_54!AgentCode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm :: ResetForm @ 0x00ca9080]
select * from inf where bt='SL';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f27e30 @ 0x00f27e30]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.SuppCode = '${CrystalReport_4f4.Value}' And Sauda.Fin ='N';
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & CrystalReport_4f4.Value & "' And Sauda.Fin ='N'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f27e30 @ 0x00f27e30]
SELECT a.SaudaDocNo, a.SaudaNo, a.SaudaDocDate, b.Name, c.Name, d.Name as ACNAME, a.Rate, a.NoOfLot, a.PurLot from sauda a, item b, agentMst c, accmst d where a.agentcode = c.agentcode   and a.itemcode = b.itemcode   and a.Suppcode = d.acc_code   and d.acc_type in ('02','52')   and d.grp_code = '${mField_4c!grp_code}' order by format(saudadocdate,'yyyymmdd');
-- VB6 Expression: "SELECT a.SaudaDocNo, a.SaudaNo, a.SaudaDocDate, b.Name, c.Name, d.Name as ACNAME, a.Rate, a.NoOfLot, a.PurLot " & "from sauda a, item b, agentMst c, accmst d " & "where a.agentcode = c.agentcode " & "  and a.itemcode = b.itemcode " & "  and a.Suppcode = d.acc_code " & "  and d.acc_type in ('02','52') " & "  and d.grp_code = '" & mField_4c!grp_code & "' " & "order by format(saudadocdate,'yyyymmdd')"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f27e30 @ 0x00f27e30]
SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode WHERE (((ReceiptMst.RecFin)='N'));
-- VB6 Expression: "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & "WHERE (((ReceiptMst.RecFin)='N'))"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f286b0 @ 0x00f286b0]
[Recordset.Find] "name = '${CrystalReport_4f4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4f4.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f2d9f0 @ 0x00f2d9f0]
[Recordset.Find] "name = '${CrystalReport_530.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_530.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f2dde0 @ 0x00f2dde0]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.SuppCode = '${CrystalReport_4f4.Value}' And Sauda.Fin ='N' And Sauda.AgentCode = ${CrystalReport_4f0.Value};
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & CrystalReport_4f4.Value & "' And Sauda.Fin ='N' And Sauda.AgentCode = " & CrystalReport_4f0.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f2ec20 @ 0x00f2ec20]
Please Select A/c Name From Selection List;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f2fa60 @ 0x00f2fa60]
select * from catmast where catno =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: cboTranType_Validate @ 0x00f31bd0]
[Recordset.Find] "name = '${CrystalReport_500.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_500.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: cboTranTypeFind_Validate @ 0x00f32f20]
[Recordset.Find] "name = '${CrystalReport_538.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_538.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: cboTranTypeFind_Validate @ 0x00f32f20]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${vVar_40}'   and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & vVar_40 & "' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: cboTranTypeFind_Validate @ 0x00f32f20]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${vVar_40}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: cboTranTypeFind_Validate @ 0x00f32f20]
mField_108;
-- VB6 Expression: mField_108

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f34c50 @ 0x00f34c50]
[Recordset.Find] "tran_type = '${ctl_534!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_534!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f34c50 @ 0x00f34c50]
[Recordset.Find] "vchno = '${ctl_534.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_534.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f357d0 @ 0x00f357d0]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '" & IIf(0, "SL", "PU") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport1.Value}'   and a.acc_code = '${CrystalReport_4d4.Value}'   and trim(vchno) = '${cbo_300.Text}'   and trim(refno) = '${cbo_308.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & CrystalReport_4d4.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f37f90 @ 0x00f37f90]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
mField_108;
-- VB6 Expression: mField_108

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and id_no < '9000000000' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no < '9000000000' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and id_no < '9000000000'   and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no < '9000000000' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from infrem where bt = '" & IIf(0, "PU", "SL") & "' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from eff where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accmst where (acc_type = '03' or acc_type = '04')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accmst where acc_type = '" & IIf(0, "01", "02") & "'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '" & IIf(0, "01", "02") & "' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from accmst where final_grp = '" & IIf(0, "A000000004", "A000000003") & "'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = '" & IIf(0, "A000000004", "A000000003") & "' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from item order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from agentmst order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from unitmst order by Unit;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from taxcode order by taxcode;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from AddOns order by disp_sr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from AddOns order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from AddOns1 order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from PTH where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from PTHL where bt = '" & IIf(0, "PU", "SL") & "' order by id_no,vchno;
-- VB6 Expression: "Select * from PTHL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from PTHL1 where bt = '" & IIf(0, "PU", "SL") & "' order by id_no,vchno;
-- VB6 Expression: "Select * from PTHL1 " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
Select * from PTL where bt = '" & IIf(0, "PU", "SL") & "' order by id_no,vchno;
-- VB6 Expression: "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
select * from trantype where tran_type = '98'   and bt = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & IIf(0, "PU", "SL") & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.Fin ='N';
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.Fin ='N'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
SELECT * FROM DesignMst;
-- VB6 Expression: "SELECT * " & "FROM DesignMst"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
SELECT * from Sauda;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
SELECT * from PurTakaDet;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Form_Load @ 0x00f3fd20]
SELECT * from DesignTaka;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f5e9e0 @ 0x00f5e9e0]
[Recordset.Find] "id_no = '${cbo_37c.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_37c.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f5f330 @ 0x00f5f330]
select *  from takadet where bt = '${CrystalReport_500.Value}'   and id_no = '${cbo_37c.Text}' order by line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & "  and id_no = '" & cbo_37c.Text & "' " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f5f330 @ 0x00f5f330]
select *  from takadet where bt = '${CrystalReport_500.Value}'   and id_no = '${cbo_37c.Text}'   and line_no = ${CStr(Val(txt_338.Text))} order by line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & CrystalReport_500.Value & "' " & "  and id_no = '" & cbo_37c.Text & "' " & "  and line_no = " & CStr(Val(txt_338.Text)) & " " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: txtValue_LostFocus @ 0x00f69750]
mField_108;
-- VB6 Expression: mField_108

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: txtValue_LostFocus @ 0x00f69750]
select * from pthl where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${cbo_4e8}'   and vchno = '${cbo_no_1.Text}' order by line;
-- VB6 Expression: "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & cbo_4e8 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: txtValue_LostFocus @ 0x00f69750]
[Recordset.Find] "addons = ${cbo_4e8};
-- VB6 Expression: [Recordset.Find] "addons = " & cbo_4e8

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: txtValue_LostFocus @ 0x00f69750]
Select * from DesignTaka where DesignDocNo =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f7c2b0 @ 0x00f7c2b0]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_35c.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_35c.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f7c2b0 @ 0x00f7c2b0]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_35c.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_35c.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f7e060 @ 0x00f7e060]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Add_Pro @ 0x00f7ec50]
[Recordset.Find] "Prog_name = 'PU';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PU'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Add_Pro @ 0x00f7ec50]
[Recordset.Find] "Prog_name = 'PTLSrNo';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PTLSrNo'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Edit_Pro @ 0x00f80960]
select * from billhist where bt = '${CrystalReport_500.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${vVar_54}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Edit_Pro @ 0x00f80960]
select * from payhist where bt2 = '${CrystalReport_500.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${vVar_54}' order by our_vchdate;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Edit_Pro @ 0x00f80960]
[Recordset.Find] "acc_code = '${mField_1e8}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_1e8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f82cc0 @ 0x00f82cc0]
select * from billhist where bt = '${CrystalReport_500.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f82cc0 @ 0x00f82cc0]
select * from payhist where bt2 = '${CrystalReport_500.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_500.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f82cc0 @ 0x00f82cc0]
;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f82cc0 @ 0x00f82cc0]
select * from trantypeser;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
${[Recordset.Find] 15 & CrystalReport_4f4.Value}';
-- VB6 Expression: [Recordset.Find] 15 & CrystalReport_4f4.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_5c.Text}'   and tran_type = '98' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '98' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_5c.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_5c.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
[Recordset.Find] "Prog_name = 'PU';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PU'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
[Recordset.Find] "Prog_name = 'PTLSrNo';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PTLSrNo'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f85170 @ 0x00f85170]
[Recordset.Find] "vchno = '${vVar_5c.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_5c.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
[Recordset.Find] "id_no = '${cbo_4fc.WindowTitle}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_4fc.WindowTitle & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
[Recordset.Find] "agentcode = ${mField_6c!agentcode};
-- VB6 Expression: [Recordset.Find] "agentcode = " & mField_6c!agentcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
select *  from takadet where bt = '${mField_6c!bt}'   and id_no = '${mField_6c!id_no}' order by line_no,line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & "  and id_no = '" & mField_6c!id_no & "' " & "order by line_no,line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
Select * from ExcPla where bt = '${mField_f0!mtrs}'   and vchno = '" & IIf("+" = mField_f0!mtrs, "Cash", "Credit") & "'   and tran_type = '98'   and tran_type2 = '${ctl_4dc!tran_type}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & mField_f0!mtrs & "' " & "  and vchno = '" & IIf("+" = mField_f0!mtrs, "Cash", "Credit") & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & ctl_4dc!tran_type & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
select a.*,b.name from pthl a, addons b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
select a.*,b.name from pthl1 a, addons1 b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f88f40 @ 0x00f88f40]
select a.*,b.name from ptl a, item b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.itemcode = b.itemcode;
-- VB6 Expression: "select a.*,b.name from ptl a, item b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
[Recordset.Find] "name = '${CrystalReport_4f4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4f4.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
${2 & CrystalReport_500.Value}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${vVar_98.Text}';
-- VB6 Expression: 2 & CrystalReport_500.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & vVar_98.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
[Recordset.Find] "itemcode = ${txt_51c.Value};
-- VB6 Expression: [Recordset.Find] "itemcode = " & txt_51c.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_8c.Text}'   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_8c.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
Select * from ExcPla where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '98'   and tran_type2 = '${mRsTemp!tran_type}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
Select * from sauda where SaudaDocNo = ${cbo_4ec.Value};
-- VB6 Expression: "Select * from sauda where SaudaDocNo = " & cbo_4ec.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
${2 & vVar_8c.Value}';
-- VB6 Expression: 2 & vVar_8c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
[Recordset.Find] "tran_type = '${mField_6c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_6c!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
select * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00f954b0 @ 0x00f954b0]
select * from saudatrn where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from eff where bt = '${vVar_68}'   and id_no = '${vVar_b8}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '" & vVar_b8 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "'   and vchno = '${vVar_f8}';
-- VB6 Expression: "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "' '   and tran_type = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "'   and vchno = '${vVar_f8}'' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
Select * from ExcPla where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = 'select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "' '   and tran_type = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "'   and vchno = '${vVar_f8}'' order by doc_no,tran_type'   and tran_type = '98'   and tran_type2 = 'select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "' '   and tran_type = 'delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "'   and vchno = '${vVar_f8}'' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'" & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from eff where bt = 'PU'   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from eff where bt = 'PU'   and id_no = '9${Right(0, 9)};
-- VB6 Expression: "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9)

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
delete * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from inf;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from saudatrn;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
select * from sauda;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fab460 @ 0x00fab460]
where SaudaDocNo =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb4660 @ 0x00fb4660]
[Recordset.Find] "name = '${CrystalReport_4f8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4f8.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
delete from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
select * from billprn order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprn " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
select * from billprnH order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprnH " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = ''   and vchno between '${cbo_no_1}' and '${cbo_no_1}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & "' " & "  and vchno between '" & cbo_no_1 & "' and '" & cbo_no_1 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = ''   and vchno between '${cbo_no_1}' and '${cbo_no_1}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & cbo_no_1 & "' and '" & cbo_no_1 & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = ''   and vchno between '${cbo_no_1}' and ''   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & cbo_no_1 & "' and '" & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fb49f0 @ 0x00fb49f0]
select * from infrem where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = ''   and vchno = '${cbo_no_1}' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & cbo_no_1 & "' " & "order by remCode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fbaaa0 @ 0x00fbaaa0]
select * from remmst where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseTWS.frm :: Proc_00fbaaa0 @ 0x00fbaaa0]
select * from remmstP where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_01145670 @ 0x01145670]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_348.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_011463f0 @ 0x011463f0]
delete * from TmpSelectionVchNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_011463f0 @ 0x011463f0]
ctl_348.Value;
-- VB6 Expression: ctl_348.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_011463f0 @ 0x011463f0]
Select * from TranType WHERE BT = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_011463f0 @ 0x011463f0]
Select * from pth;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_011463f0 @ 0x011463f0]
where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114a000 @ 0x0114a000]
select * from control where series = 'BILL';
-- VB6 Expression: "select * from control " & "where series = 'BILL' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114a000 @ 0x0114a000]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_348.Value}'   and vchno between '${ctl_340.Value}' and '${ctl_344.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
Select a.*,b.name,b.hsn_code from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = '${ctl_348.Value}'   and vchno between '${ctl_340.Value}' and '${ctl_344.Value}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = '${ctl_348.Value}'   and vchno between '${ctl_340.Value}' and '${ctl_344.Value}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
select * from accmst where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
select * from addr where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
Select * from infrem where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_348.Value}'   and vchno = '${rs_20!VchNo}' order by bt,vchno;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
[Recordset.Find] "vchno = 'PU';
-- VB6 Expression: [Recordset.Find] "vchno = '" & "PU" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0114ac40 @ 0x0114ac40]
[Recordset.Find] "vchno = '${rs_20!VchNo}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
delete from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
select * from billprn order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprn " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
select * from billprnH order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprnH " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select * from pth where bt = '${pArg4}'   and tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select * from pth a where a.bt = '${pArg4}'   and a.tran_type = '${pArg1}'   and a.vchno between '${pArg2}' and '${pArg3}'   and a.acc_code in (${pArg5})   and format(a.vchdate,'yyyymmdd') between '${pArg6}' and '${pArg7}' order by a.bt,a.vchno;
-- VB6 Expression: "Select * from pth a " & "where a.bt = '" & pArg4 & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and a.vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.acc_code in (" & pArg5 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & pArg6 & "' and '" & pArg7 & "' " & "order by a.bt,a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select a.*,b.name,b.hsn_code from ptl a, item b where bt = '${pArg4}'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name,b.hsn_code from ptl a, item b " & "where bt = '" & pArg4 & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select a.*,b.name from pthl a, addons b where bt = '${pArg4}'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & pArg4 & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select a.*,b.name from pthl1 a, addons1 b where bt = '${pArg4}'   and a.tran_type = '${pArg1}'   and vchno between '${pArg2}' and '${pArg3}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & pArg4 & "' " & "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( 'Please Enter To Date', '','${vVar_f8}');
-- VB6 Expression: "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "Please Enter To Date" & "', '" & "','" & vVar_f8 & "')"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
select * from infrem where bt = '${pArg4}'   and tran_type = '${pArg1}'   and vchno = '' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "' " & "order by remCode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select per, amount,name,exc_inc from ptll  left join Addons on ptll.Addons = Addons.Addons  where bt = '${pArg4}'   and tran_type = '${pArg1}'   and vchno = ''   and Line_no = Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( 'Please Enter To Date', '','  order by line;
-- VB6 Expression: "Select per, amount,name,exc_inc from ptll " & " left join Addons on ptll.Addons = Addons.Addons " & " where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "' " & "  and Line_no = " & "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "Please Enter To Date" & "', '" & "','" & "  order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
delete * from TmpSelectionVchNo;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_01159f90 @ 0x01159f90]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
delete from TEMPCHALLAN1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
delete from TEMPCHALLAN2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
select * from TEMPCHALLAN1 order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
select * from TEMPCHALLAN2 order by bt,id_no;
-- VB6 Expression: "select * from TEMPCHALLAN2 " & "order by bt,id_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_348.Value}'   and vchno between '${ctl_340.Value}' and '${ctl_344.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
Select a.*,b.name,b.hsn_code from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = '${ctl_348.Value}'   and vchno between '${ctl_340.Value}' and '${ctl_344.Value}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name,b.hsn_code from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
Select * from takadet where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_348.Value}'   and vchno='${rs_24!VchNo} order by bt,vchno;
-- VB6 Expression: "Select * from takadet " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115a4a0 @ 0x0115a4a0]
select * from tempchallan2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Proc_0115d7a0 @ 0x0115d7a0]
Select * from accmst where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04')   and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_011879a0 @ 0x011879a0]
select * from pth where agentcode = ${mRs!agentcode}   and bt = '" & IIf(8, "PU", "SL") & "'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "'   and comm_paid <> 'Y' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from pth " & "where agentcode = " & mRs!agentcode & " " & "  and bt = '" & IIf(8, "PU", "SL") & "' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "' " & "  and comm_paid <> 'Y' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_011879a0 @ 0x011879a0]
select * from billhist where bt = '${mRsAux!acc_code}'   and id_no = 'PU';
-- VB6 Expression: "select * from billhist " & "where bt = '" & mRsAux!acc_code & "' " & "  and id_no = '" & "PU" & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_011879a0 @ 0x011879a0]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '${mRsAux!acc_code}'   and PTHL.id_no = 'PU'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & mRsAux!acc_code & "' " & "  and PTHL.id_no = '" & "PU" & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_011879a0 @ 0x011879a0]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '${mRsAux!acc_code}'   and PTHL1.id_no = 'PU'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & mRsAux!acc_code & "' " & "  and PTHL1.id_no = '" & "PU" & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_011879a0 @ 0x011879a0]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '${mRsAux!acc_code}'   and PTLL.id_no = 'PU'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & mRsAux!acc_code & "' " & "  and PTLL.id_no = '" & "PU" & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_0118e920 @ 0x0118e920]
SELECT bt, vchno, tran_type, sum(tran_qty) AS tran_qty From ptl GROUP BY bt, vchno, tran_type;
-- VB6 Expression: "SELECT bt, vchno, tran_type, sum(tran_qty) AS tran_qty " & "From ptl " & "GROUP BY bt, vchno, tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_0118e920 @ 0x0118e920]
select Acc_code,name from accmst order by name;
-- VB6 Expression: "select Acc_code,name from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_0118e920 @ 0x0118e920]
select * from agentmst order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACE.frm :: Proc_01191500 @ 0x01191500]
[Recordset.Filter] "bt = '${txt_comm_paid_date_354.Value}' and id_no = '${txt_comm_paid_date_354.Value}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & txt_comm_paid_date_354.Value & "' and id_no = '" & txt_comm_paid_date_354.Value & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f1eb0 @ 0x011f1eb0]
select * from  AgentMst Order By Name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
delete from ldr2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select * from ldr2;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select acc_code,name from accmst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where a.comm_paid = 'Y'   and (a.bt = 'SL' or a.bt = 'PU')   and format(a.comm_paid_date,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "'   and a.agentcode = b.itemcode   and a.agentcode = c.agentcode order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where a.comm_paid = 'Y' " & "  and (a.bt = 'SL' or a.bt = 'PU') " & "  and format(a.comm_paid_date,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where (a.comm_paid <> 'Y' or a.comm_paid is null)   and (a.bt = 'SL' or a.bt = 'PU')   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "'   and a.agentcode = b.itemcode   and a.agentcode = c.agentcode order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where (a.comm_paid <> 'Y' or a.comm_paid is null) " & "  and (a.bt = 'SL' or a.bt = 'PU') " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "'   and (a.bt = 'SL' or a.bt = 'PU')   and a.agentcode = b.itemcode   and a.agentcode = c.agentcode order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'SL' or a.bt = 'PU') " & "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select * from billhist where bt = '-'   and id_no = 'select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "';
-- VB6 Expression: "select * from billhist " & "where bt = '" & "-" & "' " & "  and id_no = '" & "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount From PTHL, AddOns WHERE PTHL.bt = '-'   and PTHL.id_no = 'select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "'   and PTHL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & "From PTHL, AddOns " & "WHERE PTHL.bt = '" & "-" & "' " & "  and PTHL.id_no = '" & "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount From PTHL1, AddOns1 WHERE PTHL1.bt = '-'   and PTHL1.id_no = 'select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "'   and PTHL1.AddOns=AddOns1.ADDONS GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per;
-- VB6 Expression: "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & "-" & "' " & "  and PTHL1.id_no = '" & "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount From PTLL, AddOns WHERE PTLL.bt = '-'   and PTLL.id_no = 'select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "'   and PTLL.AddOns=AddOns.ADDONS GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per;
-- VB6 Expression: "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & "From PTLL, AddOns " & "WHERE PTLL.bt = '" & "-" & "' " & "  and PTLL.id_no = '" & "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select a.*,c.name,c.comm_per from pth a, ldr2 b, agentmst c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "'   and (a.bt = 'DN' or a.bt = 'CN')   and a.agentcode = b.itemcode   and a.agentcode = c.agentcode   and a.agentcode = ${ctl_308.Text} order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'DN' or a.bt = 'CN') " & "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "  and a.agentcode = " & ctl_308.Text & " " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmACP.frm :: Proc_011f28a0 @ 0x011f28a0]
select a.* from eff a, accmst b where a.acc_code = b.acc_code   and b.name = '${ctl_308.Text}'   and a.bt = 'JV'   And a.dbcr = 'D'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.* from eff a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.name = '" & ctl_308.Text & "' " & "  and a.bt = 'JV' " & "  And a.dbcr = 'D' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmADS.frm :: Proc_011fae50 @ 0x011fae50]
select * from  Acc_Type Order By Name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0120ee40 @ 0x0120ee40]
select * from addr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0120f120 @ 0x0120f120]
select * from addr where acc_code = '${mField_4c!acc_code}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & mField_4c!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0120f450 @ 0x0120f450]
[Recordset.Find] "name = '${CrystalReport_36c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_36c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0120f450 @ 0x0120f450]
${[Recordset.Find] 15 & CrystalReport_36c.Value}';
-- VB6 Expression: [Recordset.Find] 15 & CrystalReport_36c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: cboTranType_Validate @ 0x01211000]
[Recordset.Find] "name = '${CrystalReport_368.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_368.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01211f30 @ 0x01211f30]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '" & IIf(0, "SL", "PU") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport1.Value}'   and a.acc_code = '${CrystalReport_360.Value}'   and trim(vchno) = '${cbo_314.Text}'   and trim(refno) = '${cbo_31c.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & CrystalReport_360.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & "  and trim(refno) = '" & cbo_31c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01213620 @ 0x01213620]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01213620 @ 0x01213620]
select * from INF where bt = '${vVar_58}'   and tran_type = '${vVar_3c}'   and vchno = '${vVar_24}';
-- VB6 Expression: "select * from INF " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01213620 @ 0x01213620]
select * from PTH where bt = '${vVar_58}'   and tran_type = '${vVar_3c}'   and vchno = '';
-- VB6 Expression: "select * from PTH " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01213620 @ 0x01213620]
select * from PTL where bt = '${vVar_58}'   and tran_type = '${vVar_3c}'   and vchno = '';
-- VB6 Expression: "select * from PTL " & "where bt = '" & vVar_58 & "' " & "  and tran_type = '" & vVar_3c & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
mField_b4;
-- VB6 Expression: mField_b4

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'PUITVAL';
-- VB6 Expression: [Recordset.Find] "prog_name = 'PUITVAL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'AD-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'AD-AC-IN'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'CALC-RATE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'CALC-RATE'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'LINE-ADDON';
-- VB6 Expression: [Recordset.Find] "prog_name = 'LINE-ADDON'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst where (acc_type = '03' or acc_type = '04')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst where acc_type <= '04'   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type <= '04' " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst where acc_type = '" & IIf(0, "01", "02") & "'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '" & IIf(0, "01", "02") & "' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
select * from item where itemCode = 0;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
select * from item;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
select * from unitmst order by Unit;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Form_Load @ 0x01217360]
select * from taxcode order by taxcode;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Edit_Pro @ 0x0121df90]
select * from billhist where bt = '${CrystalReport_368.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${vVar_54}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Edit_Pro @ 0x0121df90]
select * from payhist where bt2 = '${CrystalReport_368.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${vVar_54}' order by our_vchdate;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Edit_Pro @ 0x0121df90]
[Recordset.Find] "acc_code = '${mField_1d0}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_1d0 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0121fef0 @ 0x0121fef0]
select * from billhist where bt = '${CrystalReport_368.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0121fef0 @ 0x0121fef0]
select * from payhist where bt2 = '${CrystalReport_368.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_368.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0121fef0 @ 0x0121fef0]
;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0121fef0 @ 0x0121fef0]
select * from trantypeser;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01221ee0 @ 0x01221ee0]
[Recordset.Find] "name = '${CrystalReport_36c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_36c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01221ee0 @ 0x01221ee0]
Select * from EFF where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from EFF " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01221ee0 @ 0x01221ee0]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01224890 @ 0x01224890]
select a.*,b.name from ptl a, item b where a.bt = ''   and a.id_no = '${vVar_b0}'   and a.itemcode = b.itemcode order by line_no;
-- VB6 Expression: "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & "  and a.id_no = '" & vVar_b0 & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
[Recordset.Find] "Name = '${ctl_374.Value}';
-- VB6 Expression: [Recordset.Find] "Name = '" & ctl_374.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
Insert into PTH       (BT,ID_NO,       VChNO,VCHDATE,       REFNO,REFDATE,       acc_code,       goodAmt,       NetAmt,       taxcode,       TRAN_TYPE,       agentcode ,       PayMode ,       tran_qty ,       tran_nos,        cr_day ) VALUES('${CrystalReport_368.Value}','${cbo_32c.Text}','${cbo_no_1.Text}','" & Format(ctl_300.Text, "dd-mmm-yyyy") & "','" & IIf(", cbo_308, ") & "'," & IIf(8, "'" & Format(ctl_2fc.Text, "dd-mmm-yyyy") & "'", "'" & Format(ctl_300.Text, "dd-mmm-yyyy") & "'") & "''${CrystalReport_36c.Value}',${Val(cbo_338.Text)}'${Val(cbo_338.Text)}''','${mRsTemp!tran_type}',${mRsTemp!tran_type}''" & IIf(0, "+", "-") & "',${Val(cbo_33c.Text)}'${Val(cbo_340.Text)}'      );
-- VB6 Expression: "Insert into PTH " & "      (BT,ID_NO," & "       VChNO,VCHDATE," & "       REFNO,REFDATE," & "       acc_code," & "       goodAmt," & "       NetAmt," & "       taxcode," & "       TRAN_TYPE," & "       agentcode ," & "       PayMode ," & "       tran_qty ," & "       tran_nos, " & "       cr_day ) " & "VALUES('" & CrystalReport_368.Value & "'," & "'" & cbo_32c.Text & "'," & "'" & cbo_no_1.Text & "'," & "'" & Format(ctl_300.Text, "dd-mmm-yyyy") & "'," & "'" & IIf("", cbo_308, "") & "'," & IIf(8, "'" & Format(ctl_2fc.Text, "dd-mmm-yyyy") & "'", "'" & Format(ctl_300.Text, "dd-mmm-yyyy") & "'") & "'" & "'" & CrystalReport_36c.Value & "'," & Val(cbo_338.Text) & "'" & Val(cbo_338.Text) & "'" & "'" & "'," & "'" & mRsTemp!tran_type & "'," & mRsTemp!tran_type & "'" & "'" & IIf(0, "+", "-") & "'," & Val(cbo_33c.Text) & "'" & Val(cbo_340.Text) & "'" & "      )"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
select * from billhist where bt = '${CrystalReport_368.Value}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${cbo_no_1.Text}';
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_368.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
[Recordset.Find] "itemcode = 0;
-- VB6 Expression: [Recordset.Find] "itemcode = 0"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
select * from PTL where bt = '${CrystalReport_368.Value}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${cbo_no_1.Text}';
-- VB6 Expression: "select * from PTL " & "where bt = '" & CrystalReport_368.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & cbo_no_1.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01227740 @ 0x01227740]
select * from ITEMTRN where itemcode = ${mField_7c!itemcode};
-- VB6 Expression: "select * from ITEMTRN " & "where itemcode = " & mField_7c!itemcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01231040 @ 0x01231040]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and refno = '${cbo_308.Text}'   and acc_code = '${mField_4c!acc_code}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and refno = '" & cbo_308.Text & "' " & "  and acc_code = '" & mField_4c!acc_code & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01231b00 @ 0x01231b00]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_300.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_300.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01231b00 @ 0x01231b00]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_300.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_300.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_01233960 @ 0x01233960]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
select * from eff where bt = '${vVar_64}'   and id_no = '${vVar_b4}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '" & vVar_b4 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete from takadet where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}';
-- VB6 Expression: "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}';
-- VB6 Expression: "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "' '   and tran_type = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}'';
-- VB6 Expression: "delete from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "' '   and tran_type = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}'' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
Select * from ExcPla where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = 'select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "' '   and tran_type = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}'' order by doc_no,tran_type'   and tran_type = '98'   and tran_type2 = 'select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "' '   and tran_type = 'delete from ptll where bt = ''   and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff where bt = '${vVar_64}'   and id_no = '") & "'   and vchno = '${vVar_f4}'' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_64 - vVar_64)) - "select * from eff " & "where bt = '" & vVar_64 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f4 & "'" & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
select * from eff where bt = 'PU'   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
select * from eff where bt = 'PU'   and id_no = '9${Right(0, 9)};
-- VB6 Expression: "select * from eff " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9)

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete * from INFREM;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete * from PTH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete * from PTHL;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
delete * from PTHL1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_012346d0 @ 0x012346d0]
select * from inf;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseExtra.frm :: Proc_0123cc10 @ 0x0123cc10]
select * from remmstP where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${vVar_9c}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & vVar_9c & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseP1.frm :: Proc_0131f8a0 @ 0x0131f8a0]
select idesc from sizemst where isize = '${ctl_304.Value}';
-- VB6 Expression: "select idesc from sizemst " & "where isize = '" & ctl_304.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseP1.frm :: Proc_0131fe00 @ 0x0131fe00]
select distinct isize from sizemst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01432100 @ 0x01432100]
select * from addr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01432450 @ 0x01432450]
select * from addr where acc_code = '${cbo_cr_day!acc_code}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & cbo_cr_day!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01439dd0 @ 0x01439dd0]
[Recordset.Find] "name = '${CrystalReport_53c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_53c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143ba90 @ 0x0143ba90]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143ba90 @ 0x0143ba90]
Select * from accmst where final_grp = 'A000000004'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = 'A000000004' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143ba90 @ 0x0143ba90]
${vVar_74}where final_grp = 'A000000003'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: vVar_74 & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
select * from chh where chno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "';
-- VB6 Expression: "select * from chh " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
select * from chl where chno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "'   and line_no = " & CStr("select * from chl where chno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "'   and line_no = ") & ";
-- VB6 Expression: "select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = " & CStr("select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and line_no = ") & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
[Recordset.Find] "itemcode = ${mField_fc!itemcode};
-- VB6 Expression: [Recordset.Find] "itemcode = " & mField_fc!itemcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
select * from PTH_PO where vchno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "'   and bt = 'SO';
-- VB6 Expression: "select * from PTH_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
select * from PTl_PO where vchno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "'   and bt = 'SO'   and line_no = " & CStr("select * from PTl_PO where vchno = '" & Left("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ", Len("(b.chno = '${txt_554.Value}' and b.line_no = ${CStr(Val(txt_554.Value))}) OR ")) & "'   and bt = 'SO'   and line_no = ") & ";
-- VB6 Expression: "select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & "  and line_no = " & CStr("select * from PTl_PO " & "where vchno = '" & Left("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ", Len("(b.chno = '" & txt_554.Value & "' " & "and b.line_no = " & CStr(Val(txt_554.Value)) & ") OR ")) & "' " & "  and bt = 'SO' " & "  and line_no = ") & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0143cba0 @ 0x0143cba0]
[Recordset.Find] "itemcode = ${8!itemcode};
-- VB6 Expression: [Recordset.Find] "itemcode = " & 8!itemcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
select * from priselist where bt = '${mField_2ac}'   and acc_code = '${mField_350}'   and itemcode = ${CrystalReport_558.Value};
-- VB6 Expression: "select * from priselist " & "where bt = '" & mField_2ac & "' " & "  and acc_code = '" & mField_350 & "' " & "  and itemcode = " & CrystalReport_558.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
select a.* from priselist a, accmst b where a.bt = '${mField_2ac}'   and a.acc_code = b.acc_code   and b.grp_code = '${mField_358}'   and itemcode = ${CrystalReport_558.Value} order by format(lstdate,'yyyymmdd');
-- VB6 Expression: "select a.* from priselist a, accmst b " & "where a.bt = '" & mField_2ac & "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & mField_358 & "' " & "  and itemcode = " & CrystalReport_558.Value & " " & "order by format(lstdate,'yyyymmdd')"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
select * from catmast where catno =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
select a.vchdate,b.unit_rate;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
where a.bt = b.bt;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01442910 @ 0x01442910]
order by a.vchdate;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0144a130 @ 0x0144a130]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranType_Validate @ 0x0144aba0]
[Recordset.Find] "name = '${CrystalReport_514.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_514.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranType_Validate @ 0x0144aba0]
select * from addons where format(addons,'00') in (${mField_308}) order by disp_sr;
-- VB6 Expression: "select * from addons " & "where format(addons,'00') in (" & mField_308 & ") " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranType_Validate @ 0x0144aba0]
select * from addons where addons = -1 order by disp_sr;
-- VB6 Expression: "select * from addons " & "where addons = -1 " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranType_Validate @ 0x0144aba0]
select * from remmstP where bt = '${mField_2ac}'   and tran_type = '${vVar_40}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranTypeFind_Validate @ 0x0144d560]
[Recordset.Find] "name = '${CrystalReport_564.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_564.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranTypeFind_Validate @ 0x0144d560]
Select * from inf where bt = '${mField_2ac}'   and tran_type = '${vVar_40}'   and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & "' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranTypeFind_Validate @ 0x0144d560]
Select * from inf where bt = '${mField_2ac}'   and tran_type = '${vVar_40}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cboTranTypeFind_Validate @ 0x0144d560]
mField_114;
-- VB6 Expression: mField_114

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0144eb60 @ 0x0144eb60]
[Recordset.Find] "unit = '${CrystalReport_55c.Value}';
-- VB6 Expression: [Recordset.Find] "unit = '" & CrystalReport_55c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0144f0a0 @ 0x0144f0a0]
[Recordset.Find] "tran_type = '${ctl_560!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_560!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0144f0a0 @ 0x0144f0a0]
[Recordset.Find] "vchno = '${ctl_560.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_560.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0144f0a0 @ 0x0144f0a0]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01450140 @ 0x01450140]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '${mField_2ac}'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport_4fc.Value}'   and a.acc_code = '${CrystalReport_500.Value}'   and trim(vchno) = '${cbo_350.Text}'   and trim(refno) = '${cbo_348.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & mField_2ac & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport_4fc.Value & "' " & "  and a.acc_code = '" & CrystalReport_500.Value & "' " & "  and trim(vchno) = '" & cbo_350.Text & "' " & "  and trim(refno) = '" & cbo_348.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01451590 @ 0x01451590]
select * from lrh where bt = 'PU'   and close_flag <> 'C';
-- VB6 Expression: "select * from lrh " & "where bt = 'PU' " & "  and close_flag <> 'C'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: cmdPrintBill_Click @ 0x01453280]
[Recordset.Find] "series = 'BILL';
-- VB6 Expression: [Recordset.Find] "series = 'BILL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01458fb0 @ 0x01458fb0]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014598a0 @ 0x014598a0]
select * from sauda where saudadocno = " & CStr(Val(Left("Sauda.SaudaDocNo = ${txt_554.Value} or ", Len("Sauda.SaudaDocNo = ${txt_554.Value} or "))));
-- VB6 Expression: "select * from sauda " & "where saudadocno = " & CStr(Val(Left("Sauda.SaudaDocNo = " & txt_554.Value & " or ", Len("Sauda.SaudaDocNo = " & txt_554.Value & " or "))))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0145ce00 @ 0x0145ce00]
select * from addons where format(addons,'00') in (" & Left("'${Mid(mRsTemp!line_addons, 1, 2)}',", Len("'${Mid(mRsTemp!line_addons, 1, 2)}',")) & ") order by disp_sr;
-- VB6 Expression: "select * from addons " & "where format(addons,'00') in (" & Left("'" & Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & "',")) & ") " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0145ce00 @ 0x0145ce00]
select * from addons where addons = -1 order by disp_sr;
-- VB6 Expression: "select * from addons " & "where addons = -1 " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_KeyDown @ 0x0145dac0]
[Recordset.Find] "name = '${CrystalReport_558.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_558.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_KeyDown @ 0x0145dac0]
[Recordset.Find] "acc_code = '${IIf(0, vVar_44, vVar_50)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & IIf(0, vVar_44, vVar_50) & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_KeyDown @ 0x0145dac0]
[Recordset.Find] "acc_code = '${IIf(0, 0, 0)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & IIf(0, 0, 0) & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_KeyDown @ 0x0145dac0]
[Recordset.Find] "name = '${CrystalReport_544.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_544.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from addr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from addons where trim(fieldname) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'GVAT'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
mField_114;
-- VB6 Expression: mField_114

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from addons where trim(name) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'GVAT'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'PRISELST';
-- VB6 Expression: [Recordset.Find] "prog_name = 'PRISELST'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'BARCODE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'BARCODE'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'RATEDEC';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RATEDEC'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "Series = 'BILL';
-- VB6 Expression: [Recordset.Find] "Series = 'BILL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'PUITVAL';
-- VB6 Expression: [Recordset.Find] "prog_name = 'PUITVAL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'TAKADET';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TAKADET'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = '${mField_114}';
-- VB6 Expression: [Recordset.Find] "prog_name = '" & mField_114 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'AD-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'AD-AC-IN'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'CALC-RATE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'CALC-RATE'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'LINE-ADDON';
-- VB6 Expression: [Recordset.Find] "prog_name = 'LINE-ADDON'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'TAXINVNO';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TAXINVNO'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from inf where bt = '${mField_2ac}'   and id_no < '9000000000' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and id_no < '9000000000' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from infrem where bt = '${mField_2ac}' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & mField_2ac & "' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from eff where bt = '${mField_2ac}' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = '" & mField_2ac & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where (acc_type = '03' or acc_type = '04')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where (acc_type <= '04' or acc_type = '51' or acc_type = '52')   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where (acc_type = '02' or acc_type = '01'        or acc_type = '52' or acc_type = '51')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type = '01' " & "       or acc_type = '52' or acc_type = '51') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where (acc_type = '" & IIf(0, "01", "02") & "'        or acc_type = '" & IIf(0, "03'", "04'") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '" & IIf(0, "01", "02") & "' " & "       or acc_type = '" & IIf(0, "03'", "04'") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where final_grp = 'A000000004'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = 'A000000004' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from accmst where final_grp = 'A000000003'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from trantype where bt = '${mField_2ac}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & mField_2ac & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from item where isnull(status) or status = 1 order by name;
-- VB6 Expression: "select * from item " & "where isnull(status) or status = 1 " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from agentmst order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from Transport order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from ItemTrn where bt = '${mField_2ac}' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from unitmst order by Unit;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from taxcode order by taxcode;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
update addons set acc_code = '' where len(acc_code) < 8;
-- VB6 Expression: "update addons " & "set acc_code = '' " & "where len(acc_code) < 8"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
update addons set acc_code_sl = '' where len(acc_code_sl) < 8;
-- VB6 Expression: "update addons " & "set acc_code_sl = '' " & "where len(acc_code_sl) < 8"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from AddOns where addons = 99;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from AddOns order by disp_sr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from AddOns order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from AddOns1 order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from PTH where bt = '${mField_2ac}' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = '" & mField_2ac & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from PTHL where bt = '${mField_2ac}' order by id_no,vchno;
-- VB6 Expression: "Select * from PTHL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from PTHL1 where bt = '${mField_2ac}' order by id_no,vchno;
-- VB6 Expression: "Select * from PTHL1 " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from PTL where bt = '${mField_2ac}' order by id_no,vchno,line_no;
-- VB6 Expression: "Select * from PTL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno,line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
Select * from PTLL where bt = '${mField_2ac}' order by id_no,vchno,line_no,line;
-- VB6 Expression: "Select * from PTLL " & "where bt = '" & mField_2ac & "' " & "order by id_no,vchno,line_no,line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from trantype where tran_type = '98'   and bt = '${mField_2ac}';
-- VB6 Expression: "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & mField_2ac & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Form_Load @ 0x01464c60]
select * from takadet where bt = '~';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01473150 @ 0x01473150]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: msfAdj_LeaveCell @ 0x014763f0]
[Recordset.Find] "Addons = ${CStr(Val(ctl_540.Value))};
-- VB6 Expression: [Recordset.Find] "Addons = " & CStr(Val(ctl_540.Value))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: msfAdjL_Click @ 0x0147f3d0]
[Recordset.Find] "name = '${CrystalReport_534.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_534.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01485eb0 @ 0x01485eb0]
update chl set status = 'O' where chno = '${txt_554.Value}'   and line_no = ${CStr(Val(txt_554.Value))};
-- VB6 Expression: "update chl " & "set status = 'O' " & "where chno = '" & txt_554.Value & "' " & "  and line_no = " & CStr(Val(txt_554.Value))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01485eb0 @ 0x01485eb0]
update ptl_po set rec_qty = rec_qty - ${mField_a8!tran_qty},     bt1 = '',     id_no1 = '',     chno = '',     line_no = 0 where bt = '${mField_360}'   and id_no = '${txt_554.Value}'   and itemcode = ${txt_554.Value};
-- VB6 Expression: "update ptl_po " & "set rec_qty = rec_qty - " & mField_a8!tran_qty & ", " & "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "' " & "  and id_no = '" & txt_554.Value & "' " & "  and itemcode = " & txt_554.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01493f90 @ 0x01493f90]
[Recordset.Find] "name = '${CrystalReport_544.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_544.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0149bde0 @ 0x0149bde0]
[Recordset.Find] "id_no = '${cbo_uid_3d4.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_uid_3d4.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtNos_LostFocus @ 0x0149cfd0]
select *  from takadet where bt = '${CrystalReport_514.Value}'   and id_no = '${cbo_uid_3d4.Text}'  and line_no = ${CStr(Val(txt_37c.Text))} order by line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & "  and id_no = '" & cbo_uid_3d4.Text & "'  and line_no = " & CStr(Val(txt_37c.Text)) & " " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtNos_LostFocus @ 0x0149cfd0]
select *  from takadet where bt = '${CrystalReport_514.Value}'   and id_no = '${cbo_uid_3d4.Text}'   and line_no = ${CStr(Val(txt_37c.Text))} order by line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & CrystalReport_514.Value & "' " & "  and id_no = '" & cbo_uid_3d4.Text & "' " & "  and line_no = " & CStr(Val(txt_37c.Text)) & " " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014ac010 @ 0x014ac010]
Select * from inf where bt = '${mField_2ac}'   and refno = '${cbo_refno.Text}'   and tran_type = '${mRsTemp!tran_type}' and  acc_Code = '${CrystalReport_520.ReportFileName}';
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and refno = '" & cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' and  acc_Code = '" & CrystalReport_520.ReportFileName & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtValue_LostFocus @ 0x014ae820]
mField_114;
-- VB6 Expression: mField_114

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtValue_LostFocus @ 0x014ae820]
select * from pthl where bt = '${mField_2ac}'   and tran_type = '${txt_Value}'   and vchno = '${cbo_uid.Text}' order by line;
-- VB6 Expression: "select * from pthl " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtValue_LostFocus @ 0x014ae820]
[Recordset.Find] "addons = ${txt_Value};
-- VB6 Expression: [Recordset.Find] "addons = " & txt_Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: txtValue_LostFocus @ 0x014ae820]
where chno = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014bfdc0 @ 0x014bfdc0]
select * from trantypeser where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and ser_val = '" & Format(ctl_3dc.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and ser_val = '" & Format(ctl_3dc.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014bfdc0 @ 0x014bfdc0]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_3dc.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_3dc.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c1c50 @ 0x014c1c50]
Select * from inf where bt = '${mField_2ac}'   and vchno = '${cbo_uid.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Edit_Pro @ 0x014c5150]
select * from billhist where bt = '${CrystalReport_514.Value}'   and vchno = '${cbo_uid.Text}'   and tran_type = '${vVar_54}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Edit_Pro @ 0x014c5150]
select * from payhist where bt2 = '${CrystalReport_514.Value}'   and vchno = '${cbo_uid.Text}'   and tran_type = '${vVar_54}' order by our_vchdate;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & vVar_54 & "' " & "order by our_vchdate"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Edit_Pro @ 0x014c5150]
[Recordset.Find] "acc_code = '${mField_264}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_264 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c8250 @ 0x014c8250]
select * from billhist where bt = '${CrystalReport_514.Value}'   and vchno = '${cbo_uid.Text}'   and tran_type = '${mRsTemp!tran_type}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c8250 @ 0x014c8250]
select * from payhist where bt2 = '${CrystalReport_514.Value}'   and vchno = '${cbo_uid.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & CrystalReport_514.Value & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c8250 @ 0x014c8250]
[Recordset.Find] "prog_name = 'TAXINVNO';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TAXINVNO'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c8250 @ 0x014c8250]
;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014c8250 @ 0x014c8250]
select * from trantypeser;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
${[Recordset.Find] 15 & CrystalReport_520.Value}';
-- VB6 Expression: [Recordset.Find] 15 & CrystalReport_520.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
Select * from pth where TAX_INV_NO = '${vVar_98.Text}'   and bt = '${mField_2ac}'   and NOT (vchno = '${vVar_9c.Text}'   and tran_type = '${mRsTemp!tran_type};
-- VB6 Expression: "Select * from pth " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & "  and bt = '" & mField_2ac & "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
CrystalReport_520;
-- VB6 Expression: CrystalReport_520

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
[Recordset.Find] "Prog_name = '${vVar_1cc}';
-- VB6 Expression: [Recordset.Find] "Prog_name = '" & vVar_1cc & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
[Recordset.Find] "tran_type = '${mRsCheck}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsCheck & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
[Recordset.Find] "name = '${vVar_98.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & vVar_98.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
[Recordset.Find] "vchno = '${vVar_98.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_98.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
Select * from inf;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014cac00 @ 0x014cac00]
order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
[Recordset.Find] "id_no = '${cmd_524.WindowTitle}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cmd_524.WindowTitle & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
[Recordset.Find] "agentcode = ${mField_6c!agentcode};
-- VB6 Expression: [Recordset.Find] "agentcode = " & mField_6c!agentcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
[Recordset.Find] "transportcode = ${CStr(Val(mField_6c!TransportCode))};
-- VB6 Expression: [Recordset.Find] "transportcode = " & CStr(Val(mField_6c!TransportCode))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
Select * from ExcPla where bt = '${mField_a0!bt}'   and vchno = '${mField_6c!VchNo}'   and tran_type = '98'   and tran_type2 = '${mField_6c!tran_type}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & mField_a0!bt & "' " & "  and vchno = '" & mField_6c!VchNo & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_6c!tran_type & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select a.*,b.name,b.calc_on from pthl a, addons b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons   and a.addons <> 99 order by line;
-- VB6 Expression: "select a.*,b.name,b.calc_on from pthl a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & "  and a.addons <> 99 " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select a.*,b.name," & IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & " AS ACC_CODE1,b.calc_on from ptll a, addons b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons order by a.line_no,a.line;
-- VB6 Expression: "select a.*,b.name," & IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & " AS ACC_CODE1,b.calc_on " & "from ptll a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & "order by a.line_no,a.line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select a.*,b.name from pthl1 a, addons1 b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select *  from takadet where bt = '${mField_6c!bt}'   and id_no = '${mField_6c!id_no}' order by line_no,line;
-- VB6 Expression: "select *  from takadet " & "where bt = '" & mField_6c!bt & "' " & "  and id_no = '" & mField_6c!id_no & "' " & "order by line_no,line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select a.*,b.name from ptl a, item b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.itemcode = b.itemcode order by line_no;
-- VB6 Expression: "select a.*,b.name from ptl a, item b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
[Recordset.Find] "addons = ${mField_ac!addons};
-- VB6 Expression: [Recordset.Find] "addons = " & mField_ac!addons

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
vVar_ec;
-- VB6 Expression: vVar_ec

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
vVar_12c;
-- VB6 Expression: vVar_12c

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select distinct a.line_no;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014d0980 @ 0x014d0980]
select * from lrh;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
${[Recordset.Find] vVar_110 & vVar_110}';
-- VB6 Expression: [Recordset.Find] vVar_110 & vVar_110 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
vVar_190;
-- VB6 Expression: vVar_190

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
vVar_1d0;
-- VB6 Expression: vVar_1d0

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
vVar_270;
-- VB6 Expression: vVar_270

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
${vVar_110 & vVar_110}';
-- VB6 Expression: vVar_110 & vVar_110 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
${[Recordset.Find] vVar_110 & vVar_2c4}';
-- VB6 Expression: [Recordset.Find] vVar_110 & vVar_2c4 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
vVar_1e0;
-- VB6 Expression: vVar_1e0

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
Select * from inf where bt = '${mField_2ac}'   and vchno = '${cbo_uid.Text}'   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & cbo_uid.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
vVar_150;
-- VB6 Expression: vVar_150

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
[Recordset.Find] "tran_type = '${mField_6c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_6c!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
select * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
select * from priselist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
where chno = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
select * from chtaka;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
order by line;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
Select * from sauda;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
where SaudaDocNo =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
select * from saudatrn where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
select * from lrh;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
where bt = 'PU';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_014e6c70 @ 0x014e6c70]
Select * from ExcPla;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from eff where bt = '${vVar_68}'   and id_no = '${vVar_b8}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '" & vVar_b8 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
delete * from billhist where bt = '${vVar_68}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '") & "'   and vchno = '${vVar_f8}';
-- VB6 Expression: "delete * from billhist " & "where bt = '" & vVar_68 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_f8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
update chl set status = 'O' where chno = ''   and line_no = " & Val(((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff where bt = '${vVar_68}'   and id_no = '"));
-- VB6 Expression: "update chl " & "set status = 'O' " & "where chno = '" & "' " & "  and line_no = " & Val(((0 + ("acc_code = '" & vVar_68 - vVar_68)) - "select * from eff " & "where bt = '" & vVar_68 & "' " & "  and id_no = '"))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '',     chno = '',     line_no = 0 where bt = '${mField_360}'   and id_no = '${vVar_128}'   and itemcode = ${vVar_168};
-- VB6 Expression: "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "' " & "  and id_no = '" & vVar_128 & "' " & "  and itemcode = " & vVar_168 & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
delete from takadet where bt = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', '   and vchno = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '',     chno = '',     line_no = 0 where bt = '${mField_360}';
-- VB6 Expression: "delete from takadet " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
delete from ptll where bt = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', '   and vchno = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '',     chno = '',     line_no = 0 where bt = '${mField_360}';
-- VB6 Expression: "delete from ptll " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
delete from lrh where bt = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', '   and vchno = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '',     chno = '',     line_no = 0 where bt = '${mField_360}';
-- VB6 Expression: "delete from lrh " & "where bt = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "  and vchno = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "    chno = '', " & "    line_no = 0 " & "where bt = '" & mField_360 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
delete from ItemTrn where bt = '${mField_2ac}'   and doc_no = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', ';
-- VB6 Expression: "delete from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from ItemTrn where bt = '${mField_2ac}'   and doc_no = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', ' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
Select * from ExcPla where bt = '${mField_2ac}'   and vchno = 'select * from ItemTrn where bt = '${mField_2ac}'   and doc_no = ''   and tran_type = 'update ptl_po set rec_qty = rec_qty - ,     bt1 = '',     id_no1 = '', ' order by doc_no,tran_type'   and tran_type = '98'   and tran_type2 = '' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & mField_2ac & "' " & "  and vchno = '" & "select * from ItemTrn " & "where bt = '" & mField_2ac & "' " & "  and doc_no = '" & "' " & "  and tran_type = '" & "update ptl_po " & "set rec_qty = rec_qty - " & ", " & "    bt1 = '', " & "    id_no1 = '', " & "' " & "order by doc_no,tran_type" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from eff where bt = ''   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from inf where bt = ''   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from inf " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from saudatrn where bt = ''   and id_no = '';
-- VB6 Expression: "select * from saudatrn " & "where bt = '" & "' " & "  and id_no = '" & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015087c0 @ 0x015087c0]
select * from sauda where SaudaDocNo =;
-- VB6 Expression: "select * from sauda " & "where SaudaDocNo = "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015127c0 @ 0x015127c0]
[Recordset.Find] "name = '${CrystalReport_528.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_528.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
delete from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
select * from billprn order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprn " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
select * from billprnH order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprnH " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
Select * from pth where bt = '${mField_2ac}'   and tran_type = ''   and vchno between '' and '${mRsTemp}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & "' " & "  and vchno between '" & "' and '" & mRsTemp & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
Select a.*,b.name from ptl a, item b where bt = '${mField_2ac}'   and a.tran_type = ''   and vchno between '' and ''   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & mField_2ac & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
Select a.*,b.name from pthl a, addons b where bt = '${mField_2ac}'   and a.tran_type = ''   and vchno between '' and ''   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & mField_2ac & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_01512b50 @ 0x01512b50]
select * from infrem where bt = '${mField_2ac}'   and tran_type = ''   and vchno = '' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "' " & "order by remCode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_015186b0 @ 0x015186b0]
select * from remmstP where bt = '${mField_2ac}'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & mField_2ac & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and id_no = '${pArg1}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no = '" & pArg1 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
Select a.*,b.name,b.hsn_code from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.id_no = '${pArg1}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "PU", "SL") & "'   and a.id_no = '${pArg1}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
select * from accmst where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
select * from addr where acc_code = '${rs_20!acc_code}';
-- VB6 Expression: "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseNew.frm :: Proc_0151cc70 @ 0x0151cc70]
Select * from infrem where bt = '" & IIf(0, "PU", "SL") & "'   and id_no = '${pArg1}' order by bt,vchno;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no = '" & pArg1 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseC1.frm :: Proc_015265f0 @ 0x015265f0]
select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty from chh a,chl b,item c where a.acc_code = '${mRs}'   and a.chno = b.chno   and b.itemcode = c.itemcode   and b.status = 'O'   and not (${mRsTemp}) order by a.chno,b.line_no;
-- VB6 Expression: "select a.chno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty " & "from chh a,chl b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.chno = b.chno " & "  and b.itemcode = c.itemcode " & "  and b.status = 'O' " & "  and not (" & mRsTemp & ") " & "order by a.chno,b.line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseC1.frm :: Proc_015265f0 @ 0x015265f0]
select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty from pth_po a,ptl_po b,item c where a.acc_code = '${mRs}'   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and a.bt = b.bt   and a.bt  = 'SO'   and b.itemcode = c.itemcode   and b.tran_nos > b.rec_qty   and not (${mRsTemp}) order by a.vchno,b.line_no;
-- VB6 Expression: "select a.vchno,b.line_no,c.name,b.unit,(b.tran_nos -  b.rec_qty) as [tran_nos] ,b.tran_qty " & "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = b.bt " & "  and a.bt  = 'SO' " & "  and b.itemcode = c.itemcode " & "  and b.tran_nos > b.rec_qty " & "  and not (" & mRsTemp & ") " & "order by a.vchno,b.line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
${ctl_39c.Value}' order by vchno;
-- VB6 Expression: ctl_39c.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_bc}'   and id_no = '${ctl_39c}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "' " & "  and id_no = '" & ctl_39c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_bc}'  and id_no = '${ctl_39c}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "'  and id_no = '" & ctl_39c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
[Recordset.Find] "acc_code = '${ctl_39c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_39c & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
[Recordset.Find] "compon_code = '${mField_d8}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_d8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_bc}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_bc}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_bc & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
select * from jvxref;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: cmdDisc_Click @ 0x0152b2d0]
where bt1 = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt from inf a, accmst b, trantype c, eff d where d.acc_code = b.acc_code   and a.bt = '" & IIf(0, "RE", "PA") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.bt = d.bt   and a.id_no = d.id_no   and a.tran_type = '${ctl_384.Value}'   and d.acc_code = '${ctl_388.Value}'   and trim(a.vchno) = '${cbo_304.Text}'   and trim(a.refno) = '${cbo_30c.Text}';
-- VB6 Expression: "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,d.tran_amt " & "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & ctl_384.Value & "' " & "  and d.acc_code = '" & ctl_388.Value & "' " & "  and trim(a.vchno) = '" & cbo_304.Text & "' " & "  and trim(a.refno) = '" & cbo_30c.Text & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, EFF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT,eff.acc_code FROM (INF INNER JOIN TranType ON       (INF.Tran_Type = TranType.Tran_type)       AND (INF.BT = TranType.BT))       INNER JOIN ((EFF LEFT JOIN EFFLine ON                  (EFF.ID_NO = EFFLine.ID_NO)              AND (EFF.BT = EFFLine.BT)              AND (EFF.line_no = EFFLine.line_no))       INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code)                         ON (INF.ID_NO = EFF.ID_NO)                        AND (INF.BT = EFF.BT);
-- VB6 Expression: "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, EFF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT,eff.acc_code " & "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT) " & "             AND (EFF.line_no = EFFLine.line_no)) " & "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & "                        ON (INF.ID_NO = EFF.ID_NO) " & "                       AND (INF.BT = EFF.BT) "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
and accmst.acc_type = '01' WHERE eff.dbcr = 'D'   and accmst.acc_type = '02'   and inf.tran_type <> '00'   and inf.tran_type = '${ctl_384.Value}'   and eff.acc_code = '${ctl_388.Value}'   and trim(inf.vchno) = '${cbo_304.Text}'   and trim(inf.refno) = '${cbo_30c.Text}'   and trim(effline.chqno) = '${cbo_314.Text}';
-- VB6 Expression: "  and accmst.acc_type = '01' " & "WHERE eff.dbcr = 'D' " & "  and accmst.acc_type = '02' " & "  and inf.tran_type <> '00' " & "  and inf.tran_type = '" & ctl_384.Value & "' " & "  and eff.acc_code = '" & ctl_388.Value & "' " & "  and trim(inf.vchno) = '" & cbo_304.Text & "' " & "  and trim(inf.refno) = '" & cbo_30c.Text & "' " & "  and trim(effline.chqno) = '" & cbo_314.Text & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
select * from oppayhist where        (bt = '" & IIf(0, "PA", "RE") & "' or bt = 'JV'        or bt = '" & IIf(0, "CN", "DN") & "')  and acc_code = '${ctl_388.Value}' order by vchno;
-- VB6 Expression: "select * from oppayhist " & "where  " & "      (bt = '" & IIf(0, "PA", "RE") & "' or bt = 'JV' " & "       or bt = '" & IIf(0, "CN", "DN") & "')" & "  and acc_code = '" & ctl_388.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
select sum(adj_amt + excess_amt) as adj_amt  from payhist where bt = '${mField_64!bt}'   and our_vchno = '${mField_64!VchNo}'   and our_tran_type = '${mField_64!tran_type}'   and acc_code = '${mField_64!acc_code}';
-- VB6 Expression: "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & mField_64!bt & "' " & "  and our_vchno = '" & mField_64!VchNo & "' " & "  and our_tran_type = '" & mField_64!tran_type & "' " & "  and acc_code = '" & mField_64!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
[Recordset.Find] "acc_code = '${mField_64!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_64!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
select sum(adj_amt + excess_amt) as adj_amt  from payhist where bt = '${mRs!bt}'   and our_vchno = '${mRs!VchNo}'   and our_tran_type = '${mRs!tran_type}'   and acc_code = '${mRs!acc_code}';
-- VB6 Expression: "select sum(adj_amt + excess_amt) as adj_amt  from payhist " & "where bt = '" & mRs!bt & "' " & "  and our_vchno = '" & mRs!VchNo & "' " & "  and our_tran_type = '" & mRs!tran_type & "' " & "  and acc_code = '" & mRs!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01533ee0 @ 0x01533ee0]
WHERE eff.dbcr = 'C';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "'   and acc_code = '${mField_ec}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & "  and acc_code = '" & mField_ec & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
where bt <> 'DN'   and bt <> 'SL'   and acc_code = 'DN' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
select * from payhist where bt2 = '" & IIf(0, "RE", "PA") & "'   and vchno = 'where bt <> 'DN' '   and tran_type = '${vVar_128}'   and Acc_code = '${mField_ec}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & "where bt <> 'DN' " & "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & mField_ec & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
select * from payhist where bt = '${mField_fc}'   and our_vchno = ''   and our_tran_type = 'RE'   and Acc_code = '${mField_ec}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_ec & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
select * from payhist where bt = '${mField_fc}'   and our_vchno = ''   and our_tran_type = 'RE'   and Acc_code = 'select * from payhist where bt = '${mField_fc}'   and our_vchno = ''   and our_tran_type = 'RE'   and Acc_code = '${mField_ec}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_ec & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update inf set acc_code = '${mRsTemp!acc_code}' where bt = '${ctl_39c.Value}'  and tran_type = '${ctl_39c.Value}'   and vchno = '${ctl_39c.Value}';
-- VB6 Expression: "update inf " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update eff set acc_code = '${mRsTemp!acc_code}' where bt = '${ctl_39c.Value}'  and tran_type = '${ctl_39c.Value}'   and vchno = '${ctl_39c.Value}'   and acc_code = '${ctl_39c.Value}';
-- VB6 Expression: "update eff " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & ctl_39c.Value & "' " & "  and acc_code = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update eff set acc_code2 = '${mRsTemp!acc_code}' where bt = '${ctl_39c.Value}'  and tran_type = '${ctl_39c.Value}'   and vchno = '${ctl_39c.Value}'   and acc_code2 = '${ctl_39c.Value}';
-- VB6 Expression: "update eff " & "set acc_code2 = '" & mRsTemp!acc_code & "' " & "where bt = '" & ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & ctl_39c.Value & "' " & "  and acc_code2 = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update pth set acc_code = '${mRsTemp!acc_code}' where bt = '${ctl_39c.Value}'  and tran_type = '${ctl_39c.Value}'   and vchno = '${ctl_39c.Value}';
-- VB6 Expression: "update pth " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update billhist set acc_code = '${mRsTemp!acc_code}' where bt = '${ctl_39c.Value}'  and tran_type = '${ctl_39c.Value}'   and vchno = '${ctl_39c.Value}';
-- VB6 Expression: "update billhist " & "set acc_code = '" & mRsTemp!acc_code & "' " & "where bt = '" & ctl_39c.Value & "'" & "  and tran_type = '" & ctl_39c.Value & "' " & "  and vchno = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
[Recordset.Find] "vchno = '${ctl_39c.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
[Recordset.Filter] "bt = '${ctl_39c.Value}' and vchno = '${rs_54!VchNo}' and tran_type = '${rs_54!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & ctl_39c.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & rs_54!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
update oppayhist set adj_amt = adj_amt + ${rs_54!adj_amt} where bt = 'PA' and vchno = '${rs_54!our_vchno}' and id_no = '${rs_54!id_no}';
-- VB6 Expression: "update oppayhist set adj_amt = adj_amt + " & rs_54!adj_amt & " where bt = 'PA' and vchno = '" & rs_54!our_vchno & "' and id_no = '" & rs_54!id_no & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0153b300 @ 0x0153b300]
where bt <> 'CN';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_015497c0 @ 0x015497c0]
${[Recordset.Filter] cbo_380.Value}';
-- VB6 Expression: [Recordset.Filter] cbo_380.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_015497c0 @ 0x015497c0]
select * from inf where bt = '${cbo_380}'   and tran_type = '${cbo_380}'   and vchno = '${cbo_380.Value}';
-- VB6 Expression: "select * from inf " & "where bt = '" & cbo_380 & "' " & "  and tran_type = '" & cbo_380 & "' " & "  and vchno = '" & cbo_380.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_015497c0 @ 0x015497c0]
mField_98;
-- VB6 Expression: mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_015497c0 @ 0x015497c0]
[Recordset.Filter] mField_98;
-- VB6 Expression: [Recordset.Filter] mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from trantype order by bt,name;
-- VB6 Expression: "Select * from trantype " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
select * from accmst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from trantype where bt = '" & IIf(0, "RE", "PA") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from trantype where bt = 'JV'   and tran_type = '00';
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
Select * from accmst where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))  and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))" & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0154bb30 @ 0x0154bb30]
select * from control where prog_name = 'JV';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Data_Assign @ 0x0154d1b0]
[Recordset.Filter] mField_98;
-- VB6 Expression: [Recordset.Filter] mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Data_Assign @ 0x0154d1b0]
select * from eff where bt = ''   and id_no = '${vVar_4c}'   and acc_code = '${mField_cc}' order by line_no;
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' " & "  and acc_code = '" & mField_cc & "' " & "order by line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Data_Assign @ 0x0154d1b0]
mField_98;
-- VB6 Expression: mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Data_Assign @ 0x0154d1b0]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from payhist where bt = '${mField_fc}'   and our_vchno = '${cbo_364.Text}'   and our_tran_type = '${vVar_5c}'   and acc_code = '${vVar_64}' order by format(vchdate,'yyyymmdd'),refno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_fc & "' " & "  and our_vchno = '" & cbo_364.Text & "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & "' " & "order by format(vchdate,'yyyymmdd'),refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
mField_98;
-- VB6 Expression: mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from OpPayHist where bt <> 'CN'   and bt <> 'PU' and bt <> 'RE';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from OpPayHist where bt <> 'DN'   and bt <> 'SL' and bt <> 'PA';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
[Recordset.Find] "acc_code = '${txt_35c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_35c & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from trantype where bt = ''   and tran_type ='';
-- VB6 Expression: "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "';
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from billhist where tran_type <> '00'   and bt <> 'CN'   and bt <> 'PU';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' " & "  and bt <> 'CN' " & "  and bt <> 'PU' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from billhist where tran_type <> '00'   and bt <> 'DN'   and bt <> 'SL';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' " & "  and bt <> 'DN' " & "  and bt <> 'SL' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from eff where bt = '" & IIf(0, "PA", "RE") & "';
-- VB6 Expression: "select * from eff " & "where bt = '" & IIf(0, "PA", "RE") & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
${mField_98}order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: mField_98 & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select sum(adj_amt + excess_amt) from payhist where bt = ''   and our_vchno = ''   and our_tran_type = '${txt_35c}';
-- VB6 Expression: "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & txt_35c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from eff where bt = 'CN'   and dbcr = 'D';
-- VB6 Expression: "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select * from eff where bt = 'DN'   and dbcr = 'C';
-- VB6 Expression: "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Crea_BillList @ 0x01551340]
select sum(adj_amt+disc_amt) from payhist where bt2 = ''   and vchno = ''   and tran_type = '${txt_35c}';
-- VB6 Expression: "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & txt_35c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0156eac0 @ 0x0156eac0]
select id_no from inf where bt = '${ctl_3a0.Value}'   and vchno = '${ctl_3a0.Value}'   and tran_type = '${ctl_3a0.Value}';
-- VB6 Expression: "select id_no from inf " & "where bt = '" & ctl_3a0.Value & "' " & "  and vchno = '" & ctl_3a0.Value & "' " & "  and tran_type = '" & ctl_3a0.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_0156eac0 @ 0x0156eac0]
select name from trantype where bt = '${ctl_3a0.Value}'   and tran_type = '${ctl_3a0.Value}';
-- VB6 Expression: "select name from trantype " & "where bt = '" & ctl_3a0.Value & "' " & "  and tran_type = '" & ctl_3a0.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
${39 & ctl_39c.Value}' order by vchno;
-- VB6 Expression: 39 & ctl_39c.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
select * from inf where bt = '${ctl_39c}'   and tran_type = '${mField_74}'   and vchno = '${ctl_39c}';
-- VB6 Expression: "select * from inf " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & mField_74 & "' " & "  and vchno = '" & ctl_39c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
select * from eff where bt = '${ctl_39c}'   and tran_type = '${mField_74}'   and vchno = '${ctl_39c}';
-- VB6 Expression: "select * from eff " & "where bt = '" & ctl_39c & "' " & "  and tran_type = '" & mField_74 & "' " & "  and vchno = '" & ctl_39c & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
[Recordset.Find] "acc_code = '${ctl_39c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_39c & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
[Recordset.Find] "compon_code = '${mField_d8}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_d8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
mField_98;
-- VB6 Expression: mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
[Recordset.Find] "vchno = '${ctl_39c.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
select * from trantype where bt = '${ctl_3a0}'   and tran_type ='';
-- VB6 Expression: "select * from trantype " & "where bt = '" & ctl_3a0 & "' " & "  and tran_type ='" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
[Recordset.Find] "acc_code = '${ctl_3a0}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3a0 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
${ctl_39c.Value}';
-- VB6 Expression: ctl_39c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
select * from jvxref;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
where bt1 =  ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfBillSele_DblClick @ 0x0156fbe0]
select * from billhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: msfDisc_DblClick @ 0x0157fda0]
[Recordset.Find] "name = '${ctl_398.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_398.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Proc_01582130 @ 0x01582130]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
delete from eff where bt = 'JV'   and vchno = '${cbo_364.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
mField_98;
-- VB6 Expression: mField_98

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
delete from inf where bt = 'JV'   and vchno = '${cbo_364.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_364.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
[Recordset.Find] "acc_code = '${ctl_394.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_394.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
[Recordset.Find] "compon_code = '${mField_d8}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_d8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
[Recordset.Find] "acc_code = '${ctl_39c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_39c & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
[Recordset.Find] "acc_code = '${mField_e8}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_e8 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBill2Bill2006New.frm :: Disc_JV @ 0x01587f20]
where vchno = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseSauda.frm :: Proc_016837a0 @ 0x016837a0]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode)        INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code)      INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.SuppCode = '${mRs}'   And Sauda.Fin ='N'   and not (${mField_44}) order by format(sauda.saudadocdate,'yyyymmdd'),sauda.saudano;
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) " & "       INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) " & "     INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & mRs & "' " & "  And Sauda.Fin ='N' " & "  and not (" & mField_44 & ") " & "order by format(sauda.saudadocdate,'yyyymmdd'),sauda.saudano"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseSauda.frm :: Proc_016837a0 @ 0x016837a0]
SELECT sauda.SaudaDocNo, sauda.SaudaNo, sauda.SaudaDocDate, item.Name, agentMst.Name, accmst.Name as ACNAME, sauda.Rate, sauda.NoOfLot, sauda.PurLot from sauda , item , agentMst , accmst where sauda.Fin ='N'   and sauda.agentcode = agentMst.agentcode   and sauda.itemcode = item.itemcode   and sauda.Suppcode = accmst.acc_code   and accmst.acc_type in ('02','52')   and accmst.grp_code = '${mRsAux}'   and not (${mField_44}) order by format(saudadocdate,'yyyymmdd'),sauda.saudano;
-- VB6 Expression: "SELECT sauda.SaudaDocNo, sauda.SaudaNo, sauda.SaudaDocDate, item.Name, agentMst.Name, accmst.Name as ACNAME, sauda.Rate, sauda.NoOfLot, sauda.PurLot " & "from sauda , item , agentMst , accmst " & "where sauda.Fin ='N' " & "  and sauda.agentcode = agentMst.agentcode " & "  and sauda.itemcode = item.itemcode " & "  and sauda.Suppcode = accmst.acc_code " & "  and accmst.acc_type in ('02','52') " & "  and accmst.grp_code = '" & mRsAux & "' " & "  and not (" & mField_44 & ") " & "order by format(saudadocdate,'yyyymmdd'),sauda.saudano"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPurchaseSauda.frm :: Proc_016837a0 @ 0x016837a0]
SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode WHERE (((ReceiptMst.RecFin)='N'));
-- VB6 Expression: "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & "WHERE (((ReceiptMst.RecFin)='N'))"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eb080 @ 0x016eb080]
select * from control where prog_name = 'INV';
-- VB6 Expression: "select * from control " & "where prog_name = '" & "INV" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eb080 @ 0x016eb080]
select * from trantype where bt = 'INV';
-- VB6 Expression: "select * from trantype " & "where bt = '" & "INV" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eb080 @ 0x016eb080]
select * from item where isnull(status) or status = 1 order by name;
-- VB6 Expression: "select * from item " & "where isnull(status) or status = 1 " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eb080 @ 0x016eb080]
select * from pth where bt = 'INV' order by tran_type,vchno;
-- VB6 Expression: "select * from pth " & "where bt = '" & "INV" & "' " & "order by tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016ec3d0 @ 0x016ec3d0]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_31c.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_31c.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016ec3d0 @ 0x016ec3d0]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_31c.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_31c.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016ee170 @ 0x016ee170]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016ee170 @ 0x016ee170]
Select * from pth where bt = '${mField_58}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "Select * from pth " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eeac0 @ 0x016eeac0]
Select * from pth where bt = '${mField_58}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eeac0 @ 0x016eeac0]
[Recordset.Find] "Prog_name = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "Prog_name = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016eeac0 @ 0x016eeac0]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016f08e0 @ 0x016f08e0]
Select * from ptl where bt = '${mField_58}'   and vchno = ''   and tran_type = '${vVar_a0}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from ptl " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & vVar_a0 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016f08e0 @ 0x016f08e0]
Select * from itemtrn where bt = '${mField_58}'   and doc_no = ''   and tran_type = '${vVar_a0}' order by bt,tran_type,doc_no;
-- VB6 Expression: "Select * from itemtrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & "' " & "  and tran_type = '" & vVar_a0 & "' " & "order by bt,tran_type,doc_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016f6300 @ 0x016f6300]
select * from ptl where bt = '${ctl_318}'   and tran_type = '${vVar_b4}'   and vchno = '${vVar_f4}';
-- VB6 Expression: "select * from ptl " & "where bt = '" & ctl_318 & "' " & "  and tran_type = '" & vVar_b4 & "' " & "  and vchno = '" & vVar_f4 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016f86a0 @ 0x016f86a0]
delete from ItemTrn where bt = '${mField_58}'   and doc_no = '${vVar_48}'   and tran_type = '${vVar_98}';
-- VB6 Expression: "delete from ItemTrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & vVar_48 & "' " & "  and tran_type = '" & vVar_98 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016f86a0 @ 0x016f86a0]
select * from ItemTrn where bt = '${mField_58}'   and doc_no = ''   and tran_type = '${vVar_98}' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & "' " & "  and tran_type = '" & vVar_98 & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016fa9e0 @ 0x016fa9e0]
vVar_120;
-- VB6 Expression: vVar_120

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016fa9e0 @ 0x016fa9e0]
select * from trantypeser;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm :: Proc_016fa9e0 @ 0x016fa9e0]
where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_016fec60 @ 0x016fec60]
select * from opbill where bt = 'JV'   and acc_code = '${txt_op_flag.Value}' order by vchno;
-- VB6 Expression: "select * from opbill " & "where bt = 'JV' " & "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_016fec60 @ 0x016fec60]
${Me}where bt = '" & IIf(0, "PU", "SL") & "'   and acc_code = '${txt_op_flag.Value}' order by vchno;
-- VB6 Expression: Me & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_016ffd00 @ 0x016ffd00]
[Recordset.Find] "name = '${ctl_364.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_364.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_017000d0 @ 0x017000d0]
[Recordset.Find] "tran_type = '${0!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & 0!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_017000d0 @ 0x017000d0]
[Recordset.Find] "vchno = '${ctl_36c.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_36c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01700630 @ 0x01700630]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.amount from opbill a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = 'JV'   and a.bt = c.bt   and a.tran_type = c.tran_type;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.amount " & "from opbill a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01700630 @ 0x01700630]
${Me}where a.acc_code = b.acc_code   and a.bt = '" & IIf(0, "SL", "PU") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${ctl_354.Value}'   and a.acc_code = '${ctl_358.Value}'   and trim(vchno) = '${cbo_304.Text}'   and trim(refno) = '${cbo_30c.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: Me & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & ctl_354.Value & "' " & "  and a.acc_code = '" & ctl_358.Value & "' " & "  and trim(vchno) = '" & cbo_304.Text & "' " & "  and trim(refno) = '" & cbo_30c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01701d80 @ 0x01701d80]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
Select * from accmst where acc_type In ('" & IIf(0, "02','52", "01','51") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
Select * from agentmst order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
select * from opbill order by bt,vchdate,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
select * from opbill where bt = 'JV' order by acc_code,tran_type,vchno;
-- VB6 Expression: "select * from opbill " & "where bt = 'JV' " & "order by acc_code,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
${CrystalReport1}where bt = '" & IIf(0, "PU", "SL") & "' order by acc_code,tran_type,vchno;
-- VB6 Expression: CrystalReport1 & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by acc_code,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
Select * from trantype where bt = 'JV' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01702eb0 @ 0x01702eb0]
${ctl_36c}where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: ctl_36c & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01704a40 @ 0x01704a40]
select * from opbill where bt = 'JV'   and acc_code = '${txt_op_flag.Value}' order by vchno;
-- VB6 Expression: "select * from opbill " & "where bt = 'JV' " & "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01704a40 @ 0x01704a40]
select * from opbill where bt = '" & IIf(0, "PU", "SL") & "'   and acc_code = '${txt_op_flag.Value}' order by vchno;
-- VB6 Expression: "select * from opbill " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & txt_op_flag.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01706f30 @ 0x01706f30]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01706f30 @ 0x01706f30]
[Recordset.Find] "vchno = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01707f60 @ 0x01707f60]
[Recordset.Find] "tran_type = '${cbo_uid!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & cbo_uid!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01707f60 @ 0x01707f60]
[Recordset.Find] "vchno = '${cbo_uid.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01708b50 @ 0x01708b50]
[Recordset.Find] "tran_type = '${ctl_364!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_364!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01708b50 @ 0x01708b50]
[Recordset.Find] "vchno = '${vVar_34.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_34.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01709b10 @ 0x01709b10]
select * from billhist where bt = 'JV'   and vchno = '${cbo_uid.Text}';
-- VB6 Expression: "select * from billhist " & "where bt = 'JV' " & "  and vchno = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_01709b10 @ 0x01709b10]
vVar_12c & vVar_cc;
-- VB6 Expression: vVar_12c & vVar_cc

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_0170b730 @ 0x0170b730]
[Recordset.Find] "tran_type = '${ctl_35c.Reset}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_35c.Reset & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_0170b730 @ 0x0170b730]
[Recordset.Find] "vchno = '${cbo_uid.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_0170da30 @ 0x0170da30]
select * from billhist where bt = 'JV'   and vchno = '${cbo_uid.Text}';
-- VB6 Expression: "select * from billhist " & "where bt = 'JV' " & "  and vchno = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmOpBill.frm :: Proc_0170da30 @ 0x0170da30]
vVar_130 & vVar_d0;
-- VB6 Expression: vVar_130 & vVar_d0

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176f0d0 @ 0x0176f0d0]
[Recordset.Find] "acc_code = '${CrystalReport_47c!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_47c!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176f520 @ 0x0176f520]
select * from addr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176f740 @ 0x0176f740]
select * from addr where acc_code = '${cbo_Name!acc_code}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & cbo_Name!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176fcd0 @ 0x0176fcd0]
[Recordset.Find] CrystalReport_47c.Value;
-- VB6 Expression: [Recordset.Find] CrystalReport_47c.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176fcd0 @ 0x0176fcd0]
[Recordset.Find] CStr(Val(CrystalReport_474!agentcode));
-- VB6 Expression: [Recordset.Find] CStr(Val(CrystalReport_474!agentcode))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0176fcd0 @ 0x0176fcd0]
[Recordset.Find] "acc_code = '${mField_4c!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_4c!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01776580 @ 0x01776580]
[Recordset.Find] "name = '${CrystalReport_498.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_498.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017781b0 @ 0x017781b0]
select * from chh where chno = '" & Left("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ", Len("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ")) & "';
-- VB6 Expression: "select * from chh " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017781b0 @ 0x017781b0]
select * from chl where chno = '" & Left("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ", Len("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ")) & "'   and line_no = " & CStr("select * from chl where chno = '" & Left("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ", Len("(b.chno = '${txt_4b0.Value}' and b.line_no = ${CStr(Val(txt_4b0.Value))}) OR ")) & "'   and line_no = ") & ";
-- VB6 Expression: "select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = " & CStr("select * from chl " & "where chno = '" & Left("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ", Len("(b.chno = '" & txt_4b0.Value & "' " & "and b.line_no = " & CStr(Val(txt_4b0.Value)) & ") OR ")) & "' " & "  and line_no = ") & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017781b0 @ 0x017781b0]
[Recordset.Find] "itemcode = ${mField_d0!itemcode};
-- VB6 Expression: [Recordset.Find] "itemcode = " & mField_d0!itemcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
select * from priselist where bt = '${mField_274}'   and acc_code = '${mField_314}'   and itemcode = ${CrystalReport_4b4.Value};
-- VB6 Expression: "select * from priselist " & "where bt = '" & mField_274 & "' " & "  and acc_code = '" & mField_314 & "' " & "  and itemcode = " & CrystalReport_4b4.Value & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
select a.* from priselist a, accmst b where a.bt = '${mField_274}'   and a.acc_code = b.acc_code   and b.grp_code = '${mField_31c}'   and itemcode = ${CrystalReport_4b4.Value} order by format(lstdate,'yyyymmdd');
-- VB6 Expression: "select a.* from priselist a, accmst b " & "where a.bt = '" & mField_274 & "' " & "  and a.acc_code = b.acc_code " & "  and b.grp_code = '" & mField_31c & "' " & "  and itemcode = " & CrystalReport_4b4.Value & " " & "order by format(lstdate,'yyyymmdd')"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
select * from catmast where catno =;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
select a.vchdate,b.unit_rate;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
where a.bt = b.bt;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0177be30 @ 0x0177be30]
order by a.vchdate;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01783050 @ 0x01783050]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01783050 @ 0x01783050]
[Recordset.Find] "acc_code = '${mField_230}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_230 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranType_Validate @ 0x01783580]
[Recordset.Find] "name = '${CrystalReport_470.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_470.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranType_Validate @ 0x01783580]
select * from addons where format(addons,'00') in (${mField_2d0}) order by disp_sr;
-- VB6 Expression: "select * from addons " & "where format(addons,'00') in (" & mField_2d0 & ") " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranType_Validate @ 0x01783580]
select * from addons where addons = -1 order by disp_sr;
-- VB6 Expression: "select * from addons " & "where addons = -1 " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranType_Validate @ 0x01783580]
select * from remmstP where bt = '${mField_274}'   and tran_type = '${vVar_40}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranTypeFind_Validate @ 0x01785ac0]
[Recordset.Find] "name = '${CrystalReport_4c0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4c0.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranTypeFind_Validate @ 0x01785ac0]
Select * from pth_po where bt = '${mField_274}'   and tran_type = '${vVar_40}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: cboTranTypeFind_Validate @ 0x01785ac0]
mField_e4;
-- VB6 Expression: mField_e4

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01786de0 @ 0x01786de0]
[Recordset.Find] "unit = '${CrystalReport_4b8.Value}';
-- VB6 Expression: [Recordset.Find] "unit = '" & CrystalReport_4b8.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01787320 @ 0x01787320]
[Recordset.Find] "tran_type = '${ctl_4bc!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_4bc!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01787320 @ 0x01787320]
[Recordset.Find] "vchno = '${ctl_4bc.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_4bc.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01787320 @ 0x01787320]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017881f0 @ 0x017881f0]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from pth_po a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '${mField_274}'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport1.Value}'   and a.acc_code = '${CrystalReport_468.Value}'   and trim(vchno) = '${cbo_314.Text}'   and trim(refno) = '${cbo_30c.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from pth_po a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & mField_274 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport1.Value & "' " & "  and a.acc_code = '" & CrystalReport_468.Value & "' " & "  and trim(vchno) = '" & cbo_314.Text & "' " & "  and trim(refno) = '" & cbo_30c.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01789640 @ 0x01789640]
delete from billprnh;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01789640 @ 0x01789640]
select * from billprnh;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0178b860 @ 0x0178b860]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0178c630 @ 0x0178c630]
select * from addons where format(addons,'00') in (" & Left("'${Mid(mRsTemp!line_addons, 1, 2)}',", Len("'${Mid(mRsTemp!line_addons, 1, 2)}',")) & ") order by disp_sr;
-- VB6 Expression: "select * from addons " & "where format(addons,'00') in (" & Left("'" & Mid(mRsTemp!line_addons, 1, 2) & "',", Len("'" & Mid(mRsTemp!line_addons, 1, 2) & "',")) & ") " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0178c630 @ 0x0178c630]
select * from addons where addons = -1 order by disp_sr;
-- VB6 Expression: "select * from addons " & "where addons = -1 " & "order by disp_sr"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_KeyDown @ 0x0178d2f0]
[Recordset.Find] "name = '${CrystalReport_4b4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4b4.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_KeyDown @ 0x0178d2f0]
[Recordset.Find] "acc_code = '${IIf(0, vVar_44, vVar_50)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & IIf(0, vVar_44, vVar_50) & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_KeyDown @ 0x0178d2f0]
[Recordset.Find] "acc_code = '${IIf(0, 0, 0)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & IIf(0, 0, 0) & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_KeyDown @ 0x0178d2f0]
[Recordset.Find] "name = '${CrystalReport_4a0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4a0.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from addr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from addons where trim(fieldname) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'GVAT'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
mField_e4;
-- VB6 Expression: mField_e4

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from addons where trim(name) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'GVAT'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from control;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'PRISELST';
-- VB6 Expression: [Recordset.Find] "prog_name = 'PRISELST'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'BARCODE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'BARCODE'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'RATEDEC';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RATEDEC'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "Series = 'PO';
-- VB6 Expression: [Recordset.Find] "Series = 'PO'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'PUITVAL';
-- VB6 Expression: [Recordset.Find] "prog_name = 'PUITVAL'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'CALC-RATE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'CALC-RATE'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'LINE-ADDON';
-- VB6 Expression: [Recordset.Find] "prog_name = 'LINE-ADDON'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
[Recordset.Find] "prog_name = 'TAXINVNO';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TAXINVNO'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from pth_po where bt = '${mField_274}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from infrem where bt = '${mField_274}' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & mField_274 & "' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from ptl_po where bt = '${mField_274}' order by vchno;
-- VB6 Expression: "Select * from ptl_po " & "where bt = '" & mField_274 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where (acc_type = '03' or acc_type = '04')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where (acc_type <= '04' or acc_type = '51' or acc_type = '52')   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where (acc_type = '02' or acc_type = '01'        or acc_type = '52' or acc_type = '51')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type = '01' " & "       or acc_type = '52' or acc_type = '51') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where (acc_type = '" & IIf(0, "01", "02") & "'        or acc_type = '" & IIf(0, "03'", "04'") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '" & IIf(0, "01", "02") & "' " & "       or acc_type = '" & IIf(0, "03'", "04'") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where final_grp = 'A000000004'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = 'A000000004' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from accmst where final_grp = 'A000000003'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = 'A000000003' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from trantype where bt = '${mField_274}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & mField_274 & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from item where isnull(status) or status = 1 order by name;
-- VB6 Expression: "select * from item " & "where isnull(status) or status = 1 " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from agentmst order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from Transport order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from unitmst order by Unit;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from taxcode order by taxcode;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
update addons set acc_code = '' where len(acc_code) < 8;
-- VB6 Expression: "update addons " & "set acc_code = '' " & "where len(acc_code) < 8"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
update addons set acc_code_sl = '' where len(acc_code_sl) < 8;
-- VB6 Expression: "update addons " & "set acc_code_sl = '' " & "where len(acc_code_sl) < 8"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from AddOns where addons = 99;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from AddOns order by disp_sr;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from AddOns order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from AddOns1 order by name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from PTH_PO where bt = '${mField_274}' order by vchno;
-- VB6 Expression: "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from PTHL_PO where bt = '${mField_274}' order by id_no,vchno;
-- VB6 Expression: "Select * from PTHL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from PTL_PO where bt = '${mField_274}' order by id_no,vchno,line_no;
-- VB6 Expression: "Select * from PTL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno,line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
Select * from PTLL_PO where bt = '${mField_274}' order by id_no,vchno,line_no,line;
-- VB6 Expression: "Select * from PTLL_PO " & "where bt = '" & mField_274 & "' " & "order by id_no,vchno,line_no,line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Form_Load @ 0x01794270]
select * from trantype where tran_type = '98'   and bt = '${mField_274}';
-- VB6 Expression: "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & mField_274 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0179e8e0 @ 0x0179e8e0]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: msfAdj_LeaveCell @ 0x017a1b80]
[Recordset.Find] "Addons = ${CStr(Val(ctl_49c.Value))};
-- VB6 Expression: [Recordset.Find] "Addons = " & CStr(Val(ctl_49c.Value))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: msfAdjL_Click @ 0x017aab60]
[Recordset.Find] "name = '${CrystalReport_490.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_490.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017b0b10 @ 0x017b0b10]
update chl set status = 'O' where chno = '${txt_4b0.Value}'   and line_no = ${CStr(Val(txt_4b0.Value))};
-- VB6 Expression: "update chl " & "set status = 'O' " & "where chno = '" & txt_4b0.Value & "' " & "  and line_no = " & CStr(Val(txt_4b0.Value))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017b88b0 @ 0x017b88b0]
[Recordset.Find] "name = '${CrystalReport_4a0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_4a0.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017c0700 @ 0x017c0700]
[Recordset.Find] "id_no = '${cbo_uid.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ca840 @ 0x017ca840]
Select * from PTH_PO where bt = '${mField_274}'   and refno = '${cbo_refno.Text}'   and tran_type = '${mRsTemp!tran_type}' and  acc_Code = '${CrystalReport_47c.ReportFileName}';
-- VB6 Expression: "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and refno = '" & cbo_refno.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' and  acc_Code = '" & CrystalReport_47c.ReportFileName & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: txtValue_LostFocus @ 0x017cc4a0]
mField_e4;
-- VB6 Expression: mField_e4

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: txtValue_LostFocus @ 0x017cc4a0]
select * from pthl_po where bt = '${mField_274}'   and tran_type = '${txt_Value}'   and vchno = '${cbo_no_1.Text}' order by line;
-- VB6 Expression: "select * from pthl_po " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & txt_Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: txtValue_LostFocus @ 0x017cc4a0]
[Recordset.Find] "addons = ${txt_Value};
-- VB6 Expression: [Recordset.Find] "addons = " & txt_Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: txtValue_LostFocus @ 0x017cc4a0]
where chno = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017dcd80 @ 0x017dcd80]
select * from trantypeser where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and ser_val = '" & Format(ctl_358.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and ser_val = '" & Format(ctl_358.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017dcd80 @ 0x017dcd80]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_358.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_358.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017debf0 @ 0x017debf0]
Select * from PTH_PO where bt = '${mField_274}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from PTH_PO " & "where bt = '" & mField_274 & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Edit_Pro @ 0x017e1d60]
[Recordset.Find] "acc_code = '${mField_230}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_230 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e2e90 @ 0x017e2e90]
[Recordset.Find] "prog_name = 'TAXINVNO';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TAXINVNO'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e2e90 @ 0x017e2e90]
vVar_120;
-- VB6 Expression: vVar_120

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e2e90 @ 0x017e2e90]
select * from trantypeser;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e2e90 @ 0x017e2e90]
where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
${[Recordset.Find] 15 & CrystalReport_47c.Value}';
-- VB6 Expression: [Recordset.Find] 15 & CrystalReport_47c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
Select * from pth_po where TAX_INV_NO = '${vVar_98.Text}'   and bt = '${mField_274}'   and NOT (vchno = '${vVar_9c.Text}'   and tran_type = '${mRsTemp!tran_type};
-- VB6 Expression: "Select * from pth_po " & "where TAX_INV_NO = '" & vVar_98.Text & "' " & "  and bt = '" & mField_274 & "' " & "  and NOT (vchno = '" & vVar_9c.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & " "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
CrystalReport_47c;
-- VB6 Expression: CrystalReport_47c

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
txt_4b0.Value;
-- VB6 Expression: txt_4b0.Value

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
[Recordset.Find] "Prog_name = '${vVar_1cc}';
-- VB6 Expression: [Recordset.Find] "Prog_name = '" & vVar_1cc & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
[Recordset.Find] "tran_type = '${mRsCheck}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsCheck & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
[Recordset.Find] "name = '${vVar_98.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & vVar_98.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
[Recordset.Find] "vchno = '${vVar_98.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_98.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
Select * from PTH_PO;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
where bt = ';

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017e4ee0 @ 0x017e4ee0]
order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "acc_code = '${mField_6c!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_6c!acc_code & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "tran_type = '${mField_6c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_6c!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "id_no = '${ctl_480.WindowTitle}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & ctl_480.WindowTitle & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "agentcode = ${mField_6c!agentcode};
-- VB6 Expression: [Recordset.Find] "agentcode = " & mField_6c!agentcode

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "transportcode = ${CStr(Val(mField_6c!TransportCode))};
-- VB6 Expression: [Recordset.Find] "transportcode = " & CStr(Val(mField_6c!TransportCode))

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "id_no = '${cbo_uid.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_uid.Text & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
select a.*,b.name,b.calc_on from pthl_po a, addons b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons   and a.addons <> 99 order by line;
-- VB6 Expression: "select a.*,b.name,b.calc_on from pthl_po a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & "  and a.addons <> 99 " & "order by line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
select a.*,b.name," & IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & " AS ACC_CODE1,b.calc_on from ptll_po a, addons b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons order by a.line_no,a.line;
-- VB6 Expression: "select a.*,b.name," & IIf(("SL" = mField_6c!bt Or "CN" = mField_6c!bt), "b.acc_code_sl", "b.acc_code") & " AS ACC_CODE1,b.calc_on " & "from ptll_po a, addons b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons " & "order by a.line_no,a.line"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
select a.*,b.name from pthl1 a, addons1 b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
select a.*,b.name from ptl_po a, item b where a.bt = '${mField_6c!bt}'   and a.id_no = '${mField_6c!id_no}'   and a.itemcode = b.itemcode order by line_no;
-- VB6 Expression: "select a.*,b.name from ptl_po a, item b " & "where a.bt = '" & mField_6c!bt & "' " & "  and a.id_no = '" & mField_6c!id_no & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017ea8a0 @ 0x017ea8a0]
[Recordset.Find] "addons = ${mField_a8!addons};
-- VB6 Expression: [Recordset.Find] "addons = " & mField_a8!addons

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017fafb0 @ 0x017fafb0]
[Recordset.Find] "name = '${CrystalReport_47c!Name}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_47c!Name & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017fafb0 @ 0x017fafb0]
[Recordset.Find] "Name = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "Name = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017fafb0 @ 0x017fafb0]
[Recordset.Find] "itemcode = ${mRsTemp!tran_type};
-- VB6 Expression: [Recordset.Find] "itemcode = " & mRsTemp!tran_type

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_017fafb0 @ 0x017fafb0]
[Recordset.Find] "tran_type = '${mField_6c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_6c!tran_type & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180a2d0 @ 0x0180a2d0]
select * from PTL_PO where bt = '${vVar_54}'   and id_no = '${vVar_a4}';
-- VB6 Expression: "select * from PTL_PO " & "where bt = '" & vVar_54 & "' " & "  and id_no = '" & vVar_a4 & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180a2d0 @ 0x0180a2d0]
delete from ptll_po where bt = '${vVar_54}'   and tran_type = '${vVar_a4}'   and vchno = '${vVar_e4}';
-- VB6 Expression: "delete from ptll_po " & "where bt = '" & vVar_54 & "' " & "  and tran_type = '" & vVar_a4 & "' " & "  and vchno = '" & vVar_e4 & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180c820 @ 0x0180c820]
[Recordset.Find] "name = '${CrystalReport_484.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_484.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
delete from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
delete from billmp9;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
8;
-- VB6 Expression: 8

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
select * from infrem where bt = '${mField_274}'   and tran_type = ''   and vchno = '' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "' " & "order by remCode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
select * from billprn;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
select * from billprnH;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
select * from billmp9;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
Select * from pth_po;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
Select a.*,b.name from ptl_po a, item b;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
order by bt,vchno,b.name;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_0180cbb0 @ 0x0180cbb0]
Select a.*,b.name from pthl_po a, addons b;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01812900 @ 0x01812900]
select * from remmstP where bt = '${mField_274}'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & mField_274 & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
Select * from pth_po where bt = '${mField_274}'   and id_no = '${pArg1}' order by bt,vchno;
-- VB6 Expression: "Select * from pth_po " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
Select a.*,b.name,b.hsn_code from ptl_po a, item b where bt = '${mField_274}'   and a.id_no = '${pArg1}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name,b.hsn_code " & "from ptl_po a, item b " & "where bt = '" & mField_274 & "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
Select a.*,b.name from pthl_po a, addons b where bt = '${mField_274}'   and a.id_no = '${pArg1}'   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl_po a, addons b " & "where bt = '" & mField_274 & "' " & "  and a.id_no = '" & pArg1 & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
select * from accmst where acc_code = '${rs_38!acc_code}';
-- VB6 Expression: "select * " & "from accmst " & "where acc_code = '" & rs_38!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
select * from addr where acc_code = '${rs_38!acc_code}';
-- VB6 Expression: "select * " & "from addr " & "where acc_code = '" & rs_38!acc_code & "' "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
Select * from infrem where bt = '${mField_274}'   and id_no = '${pArg1}' order by bt,vchno;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & mField_274 & "' " & "  and id_no = '" & pArg1 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPO.frm :: Proc_01816f60 @ 0x01816f60]
[Recordset.Find] "vchno = '${rs_38!VchNo}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & rs_38!VchNo & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmPOInq.frm :: Proc_0181fa40 @ 0x0181fa40]
select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname from pth_po a, ptl_po b, item c, accmst d where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.itemcode = c.itemcode   and a.acc_code = d.acc_code   and a.bt = '${mRsCheck}'   and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "'   and b.tran_qty <= b.rec_qty order by b.vchno,b.line_no;
-- VB6 Expression: "select b.vchno,b.line_no,b.itemcode,c.name as Iname,b.unit,b.tran_qty,b.unit_rate,b.value,b.rec_qty,a.vchdate,a.refno,a.refdate,a.acc_code,d.name as pname " & "from pth_po a, ptl_po b, item c, accmst d " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.itemcode " & "  and a.acc_code = d.acc_code " & "  and a.bt = '" & mRsCheck & "' " & "  and format(a.vchdate,'yyyymmdd') >= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tran_qty <= b.rec_qty " & "order by b.vchno,b.line_no"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_01837bf0 @ 0x01837bf0]
delete from ldr1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_01837bf0 @ 0x01837bf0]
select * from ldr1;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_01837bf0 @ 0x01837bf0]
select * from accmst where grp_code = '${ctl_33c.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_33c.Value & "'"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_01837bf0 @ 0x01837bf0]
select a.* from accmst a,ldr1 b where a.acc_code = b.acc_code   and cl_bal <> 0   and grp_flag <> 'Y'   and a.cl_dbcr = 'D'   and a.cl_dbcr = 'C' order by a.name;
-- VB6 Expression: "select a.* from accmst a,ldr1 b " & "where a.acc_code = b.acc_code " & "  and cl_bal <> 0 " & "  and grp_flag <> 'Y' " & "  and a.cl_dbcr = 'D' " & "  and a.cl_dbcr = 'C' " & "order by a.name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183afe0 @ 0x0183afe0]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183afe0 @ 0x0183afe0]
select * from accmst;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183afe0 @ 0x0183afe0]
Select * from accgrp order by name;
-- VB6 Expression: "Select * from accgrp " & "order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from comcredeb;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from accmst   order by name;
-- VB6 Expression: "select * from accmst " & "  order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from accbom;

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from accmst where grp_flag <> 'Y'   order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "  order by name"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
SELECT eff.Acc_Code,Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT,        Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT From eff where format(vchdate,'yyyymmdd') between '" & Format(ctl_348.Value, "yyyymmdd") & "' and '" & Format(ctl_344.Value, "yyyymmdd") & "' GROUP BY eff.Acc_Code;
-- VB6 Expression: "SELECT eff.Acc_Code,Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & "       Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT " & "From eff " & "where format(vchdate,'yyyymmdd') between '" & Format(ctl_348.Value, "yyyymmdd") & "' and '" & Format(ctl_344.Value, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select acc_code,sum(balance) as BAL from comcredeb group by acc_code having sum(balance) < 0 having sum(balance) > 0;
-- VB6 Expression: "select acc_code,sum(balance) as BAL " & "from comcredeb " & "group by acc_code " & "having sum(balance) < 0 " & "having sum(balance) > 0 "

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
delete from comcredeb where acc_code = '${255}';
-- VB6 Expression: "delete from comcredeb " & "where acc_code = '" & 255 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00751d50 @ 0x00751d50]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y'   and (acc_type = '04') order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "  and (acc_type = '04') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00751d50 @ 0x00751d50]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y'   and (acc_type = '03') order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "  and (acc_type = '03') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00752630 @ 0x00752630]
[Recordset.Find] "name = '${ctl_358.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_358.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00756d40 @ 0x00756d40]
${vVar_38 & ctl_348!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: vVar_38 & ctl_348!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00756d40 @ 0x00756d40]
Select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00756d40 @ 0x00756d40]
where bt = 'CB';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_007574c0 @ 0x007574c0]
[Recordset.Find] "tran_type = '${txt_32c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & txt_32c!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_007574c0 @ 0x007574c0]
[Recordset.Find] "vchno = '${ctl_34c.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_34c.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
select * from control;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from inf where bt = 'CB' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'CB' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from infrem where bt = 'CB' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = 'CB' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from eff where bt = 'CB' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'CB' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from effline where bt = 'CB' order by vchno;
-- VB6 Expression: "Select * from effline " & "where bt = 'CB' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y'   and (acc_type = '03' or acc_type = '04') order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "  and (acc_type = '03' or acc_type = '04') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00758e80 @ 0x00758e80]
Select * from trantype where BT = 'CB' order by name;
-- VB6 Expression: "Select * from trantype " & "where BT = 'CB' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_0075a890 @ 0x0075a890]
[Recordset.Find] "name = '${ctl_358.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_358.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_0075c570 @ 0x0075c570]
[Recordset.Find] "id_no = '${cbo_314.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_314.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_0075eb60 @ 0x0075eb60]
delete from effline where bt = '${cbo_no_1}'   and id_no = '${vVar_a4}';
-- VB6 Expression: "delete from effline " & "where bt = '" & cbo_no_1 & "' " & "  and id_no = '" & vVar_a4 & "' " & " "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00761290 @ 0x00761290]
Select * from inf where bt = 'CB'   and vchno = ''   and tran_type = 'Zero amount Transaction . . . Can't save' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'CB' " & "  and vchno = '" & "' " & "  and tran_type = '" & "Zero amount Transaction . . . Can't save" & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00761290 @ 0x00761290]
delete * from infrem where bt = 'CB'   and id_no = 'Zero amount Transaction . . . Can't save';
-- VB6 Expression: "delete * from infrem " & "where bt = 'CB' " & "  and id_no = '" & "Zero amount Transaction . . . Can't save" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00761290 @ 0x00761290]
delete * from effline where bt = 'CB'   and id_no = '';
-- VB6 Expression: "delete * from effline " & "where bt = 'CB' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00763f40 @ 0x00763f40]
select * from eff where bt = 'CB'   and id_no = '';
-- VB6 Expression: "select * from eff " & "where bt = 'CB' " & "  and id_no = '" & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_00763f40 @ 0x00763f40]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_0076c0f0 @ 0x0076c0f0]
select * from remmst where bt = 'CB'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmst " & "where bt = 'CB' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankCash.frm :: Proc_0076c0f0 @ 0x0076c0f0]
select * from remmstP where bt = 'CB'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = 'CB' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_008138b0 @ 0x008138b0]
[Recordset.Find] "name = '${ctl_328.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_00814300 @ 0x00814300]
Select * from accmst where acc_type = '03' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '03' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_008148d0 @ 0x008148d0]
select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,b.refno from effline a, inf b, accmst c, eff d where b.acc_code = '${ctl_328.Value}'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "'   and c.acc_code = a.acc_code order by format(b.vchdate,'yyyymmdd'),b.bt,b.refno,a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno;
-- VB6 Expression: "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,b.refno " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & ctl_328.Value & "' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and c.acc_code = a.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.refno,a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_008148d0 @ 0x008148d0]
select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no from opbank a, accmst b where a.acc_code2 = b.acc_code   and a.acc_code = '${ctl_328.Value}'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno;
-- VB6 Expression: "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no " & "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081b3b0 @ 0x0081b3b0]
update opbank set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081b3b0 @ 0x0081b3b0]
update opbank set bankdate = '${ctl_320.Text}' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: "update opbank " & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081b3b0 @ 0x0081b3b0]
update effline set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: "update effline " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081b3b0 @ 0x0081b3b0]
update effline set bankdate = '${ctl_320.Text}' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: "update effline " & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081caf0 @ 0x0081caf0]
update opbank set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081caf0 @ 0x0081caf0]
${vVar_90}update opbank set bankdate = '' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: vVar_90 & "update opbank " & "set bankdate = '" & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081caf0 @ 0x0081caf0]
update effline set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: "update effline " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081caf0 @ 0x0081caf0]
${vVar_90}update effline set bankdate = '' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: vVar_90 & "update effline " & "set bankdate = '" & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081e860 @ 0x0081e860]
update opbank set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081e860 @ 0x0081e860]
${100}set bankdate = '${ctl_320.Text}' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code2 = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}'   and acc_code = '${ctl_328.Value}';
-- VB6 Expression: 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081e860 @ 0x0081e860]
update effline set bankdate = null where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: "update effline " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_0081e860 @ 0x0081e860]
${100}set bankdate = '${ctl_320.Text}' where bt = '${ctl_324.Value}'   and vchno = '${ctl_324.Value}'   and acc_code = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}'   and chqno = '${ctl_324.Value}';
-- VB6 Expression: 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_00820d40 @ 0x00820d40]
SELECT Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT,        Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT From eff where acc_code = '${ctl_328.Value}'  and format(vchdate,'yyyymmdd') < '" & Format(ctl_318.Text, "yyyymmdd") & "';
-- VB6 Expression: "SELECT Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & "       Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT " & "From eff " & "where acc_code = '" & ctl_328.Value & "'" & "  and format(vchdate,'yyyymmdd') < '" & Format(ctl_318.Text, "yyyymmdd") & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_00820d40 @ 0x00820d40]
select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type from effline a, inf b, accmst c, eff d where b.acc_code = '${ctl_328.Value}'   and a.bt <> 'CB'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "';
-- VB6 Expression: "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & ctl_328.Value & "' " & "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_00820d40 @ 0x00820d40]
${mField_48}union select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type from effline a, inf b, accmst c, eff d where d.acc_code = '${ctl_328.Value}'   and a.bt = 'CB'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "';
-- VB6 Expression: mField_48 & "union " & "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & ctl_328.Value & "' " & "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm :: Proc_00820d40 @ 0x00820d40]
${mField_48}union select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type from opbank a, accmst b where a.acc_code2 = b.acc_code   and a.acc_code = '${ctl_328.Value}'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate)) order by 1,4,7,3,4;
-- VB6 Expression: mField_48 & "union " & "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00823000 @ 0x00823000]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00823000 @ 0x00823000]
Select * from accmst where acc_type in ('" & IIf(0, "01','51", "02','52") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('" & IIf(0, "01','51", "02','52") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00823460 @ 0x00823460]
select * from OpBank where bt = '" & IIf(0, "RE", "PA") & "'   and acc_code = '${ctl_364.Value}'   and acc_code2 = '${ctl_35c.Value}' order by vchno;
-- VB6 Expression: "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and acc_code = '" & ctl_364.Value & "' " & "  and acc_code2 = '" & ctl_35c.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008246a0 @ 0x008246a0]
[Recordset.Find] "name = '${ctl_360.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_360.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00824b40 @ 0x00824b40]
[Recordset.Find] "tran_type = '${0!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & 0!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00824b40 @ 0x00824b40]
[Recordset.Find] "vchno = '${ctl_368.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_368.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008250a0 @ 0x008250a0]
select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt from opbank a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '" & IIf(0, "RE", "PA") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${ctl_348.Value}'   and a.acc_code = '${ctl_34c.Value}'   and trim(vchno) = '${cbo_30c.Text}'   and trim(chqno) = '${cbo_304.Text}' order by format(vchdate,'yyyymmdd'),vchno,chqno;
-- VB6 Expression: "select a.tran_type,c.name,'0' as id_no,a.vchno,a.vchdate,a.chqno,a.chqdate,b.name,a.tran_amt " & "from opbank a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & "  and trim(vchno) = '" & cbo_30c.Text & "' " & "  and trim(chqno) = '" & cbo_304.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,chqno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_00826770 @ 0x00826770]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008279b0 @ 0x008279b0]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008279b0 @ 0x008279b0]
Select * from accmst where acc_type in ('" & IIf(0, "01','51", "02','52") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('" & IIf(0, "01','51", "02','52") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008279b0 @ 0x008279b0]
Select * from accmst where acc_type = '03' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '03' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008279b0 @ 0x008279b0]
select * from OpBank where bt = '" & IIf(0, "RE", "PA") & "' order by bt,tran_type,vchno;
-- VB6 Expression: "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008279b0 @ 0x008279b0]
Select * from trantype where bt = '" & IIf(0, "RE", "PA") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_008291e0 @ 0x008291e0]
select * from OpBank where bt = '" & IIf(0, "RE", "PA") & "'   and acc_code = '${ctl_35c.Value}' order by vchno;
-- VB6 Expression: "select * from OpBank " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and acc_code = '" & ctl_35c.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_0082b210 @ 0x0082b210]
[Recordset.Find] "vchno = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_0082c1b0 @ 0x0082c1b0]
[Recordset.Find] "vchno = '${cbo_VchNo.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_VchNo.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpBank.frm :: Proc_0082c960 @ 0x0082c960]
[Recordset.Find] "vchno = '${cbo_VchNo.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_VchNo.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d75e0 @ 0x008d75e0]
delete from ldr1;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d75e0 @ 0x008d75e0]
[Recordset.Find] 0;
-- VB6 Expression: [Recordset.Find] 0

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d8f30 @ 0x008d8f30]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d8f30 @ 0x008d8f30]
select * from ldr1 order by acc_code;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d8f30 @ 0x008d8f30]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008d8f30 @ 0x008d8f30]
Select * from accmst where grp_flag <> 'Y'   and acc_type = '03'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
select * from effline order by bt,tran_type,vchno;
-- VB6 Expression: "select * from effline " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
${ctl_35c.Text} yyyymmdd select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno ${vVar_1b0}';
-- VB6 Expression: ctl_35c.Text & " " & "yyyymmdd" & " " & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & " " & vVar_1b0 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008dafb0 @ 0x008dafb0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008e3b10 @ 0x008e3b10]
select * from effline order by bt,tran_type,vchno;
-- VB6 Expression: "select * from effline " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008e3b10 @ 0x008e3b10]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008e3b10 @ 0x008e3b10]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008e3b10 @ 0x008e3b10]
select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,b.line_no from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "'   and b.bt = '${mField_68}' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & mField_68 & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008e3b10 @ 0x008e3b10]
select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = 'yyyymmdd'   and acc_code2 = 'select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,b.line_no from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "'   and b.bt = '';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & "yyyymmdd" & "' " & "  and acc_code2 = '" & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and b.bt = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008ecca0 @ 0x008ecca0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type = '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type = '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankRecPay.frm :: Proc_008ecca0 @ 0x008ecca0]
${vVar_1c & vVar_18}  and (acc_type = '04' or acc_type = '03')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac78e0 @ 0x00ac78e0]
delete from ldr1;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac78e0 @ 0x00ac78e0]
[Recordset.Find] "Name = '';
-- VB6 Expression: [Recordset.Find] "Name = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac8c00 @ 0x00ac8c00]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac8c00 @ 0x00ac8c00]
select * from ldr1 order by acc_code;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac8c00 @ 0x00ac8c00]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ac8c00 @ 0x00ac8c00]
Select * from accmst where grp_flag <> 'Y'   and acc_type = '03'    and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type = '03'  " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
delete from tmpbrp;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
select * from tmpbrp order by bt,tran_type,acc_code;
-- VB6 Expression: "select * from tmpbrp " & "order by bt,tran_type,acc_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE from effline a, inf b, accmst c, eff d where b.acc_code = '${mRsCheck!acc_code}'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.acc_code = d.acc_code   and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' order by a.bt,b.vchdate;
-- VB6 Expression: "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.acc_code = d.acc_code " & "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "order by a.bt,b.vchdate"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE from effline a, inf b, accmst c, eff d where b.acc_code = '${mRsCheck!acc_code}'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' order by a.bt,b.vchdate;
-- VB6 Expression: "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(a.chqdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "order by a.bt,b.vchdate"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE from effline a, inf b, accmst c, eff d where b.acc_code = '${mRsCheck!acc_code}'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' order by a.bt,b.vchdate;
-- VB6 Expression: "select a.*,(d.tran_amt) as tran_amt,b.vchdate,c.name,(b.tran_type) as TRANTYPE " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "order by a.bt,b.vchdate"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type from effline a, inf b, accmst c, eff d where b.acc_code = '${mRsCheck!acc_code}'   and a.bt <> 'CB'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' union select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type from effline a, inf b, accmst c, eff d where d.acc_code = '${mRsCheck!acc_code}'   and a.bt = 'CB'   and a.bt = b.bt   and a.vchno = b.vchno   and a.id_no = d.id_no   and a.bt = d.bt   and a.vchno = d.vchno   and b.tran_type = d.tran_type   and a.line_no = d.line_no   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate))   and c.acc_code = a.acc_code   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' union select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type from opbank a, accmst b where a.acc_code2 = b.acc_code   and a.acc_code = '${mRsCheck!acc_code}'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "'         or trim(a.bankdate) = '' or isnull(a.bankdate)) order by 1,4,7,3,4;
-- VB6 Expression: "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & mRsCheck!acc_code & "' " & "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & mRsCheck!acc_code & "' " & "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "union " & "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & mRsCheck!acc_code & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
[Recordset.Find] "BT = 'PA';
-- VB6 Expression: [Recordset.Find] "BT = 'PA'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00aca820 @ 0x00aca820]
[Recordset.Find] "BT = 'RE';
-- VB6 Expression: [Recordset.Find] "BT = 'RE'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ad15c0 @ 0x00ad15c0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code = '${vVar_b4}'   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code = '" & vVar_b4 & "' " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ad15c0 @ 0x00ad15c0]
mField_58;
-- VB6 Expression: mField_58

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBrp.frm :: Proc_00ad15c0 @ 0x00ad15c0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code = ''   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code = '" & "' " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5bf70 @ 0x00c5bf70]
delete from ldr1;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from Control where prog_name = 'INTAC';
-- VB6 Expression: "select * from Control " & "where prog_name = 'INTAC'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
${2 & mField_88}';
-- VB6 Expression: 2 & mField_88 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from Control where prog_name = 'JV';
-- VB6 Expression: "select * from Control " & "where prog_name = 'JV'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from trantype;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
where bt = 'JV' and tran_type = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5d6d0 @ 0x00c5d6d0]
select * from eff;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
delete from tmpprn1 where frm_name = 'INTCAL';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
select * from tmpprn1 where frm_name = 'INTCAL' order by code1;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'INTCAL' " & "order by code1"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c, ldr1 d where a.grp_flag <> 'Y'   and a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_328.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c, ldr1 d " & "where a.grp_flag <> 'Y' " & "  and a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_328.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a, ldr1 b  where a.acc_code = b.acc_code   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a, ldr1 b  " & "where a.acc_code = b.acc_code " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
update tmpprn1 set day_cr = cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date where cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date  > 0;
-- VB6 Expression: "update tmpprn1 " & "set day_cr = cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date " & "where cdate('" & Format(0, "dd-MMM-yyyy") & "') - tran_date  > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c5eb50 @ 0x00c5eb50]
update tmpprn1 set prod_1 = bal_1 / 365 * day_cr,     prod_2 = bal_2 / 365 * day_cr;
-- VB6 Expression: "update tmpprn1 " & "set prod_1 = bal_1 / 365 * day_cr, " & "    prod_2 = bal_2 / 365 * day_cr"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
${2 & mField_88}'   and format(vchdate,'yyyymmdd') = '" & Format(ctl_328.Text, "yyyymmdd") & "'   and adj_amt < 0;
-- VB6 Expression: 2 & mField_88 & "' " & "  and format(vchdate,'yyyymmdd') = '" & Format(ctl_328.Text, "yyyymmdd") & "' " & "  and adj_amt < 0"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
select * from eff where bt = 'JV'   and id_no = '${ctl_328.Text}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & ctl_328.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
select * from trantypeser where bt = '" & Trim(Trim(Format((ctl_328.Text + 1), "#########0"))) & "'   and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "'   and format(vchdate,'yyyymmdd') = '") & "'   and ser_val = '" & Format(ctl_328.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & Trim(Trim(Format((ctl_328.Text + 1), "#########0"))) & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "' " & "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & Format(ctl_328.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
select * from trantypeser where bt = '${ctl_328.Text}'   and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "'   and format(vchdate,'yyyymmdd') = '") & "'   and ser_val = '" & Format(ctl_328.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & ctl_328.Text & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & ctl_328.Text - ctl_328.Text)) - 2 & mField_88 & "' " & "  and format(vchdate,'yyyymmdd') = '") & "' " & "  and ser_val = '" & Format(ctl_328.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmIntCal.frm :: Proc_00c65600 @ 0x00c65600]
select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdBill2Bill_click @ 0x00cdc910]
Select * from trantype where bt = 'JV' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdBill2Bill_click @ 0x00cdc910]
mField_bc;
-- VB6 Expression: mField_bc

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdBill2Bill_click @ 0x00cdc910]
select * from billhist where bt <> 'CN'   and acc_code = '${txt_330}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> 'CN' " & "  and acc_code = '" & txt_330 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdBill2Bill_click @ 0x00cdc910]
select * from billhist where bt <> 'DN'   and acc_code = '${txt_330}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> 'DN' " & "  and acc_code = '" & txt_330 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdBill2Bill_click @ 0x00cdc910]
[Recordset.Find] "tran_type ='';
-- VB6 Expression: [Recordset.Find] "tran_type ='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00ce57f0 @ 0x00ce57f0]
[Recordset.Find] "acc_code = '${CrystalReport_3b8.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_3b8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
${ctl_3bc.Value}' order by vchno;
-- VB6 Expression: ctl_3bc.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_10c}'   and id_no = '${ctl_3bc}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "' " & "  and id_no = '" & ctl_3bc & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_10c}'  and id_no = '${ctl_3bc}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "'  and id_no = '" & ctl_3bc & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
[Recordset.Find] "acc_code = '${ctl_3bc}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3bc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
[Recordset.Find] "compon_code = '${mField_fc}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_fc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_10c}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_10c}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_10c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
select * from jvxref;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: cmdDisc_Click @ 0x00ce5cd0]
where bt1 = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00ceecf0 @ 0x00ceecf0]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = 'JV'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport_3cc.Value}'   and a.acc_code = '${CrystalReport_3d0.Value}'   and trim(vchno) = '${cbo_33c.Text}'   and trim(refno) = '${cbo_344.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport_3cc.Value & "' " & "  and a.acc_code = '" & CrystalReport_3d0.Value & "' " & "  and trim(vchno) = '" & cbo_33c.Text & "' " & "  and trim(refno) = '" & cbo_344.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "'   and acc_code = '${mField_134}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & "  and acc_code = '" & mField_134 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
where bt <> 'DN'   and bt <> 'SL'   and acc_code = 'DN' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
select * from payhist where bt2 = '" & IIf(0, "RE", "PA") & "'   and vchno = ''   and tran_type = '${vVar_128}'   and Acc_code = '${mField_134}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & mField_134 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
select * from payhist where bt = '${mField_13c}'   and our_vchno = ''   and our_tran_type = 'RE'   and Acc_code = '${mField_134}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_134 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
select * from payhist where bt = '${mField_13c}'   and our_vchno = ''   and our_tran_type = ''   and Acc_code = '' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "' " & "  and Acc_code = '" & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
update inf set acc_code = '${mField_54!acc_code}' where bt = '${ctl_3bc.Value}'  and tran_type = '${ctl_3bc.Value}'   and vchno = '${ctl_3bc.Value}';
-- VB6 Expression: "update inf " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
update eff set acc_code = '${mField_54!acc_code}' where bt = '${ctl_3bc.Value}'  and tran_type = '${ctl_3bc.Value}'   and vchno = '${ctl_3bc.Value}'   and acc_code = '${ctl_3bc.Value}';
-- VB6 Expression: "update eff " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and acc_code = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
update eff set acc_code2 = '${mField_54!acc_code}' where bt = '${ctl_3bc.Value}'  and tran_type = '${ctl_3bc.Value}'   and vchno = '${ctl_3bc.Value}'   and acc_code2 = '${ctl_3bc.Value}';
-- VB6 Expression: "update eff " & "set acc_code2 = '" & mField_54!acc_code & "' " & "where bt = '" & ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and acc_code2 = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
update pth set acc_code = '${mField_54!acc_code}' where bt = '${ctl_3bc.Value}'  and tran_type = '${ctl_3bc.Value}'   and vchno = '${ctl_3bc.Value}';
-- VB6 Expression: "update pth " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
update billhist set acc_code = '${mField_54!acc_code}' where bt = '${ctl_3bc.Value}'  and tran_type = '${ctl_3bc.Value}'   and vchno = '${ctl_3bc.Value}';
-- VB6 Expression: "update billhist " & "set acc_code = '" & mField_54!acc_code & "' " & "where bt = '" & ctl_3bc.Value & "'" & "  and tran_type = '" & ctl_3bc.Value & "' " & "  and vchno = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
[Recordset.Find] "vchno = '${ctl_3bc.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
[Recordset.Filter] "bt = '${ctl_3bc.Value}' and vchno = '${rs_54!VchNo}' and tran_type = '${rs_54!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & ctl_3bc.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & rs_54!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cf0040 @ 0x00cf0040]
where bt <> 'CN';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cfd6c0 @ 0x00cfd6c0]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cff770 @ 0x00cff770]
select * from billhist where bt = 'JV'   and acc_code = '${mField_54!acc_code}'   and vchno = '${ctl_3bc.Value}'   and tran_type = '${ctl_3bc.Value}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & "' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and tran_type = '" & ctl_3bc.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00cff770 @ 0x00cff770]
[Recordset.Find] "vchno = '${ctl_3bc.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3bc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: msfDisc_DblClick @ 0x00d03c10]
[Recordset.Find] "name = '${CrystalReport_3b8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3b8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d10550 @ 0x00d10550]
[Recordset.Find] "name = '${ctl_3e8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d10ac0 @ 0x00d10ac0]
${vVar_38 & ctl_3f0!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: vVar_38 & ctl_3f0!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d10ac0 @ 0x00d10ac0]
Select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d10ac0 @ 0x00d10ac0]
where bt = 'JV';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d11240 @ 0x00d11240]
[Recordset.Find] "tran_type = '${ctl_3d8!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_3d8!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d11240 @ 0x00d11240]
[Recordset.Find] "vchno = '${ctl_3d8.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3d8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
select * from Control where prog_name = 'INTAC';
-- VB6 Expression: "select * from Control " & "where prog_name = 'INTAC'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
select * from control;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
mField_bc;
-- VB6 Expression: mField_bc

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
select * from addr;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from inf where bt = 'JV' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from infrem where bt = 'JV' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = 'JV' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from eff where bt = 'JV' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'JV' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from accmst where (acc_type > '02' and  acc_type not in ('51','52'))   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type > '02' and  acc_type not in ('51','52')) " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Form_Load @ 0x00d133c0]
Select * from trantype where BT = 'JV' order by name;
-- VB6 Expression: "Select * from trantype " & "where BT = 'JV' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d16830 @ 0x00d16830]
[Recordset.Find] "name = '${ctl_3dc.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3dc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d18460 @ 0x00d18460]
[Recordset.Find] "id_no = '${cbo_370.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_370.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d19860 @ 0x00d19860]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_3e4.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_3e4.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d19860 @ 0x00d19860]
select * from trantypeser where bt = '${mField_48!no_1}'   and tran_type = '${mField_48!tran_type}'   and ser_val = '" & Format(ctl_3e4.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & Format(ctl_3e4.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1b610 @ 0x00d1b610]
[Recordset.Find] "name = '${ctl_3e8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1b610 @ 0x00d1b610]
Select * from inf where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1c7d0 @ 0x00d1c7d0]
select * from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1c7d0 @ 0x00d1c7d0]
update billhist set adj_amt = adj_amt - ${mField_7c!adj_amt} where bt = '${mField_7c!bt}'   and vchno = '${mField_7c!VchNo}'   and tran_type = '${mField_7c!tran_type}';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & mField_7c!adj_amt & " " & "where bt = '" & mField_7c!bt & "' " & "  and vchno = '" & mField_7c!VchNo & "' " & "  and tran_type = '" & mField_7c!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1c7d0 @ 0x00d1c7d0]
delete from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
delete from billhist where bt = ''   and tran_type = ''   and vchno = '';
-- VB6 Expression: "delete from billhist " & "where bt = '" & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = '';
-- VB6 Expression: "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
update billhist set adj_amt = adj_amt - " & (0 + ") & " where bt = ''   and tran_type = 'select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = ''   and vchno = '';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
delete from inf where bt = ''   and id_no = ''   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
update billhist set adj_amt = adj_amt - " & (0 + ") & " where bt = ''   and tran_type = 'select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = ''   and vchno = ';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d1dce0 @ 0x00d1dce0]
select * from trantypeser;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d22c00 @ 0x00d22c00]
Select * from inf where bt = 'JV'   and vchno = ''   and tran_type = '${txt_3f4.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & "' " & "  and tran_type = '" & txt_3f4.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d22c00 @ 0x00d22c00]
delete * from infrem where bt = 'JV'   and id_no = '${cbo_no_1}';
-- VB6 Expression: "delete * from infrem " & "where bt = 'JV' " & "  and id_no = '" & cbo_no_1 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d22c00 @ 0x00d22c00]
delete * from billhist where bt = 'JV'   and id_no = '';
-- VB6 Expression: "delete * from billhist " & "where bt = 'JV' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
[Recordset.Find] "id_no = '';
-- VB6 Expression: [Recordset.Find] "id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
[Recordset.Find] "remcode = '${cbo_3ec.Value}';
-- VB6 Expression: [Recordset.Find] "remcode = '" & cbo_3ec.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
select * from eff where bt = 'JV'   and id_no = '' order by line_no;
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & "' " & "order by line_no"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
mField_bc;
-- VB6 Expression: mField_bc

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Data_Assign @ 0x00d26ed0]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d2be70 @ 0x00d2be70]
[Recordset.Find] "name = '${ctl_3e8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d2be70 @ 0x00d2be70]
select * from billhist where bt = '${ctl_3e8.Value}'   and tran_type = '02" = txt_3f4.Value & "'   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & "02" = txt_3f4.Value & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Proc_00d2be70 @ 0x00d2be70]
select * from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}' order by refno;
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' " & "order by refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from payhist where bt = '${mField_13c}'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${vVar_5c}'   and acc_code = '${vVar_64}' order by format(vchdate,'yyyymmdd'),refno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_13c & "' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & "' " & "order by format(vchdate,'yyyymmdd'),refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
mField_bc;
-- VB6 Expression: mField_bc

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from OpPayHist where bt <> 'CN'   and bt <> 'PU' and bt <> 'RE';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from OpPayHist where bt <> 'DN'   and bt <> 'SL' and bt <> 'PA';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
[Recordset.Find] "acc_code = '${txt_330}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_330 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from trantype where bt = ''   and tran_type ='';
-- VB6 Expression: "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00';
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from billhist where tran_type <> '00' and bt <> 'CN'   and bt <> 'PU';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from billhist where tran_type <> '00' and bt <> 'DN'   and bt <> 'SL';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from eff where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "';
-- VB6 Expression: "select * from eff " & "where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
${mField_bc}order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: mField_bc & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select sum(adj_amt + excess_amt) from payhist where bt = ''   and our_vchno = ''   and our_tran_type = '${txt_330}';
-- VB6 Expression: "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & txt_330 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from eff where bt = 'CN'   and dbcr = 'D';
-- VB6 Expression: "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select * from eff where bt = 'DN'   and dbcr = 'C';
-- VB6 Expression: "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Crea_BillList @ 0x00d35d10]
select sum(adj_amt+disc_amt) from payhist where bt2 = ''   and vchno = ''   and tran_type = '${txt_330}';
-- VB6 Expression: "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & txt_330 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
delete from eff where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
mField_bc;
-- VB6 Expression: mField_bc

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
delete from inf where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
[Recordset.Find] "acc_code = '${ctl_3b4.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3b4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
[Recordset.Find] "compon_code = '${mField_fc}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_fc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
[Recordset.Find] "acc_code = '${ctl_3bc}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3bc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
[Recordset.Find] "acc_code = '${mField_d8}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_d8 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1new.frm :: Disc_JV @ 0x00d51950]
where vchno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1b2c0 @ 0x00e1b2c0]
Select * from accmst where (acc_type <= '04' or acc_type = '51' or acc_type = '52')   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1b2c0 @ 0x00e1b2c0]
Select * from accmst where acc_type in ('01','51')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('01','51') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1b2c0 @ 0x00e1b2c0]
Select * from accmst where acc_type in ('02','52')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('02','52') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1b2c0 @ 0x00e1b2c0]
Paymentwhere (acc_type <= '04' or acc_type = '51' or acc_type = '52')   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Payment" & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1b6d0 @ 0x00e1b6d0]
select * from OpPayHist where bt = '${mField_64}'   and acc_code = '${txt_acc_code.Value}' order by vchno;
-- VB6 Expression: "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & "  and acc_code = '" & txt_acc_code.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1c490 @ 0x00e1c490]
[Recordset.Find] "name = '${ctl_360.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_360.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1c930 @ 0x00e1c930]
[Recordset.Find] "tran_type = '${0!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & 0!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1c930 @ 0x00e1c930]
[Recordset.Find] "vchno = '${ctl_364.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_364.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1ce90 @ 0x00e1ce90]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt from oppayhist a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = '${mField_64}'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${ctl_348.Value}'   and a.acc_code = '${ctl_34c.Value}'   and trim(vchno) = '${cbo_310.Text}'   and trim(refno) = '${cbo_308.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.total_amt " & "from oppayhist a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = '" & mField_64 & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and a.acc_code = '" & ctl_34c.Value & "' " & "  and trim(vchno) = '" & cbo_310.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1e200 @ 0x00e1e200]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
select * from control;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
Select * from accmst where acc_type in ('01','51')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('01','51') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
Select * from accmst where acc_type in ('02','52')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('02','52') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
Select * from accmst where (acc_type <= '04' or acc_type = '51' or acc_type = '52')   and grp_flag <> 'Y'   and (final_grp = 'A000000001' or final_grp = 'A000000002') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') " & "  and grp_flag <> 'Y' " & "  and (final_grp = 'A000000001' or final_grp = 'A000000002') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
select * from OpPayHist order by bt,vchdate,vchno;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
select * from OpPayHist where bt = 'DN' order by vchno;
-- VB6 Expression: "select * from OpPayHist " & "where bt = '" & "DN" & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e1f440 @ 0x00e1f440]
Select * from trantype where bt = 'DN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e20ac0 @ 0x00e20ac0]
select * from OpPayHist where bt = '${mField_64}'   and acc_code = '${txt_acc_code.Value}' order by vchno;
-- VB6 Expression: "select * from OpPayHist " & "where bt = '" & mField_64 & "' " & "  and acc_code = '" & txt_acc_code.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e22970 @ 0x00e22970]
[Recordset.Find] "vchno = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e237a0 @ 0x00e237a0]
[Recordset.Find] "vchno = '${cbo_VchNo.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_VchNo.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmOpRecPay.frm :: Proc_00e23ea0 @ 0x00e23ea0]
[Recordset.Find] "vchno = '${cbo_VchNo.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_VchNo.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e96e10 @ 0x00e96e10]
[Recordset.Find] "name = '${ctl_328.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e96e10 @ 0x00e96e10]
select a.bt,c.shortname,a.vchno,a.vchdate,b.name,a.tran_amt,a.cform_no,a.cform_date,a.acc_code,a.id_no,a.taxcode,a.refno,a.refdate from inf a, accmst b, trantype c where a.acc_code = '${ctl_328.Value}'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "'   and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN')   and a.tran_type = c.tran_type   and a.bt = c.bt order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt;
-- VB6 Expression: "select a.bt,c.shortname,a.vchno,a.vchdate,b.name,a.tran_amt,a.cform_no,a.cform_date,a.acc_code,a.id_no,a.taxcode,a.refno,a.refdate " & "from inf a, accmst b, trantype c " & "where a.acc_code = '" & ctl_328.Value & "' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN') " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e96e10 @ 0x00e96e10]
${vVar_34.Value}'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(vVar_38.Value, "yyyymmdd") & "' and '" & Format(vVar_3c.Value, "yyyymmdd") & "'   and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN')   and a.tran_type = c.tran_type   and a.bt = c.bt   and a.taxcode in (" & Left(Trim("'${ctl_320.Value}'"), Len(Trim("'${ctl_320.Value}'"))) & ") order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt;
-- VB6 Expression: vVar_34.Value & "' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(vVar_38.Value, "yyyymmdd") & "' and '" & Format(vVar_3c.Value, "yyyymmdd") & "' " & "  and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN') " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.taxcode in (" & Left(Trim("'" & ctl_320.Value & "'"), Len(Trim("'" & ctl_320.Value & "'"))) & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e980a0 @ 0x00e980a0]
Select * from accmst where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e980a0 @ 0x00e980a0]
select * from taxcode order by name;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e9b830 @ 0x00e9b830]
update inf set cform_no = '${ctl_324.Value}', cform_date = null where bt = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}';
-- VB6 Expression: "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = null " & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e9b830 @ 0x00e9b830]
${vVar_88}update inf set cform_no = '${ctl_324.Value}', cform_date = ''where bt = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}';
-- VB6 Expression: vVar_88 & "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = '" & "'" & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e9cb60 @ 0x00e9cb60]
update inf set cform_no = '${ctl_324.Value}', cform_date = null where bt = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}';
-- VB6 Expression: "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = null " & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e9cb60 @ 0x00e9cb60]
${vVar_8c & vVar_8c}'where bt = '${ctl_324.Value}'   and id_no = '${ctl_324.Value}';
-- VB6 Expression: vVar_8c & vVar_8c & "'" & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCfe.frm :: Proc_00e9cb60 @ 0x00e9cb60]
0;
-- VB6 Expression: 0

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01006c70 @ 0x01006c70]
delete from ldr1;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01006c70 @ 0x01006c70]
[Recordset.Find] "Name = '';
-- VB6 Expression: [Recordset.Find] "Name = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01009540 @ 0x01009540]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01009540 @ 0x01009540]
select * from ldr1 order by acc_code;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01009540 @ 0x01009540]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01009540 @ 0x01009540]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '04' or acc_type = '03')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01009540 @ 0x01009540]
Select * from trantype order by bt,name;
-- VB6 Expression: "Select * from trantype " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
select * from effline order by bt,tran_type,vchno;
-- VB6 Expression: "select * from effline " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "'   AND (${gVar_18935ac}) order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  AND (" & gVar_18935ac & ") " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
${ctl_308.Text} yyyymmdd select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "'   AND ( select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "'   AND (${gVar_18935ac}) order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno';
-- VB6 Expression: ctl_308.Text & " " & "yyyymmdd" & " " & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  AND (" & " " & "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "  AND (" & gVar_18935ac & ") " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0100d960 @ 0x0100d960]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01016ff0 @ 0x01016ff0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01016ff0 @ 0x01016ff0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01016ff0 @ 0x01016ff0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_01016ff0 @ 0x01016ff0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
select * from effline order by bt,tran_type,vchno;
-- VB6 Expression: "select * from effline " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,b.line_no from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code and (${gVar_18935ac})   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.id_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,b.line_no " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code and (" & gVar_18935ac & ") " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = '${vVar_198}'   and acc_code2 = '${vVar_1d8}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_198 & "' " & "  and acc_code2 = '" & vVar_1d8 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
${rs_d4 & mField_48}'   and tran_type = ''   and vchno = '" & IIf(" <> Trim("), ", ") & "select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = ''   and acc_code2 = 'bt = '' and tran_type = 'BT = '' and TRAN_TYPE = '" <> Trim(") & "' and id_no = 'select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = ''   and line_no = 'select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = '${vVar_198}'   and acc_code2 = '';
-- VB6 Expression: rs_d4 & mField_48 & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & IIf("" <> Trim(""), "", "") & "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and acc_code2 = '" & "bt = '" & "' and " & "tran_type = '" & "BT = '" & "' and TRAN_TYPE = '" & "" <> Trim("") & "' and " & "id_no = '" & "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & "' " & "  and line_no = '" & "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_198 & "' " & "  and acc_code2 = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0101cdd0 @ 0x0101cdd0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)    and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff)  " & "  and a.op_bal > 0 "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0102a960 @ 0x0102a960]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type = '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type = '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmBankPrn.frm :: Proc_0102a960 @ 0x0102a960]
${vVar_1c & vVar_18}  and (acc_type = '04' or acc_type = '03')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_1c & vVar_18 & "  and (acc_type = '04' or acc_type = '03') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_01179ad0 @ 0x01179ad0]
Select * from inf where bt = 'RE' and tran_type = '${ctl_318.Value}' order by vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_01179ad0 @ 0x01179ad0]
${vVar_18}where bt = 'PA' and tran_type = '${ctl_318.Value}' order by vchno;
-- VB6 Expression: vVar_18 & "where bt = 'PA' and tran_type = '" & ctl_318.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
Select * from inf where bt = 'RE' and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by bt,id_no,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by bt,id_no,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
Select * from EFF Where bt = '${ctl_318.Value}'   and Vchno = '${vVar_e0}'   and Tran_Type = '${vVar_120}'   and DbCr = 'C';
-- VB6 Expression: "Select * from EFF " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and DbCr = 'C' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
Select * from EFFLine Where bt = '${ctl_318.Value}'   and Vchno = '${vVar_e0}'   and Tran_Type = '${vVar_120}'   and acc_code = '${vVar_160}';
-- VB6 Expression: "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
select * from accmst where acc_code = '${ctl_318.Value}';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
select * from addr where acc_code = '${ctl_318.Value}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
select * from payhist where bt = '${ctl_318.Value}'   and our_vchno = '${vVar_e0}'   and our_tran_type = '${vVar_120}';
-- VB6 Expression: "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117aa80 @ 0x0117aa80]
select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name from payhist a, eff b, accmst c where a.bt2 = ''   and a.vchno = '${vVar_e0}'   and a.tran_type = '${vVar_120}'   and a.acc_code = b.acc_code2   and a.bt = b.bt   and a.our_tran_type = b.tran_type   and a.our_vchno = b.vchno    and b.acc_code = c.acc_code order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno;
-- VB6 Expression: "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Delete From TEMPCHALLAN1;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from inf where bt = 'RE' and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','${vVar_d0}','${vVar_100}','${vVar_130}','${vVar_160}',#" & Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "');
-- VB6 Expression: "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & vVar_d0 & "','" & vVar_100 & "','" & vVar_130 & "','" & vVar_160 & "',#" & Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "')"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from EFF Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and DbCr='C';
-- VB6 Expression: "Select * from EFF Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and DbCr='C' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
update  TEMPCHALLAN1 set Rate= ,Acc_Code1='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' ,naration = naration+'" & Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','${vVar_d0}','"), "'", " ") & "' WHERE VchNo='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','${vVar_d0}','${vVar_100}','${vVar_130}','';
-- VB6 Expression: "update  TEMPCHALLAN1 set Rate=" & " ,Acc_Code1='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' ,naration = naration+'" & Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & vVar_d0 & "','"), "'", " ") & "' WHERE VchNo='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & vVar_d0 & "','" & vVar_100 & "','" & vVar_130 & "','" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from EFFLine Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','${vVar_d0}','';
-- VB6 Expression: "Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & vVar_d0 & "','" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "# WHERE VchNo='';
-- VB6 Expression: "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "# WHERE VchNo='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=','" & Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='") & "','','update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "',#" & Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "');
-- VB6 Expression: "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','" & Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='") & "','" & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "',#" & Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "')"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from EFF Where  bt = 'PA' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and DbCr='D';
-- VB6 Expression: "Select * from EFF Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and DbCr='D' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
update  TEMPCHALLAN1 set Rate= ,Acc_Code1='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' ,naration = naration+'" & Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=','"), "'", " ") & "' WHERE VchNo='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=','" & Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='") & "','','';
-- VB6 Expression: "update  TEMPCHALLAN1 set Rate=" & " ,Acc_Code1='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' ,naration = naration+'" & Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','"), "'", " ") & "' WHERE VchNo='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','" & Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='") & "','" & "','" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from EFFLine Where  bt = 'PA' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=','';
-- VB6 Expression: "Select * from EFFLine Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
update  TEMPCHALLAN1 set ItemName='${Trim(0)}',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'PA' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "# WHERE VchNo='';
-- VB6 Expression: "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & Val(Trim("Select * from EFFLine Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "# WHERE VchNo='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
where bt = 'PA' and tran_type = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: ProFillTranType @ 0x01183be0]
Select * from TranType where bt = 'PA' order by Tran_type;
-- VB6 Expression: "Select * from TranType " & "where bt = 'PA' " & "order by Tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: ProFillTranType @ 0x01183be0]
where bt = 'RE';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
Select * from inf where bt = 'RE' and tran_type = '${ctl_318.Value}'   and vchno between '${ctl_310.Value}' and '${ctl_314.Value}' order by bt,id_no,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by bt,id_no,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
Select * from EFF Where bt = '${ctl_318.Value}'   and Vchno = '${vVar_e0}'   and Tran_Type = '${vVar_120}'   and DbCr = 'C';
-- VB6 Expression: "Select * from EFF " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and DbCr = 'C' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
Select * from EFFLine Where bt = '${ctl_318.Value}'   and Vchno = '${vVar_e0}'   and Tran_Type = '${vVar_120}'   and acc_code = '${vVar_160}';
-- VB6 Expression: "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
select * from accmst where acc_code = '${ctl_318.Value}';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
select * from addr where acc_code = '${ctl_318.Value}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
select * from payhist where bt = '${ctl_318.Value}'   and our_vchno = '${vVar_e0}'   and our_tran_type = '${vVar_120}';
-- VB6 Expression: "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_011840e0 @ 0x011840e0]
select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name from payhist a, eff b, accmst c where a.bt2 = ''   and a.vchno = '${vVar_e0}'   and a.tran_type = '${vVar_120}'   and a.acc_code = b.acc_code2   and a.bt = b.bt   and a.our_tran_type = b.tran_type   and a.our_vchno = b.vchno    and b.acc_code = c.acc_code order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno;
-- VB6 Expression: "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmVoucharJV.frm :: Proc_0120e180 @ 0x0120e180]
Select * from TranType where bt = 'JV' order by Tran_type;
-- VB6 Expression: "Select * from TranType " & "where bt = 'JV' " & "order by Tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_013ffbd0 @ 0x013ffbd0]
[Recordset.Find] "unit = '${CrystalReport_398.Value}';
-- VB6 Expression: [Recordset.Find] "unit = '" & CrystalReport_398.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_013fff40 @ 0x013fff40]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_013fff40 @ 0x013fff40]
select a.chno,a.chdate,b.name,a.status;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_013fff40 @ 0x013fff40]
where a.acc_code = b.acc_code;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_013fff40 @ 0x013fff40]
order by chno,format(chdate,'yyyymmdd');

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_014009a0 @ 0x014009a0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_014009a0 @ 0x014009a0]
select * from company;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_014009a0 @ 0x014009a0]
delete from tempchallan2;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_014009a0 @ 0x014009a0]
select * from tempchallan2;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01403640 @ 0x01403640]
[Recordset.Find] "chno = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "chno = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Form_KeyDown @ 0x014054c0]
[Recordset.Find] "name = '${CrystalReport_394.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_394.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Form_KeyDown @ 0x014054c0]
[Recordset.Find] "acc_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_44 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
[Recordset.Find] "prog_name = 'CHLN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'CHLN'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from trantype;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
where bt = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from control;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from itemtrn;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
Select * from accmst;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
where grp_flag <> 'Y';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
order by name;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from item order by name;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from agentmst order by name;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
select * from unitmst order by Unit;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
Select * from CHH;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
where ch_bt = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01408490 @ 0x01408490]
order by chno;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
[Recordset.Find] "agentcode = ${mField_4c!agentcode};
-- VB6 Expression: [Recordset.Find] "agentcode = " & mField_4c!agentcode

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
select *  from CHTAKA;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
where chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
order by line_no,line;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
select a.*,b.name from CHL a, item b;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
where a.chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0140aad0 @ 0x0140aad0]
order by line_no;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01410be0 @ 0x01410be0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01410be0 @ 0x01410be0]
[Recordset.Find] "itemcode = ${mField_74!itemcode};
-- VB6 Expression: [Recordset.Find] "itemcode = " & mField_74!itemcode

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01410be0 @ 0x01410be0]
select * from pth_po;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01410be0 @ 0x01410be0]
where vchno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01410be0 @ 0x01410be0]
select * from ptl_po;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01413230 @ 0x01413230]
[Recordset.Find] "chno = '';
-- VB6 Expression: [Recordset.Find] "chno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0141b290 @ 0x0141b290]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0141b290 @ 0x0141b290]
select * from trantypeser;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0141b290 @ 0x0141b290]
where bt = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: txtNos_LostFocus @ 0x0141d800]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: txtNos_LostFocus @ 0x0141d800]
select *  from ChTaka;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: txtNos_LostFocus @ 0x0141d800]
where chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: txtNos_LostFocus @ 0x0141d800]
order by line_no,line;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: txtNos_LostFocus @ 0x0141d800]
order by line;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
[Recordset.Find] "name = '${CrystalReport_38c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_38c.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
[Recordset.Find] gSql;
-- VB6 Expression: [Recordset.Find] gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
[Recordset.Find] "chno = '${CrystalReport1.Text}';
-- VB6 Expression: [Recordset.Find] "chno = '" & CrystalReport1.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
Select * from chh;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01426d60 @ 0x01426d60]
where chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
[Recordset.Find] "Name = '${CrystalReport_390.Value}';
-- VB6 Expression: [Recordset.Find] "Name = '" & CrystalReport_390.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
[Recordset.Find] "itemcode = ${txt_new_bal.Value};
-- VB6 Expression: [Recordset.Find] "itemcode = " & txt_new_bal.Value

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
select * from chl;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
where chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
select *;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_01428be0 @ 0x01428be0]
where bt = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0142ead0 @ 0x0142ead0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0142ead0 @ 0x0142ead0]
select * from chl;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0142ead0 @ 0x0142ead0]
where chno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0142ead0 @ 0x0142ead0]
where bt = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmChe.frm :: Proc_0142ead0 @ 0x0142ead0]
delete from ItemTrn;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAcc_Validate @ 0x015bfd70]
[Recordset.Find] "name = '${ctl_40c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_40c.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAcc_Validate @ 0x015bfd70]
select * from payhist where bt = '" & IIf(0, "RE", "PA") & "'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${vVar_44}'   and acc_code = '${mField_f4}' order by format(vchdate,'yyyymmdd'),refno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_44 & "' " & "  and acc_code = '" & mField_f4 & "' " & "order by format(vchdate,'yyyymmdd'),refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAcc_Validate @ 0x015bfd70]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAcc_Validate @ 0x015bfd70]
[Recordset.Find] "parent_code = '';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAcc_Validate @ 0x015bfd70]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAccHead_Validate @ 0x015c2a80]
[Recordset.Find] "name = '${CrystalReport_404.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_404.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAccHead_Validate @ 0x015c2a80]
select * from control where prog_name = '${dtp_name}';
-- VB6 Expression: "select * from control " & "where prog_name = '" & dtp_name & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAccHead_Validate @ 0x015c2a80]
select * from effline where bt = 'PA'   and bankname = '${mField_68!acc_code}';
-- VB6 Expression: "select * from effline " & "where bt = 'PA' " & "  and bankname = '" & mField_68!acc_code & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboAccHead_Validate @ 0x015c2a80]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015c4d80 @ 0x015c4d80]
[Recordset.Find] (("name = '" + UCase(dtp_name.Value)) + "'");
-- VB6 Expression: [Recordset.Find] (("name = '" + UCase(dtp_name.Value)) + "'")

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015c54f0 @ 0x015c54f0]
[Recordset.Find] "acc_code = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cbotranType_Validate @ 0x015c5ef0]
[Recordset.Find] "name = '${CrystalReport_410.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_410.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cbotranType_Validate @ 0x015c5ef0]
Select * from inf where bt = '" & IIf(0, "RE", "PA") & "'   and tran_type = '${vVar_40}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and tran_type = '" & vVar_40 & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cbotranType_Validate @ 0x015c5ef0]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboVchNo_LostFocus @ 0x015c6c70]
[Recordset.Find] "tran_type = '${ctl_3fc}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_3fc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cboVchNo_LostFocus @ 0x015c6c70]
[Recordset.Find] "vchno = '${ctl_3fc.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3fc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
${ctl_3e4.Value}' order by vchno;
-- VB6 Expression: ctl_3e4.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_120}'   and id_no = '${ctl_3e4}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "' " & "  and id_no = '" & ctl_3e4 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_120}'  and id_no = '${ctl_3e4}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "'  and id_no = '" & ctl_3e4 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
[Recordset.Find] "acc_code = '${ctl_3e4}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3e4 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_120}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_120}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_120 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
select * from jvxref;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: cmdDisc_Click @ 0x015c9b80]
where bt1 = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d2c90 @ 0x015d2c90]
select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c, eff d where d.acc_code = b.acc_code   and a.bt = '" & IIf(0, "RE", "PA") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.bt = d.bt   and a.id_no = d.id_no   and a.tran_type = '${CrystalReport_3f4.Value}'   and d.acc_code = '${CrystalReport_3f8.Value}'   and trim(a.vchno) = '${cbo_358.Text}'   and trim(a.refno) = '${cbo_350.Text}';
-- VB6 Expression: "select distinct a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c, eff d " & "where d.acc_code = b.acc_code " & "  and a.bt = '" & IIf(0, "RE", "PA") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.bt = d.bt " & "  and a.id_no = d.id_no " & "  and a.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and d.acc_code = '" & CrystalReport_3f8.Value & "' " & "  and trim(a.vchno) = '" & cbo_358.Text & "' " & "  and trim(a.refno) = '" & cbo_350.Text & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d2c90 @ 0x015d2c90]
SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT FROM (INF INNER JOIN TranType ON       (INF.Tran_Type = TranType.Tran_type)       AND (INF.BT = TranType.BT))       INNER JOIN ((EFF LEFT JOIN EFFLine ON                  (EFF.ID_NO = EFFLine.ID_NO)              AND (EFF.BT = EFFLine.BT))       INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code)                         ON (INF.ID_NO = EFF.ID_NO)                        AND (INF.BT = EFF.BT) WHERE INF.BT = '" & IIf(0, "RE", "PA") & "'   and inf.tran_type = '${CrystalReport_3f4.Value}'   and eff.acc_code = '${CrystalReport_3f8.Value}'   and trim(inf.vchno) = '${cbo_358.Text}'   and trim(inf.refno) = '${cbo_350.Text}'   and trim(effline.chqno) = '${cbo_348.Text}'   and format(effline.chqdate,'yyyymmdd') = '" & Format(ctl_35c.Text, "yyyymmdd") & "'   and eff.tran_amt = ${cbo_344.Text};
-- VB6 Expression: "SELECT Distinct INF.Tran_Type, TranType.Name, INF.ID_NO, INF.VchNo, INF.VchDate, INF.RefNo, INF.RefDate, AccMst.Name, INF.tran_amt, EFFLine.ChqNo, EFFLine.ChqDate, INF.BT " & "FROM (INF INNER JOIN TranType ON " & "      (INF.Tran_Type = TranType.Tran_type) " & "      AND (INF.BT = TranType.BT)) " & "      INNER JOIN ((EFF LEFT JOIN EFFLine ON " & "                 (EFF.ID_NO = EFFLine.ID_NO) " & "             AND (EFF.BT = EFFLine.BT)) " & "      INNER JOIN AccMst ON EFF.Acc_Code = AccMst.Acc_code) " & "                        ON (INF.ID_NO = EFF.ID_NO) " & "                       AND (INF.BT = EFF.BT) " & "WHERE INF.BT = '" & IIf(0, "RE", "PA") & "' " & "  and inf.tran_type = '" & CrystalReport_3f4.Value & "' " & "  and eff.acc_code = '" & CrystalReport_3f8.Value & "' " & "  and trim(inf.vchno) = '" & cbo_358.Text & "' " & "  and trim(inf.refno) = '" & cbo_350.Text & "' " & "  and trim(effline.chqno) = '" & cbo_348.Text & "' " & "  and format(effline.chqdate,'yyyymmdd') = '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and eff.tran_amt = " & cbo_344.Text & " "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "'   and acc_code = '${mField_110}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' " & "  and acc_code = '" & mField_110 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
where bt <> 'DN'   and bt <> 'SL'   and acc_code = 'DN' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "where bt <> 'DN' " & "  and bt <> 'SL' " & "  and acc_code = '" & "DN" & "' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
select * from payhist where bt2 = '" & IIf(0, "RE", "PA") & "'   and vchno = ''   and tran_type = '${vVar_128}'   and Acc_code = '${mField_110}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & vVar_128 & "' " & "  and Acc_code = '" & mField_110 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
select * from payhist where bt = '${mField_150}'   and our_vchno = ''   and our_tran_type = 'RE'   and Acc_code = '${mField_110}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "RE" & "' " & "  and Acc_code = '" & mField_110 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
select * from payhist where bt = '${mField_150}'   and our_vchno = ''   and our_tran_type = ''   and Acc_code = '' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & "' " & "  and Acc_code = '" & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
update inf set acc_code = '${mField_64!acc_code}' where bt = '${ctl_3e4.Value}'  and tran_type = '${ctl_3e4.Value}'   and vchno = '${ctl_3e4.Value}';
-- VB6 Expression: "update inf " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
update eff set acc_code = '${mField_64!acc_code}' where bt = '${ctl_3e4.Value}'  and tran_type = '${ctl_3e4.Value}'   and vchno = '${ctl_3e4.Value}'   and acc_code = '${ctl_3e4.Value}';
-- VB6 Expression: "update eff " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & ctl_3e4.Value & "' " & "  and acc_code = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
update eff set acc_code2 = '${mField_64!acc_code}' where bt = '${ctl_3e4.Value}'  and tran_type = '${ctl_3e4.Value}'   and vchno = '${ctl_3e4.Value}'   and acc_code2 = '${ctl_3e4.Value}';
-- VB6 Expression: "update eff " & "set acc_code2 = '" & mField_64!acc_code & "' " & "where bt = '" & ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & ctl_3e4.Value & "' " & "  and acc_code2 = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
update pth set acc_code = '${mField_64!acc_code}' where bt = '${ctl_3e4.Value}'  and tran_type = '${ctl_3e4.Value}'   and vchno = '${ctl_3e4.Value}';
-- VB6 Expression: "update pth " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
update billhist set acc_code = '${mField_64!acc_code}' where bt = '${ctl_3e4.Value}'  and tran_type = '${ctl_3e4.Value}'   and vchno = '${ctl_3e4.Value}';
-- VB6 Expression: "update billhist " & "set acc_code = '" & mField_64!acc_code & "' " & "where bt = '" & ctl_3e4.Value & "'" & "  and tran_type = '" & ctl_3e4.Value & "' " & "  and vchno = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
[Recordset.Find] "vchno = '${ctl_3e4.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
[Recordset.Filter] "bt = '${ctl_3e4.Value}' and vchno = '${rs_54!VchNo}' and tran_type = '${rs_54!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & ctl_3e4.Value & "' and vchno = '" & rs_54!VchNo & "' and tran_type = '" & rs_54!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015d71c0 @ 0x015d71c0]
where bt <> 'CN';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015e4b10 @ 0x015e4b10]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015e6230 @ 0x015e6230]
select * from billhist where bt = '${ctl_3e8.Value}'   and vchno = '${ctl_3e8.Value}'   and tran_type = '${ctl_3e8.Value}';
-- VB6 Expression: "select * from billhist " & "where bt = '" & ctl_3e8.Value & "' " & "  and vchno = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015e6230 @ 0x015e6230]
select * from trantype where bt = '${rs_18!bt}'   and tran_type ='${rs_18!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & rs_18!bt & "' " & "  and tran_type ='" & rs_18!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
select * from control where prog_name = 'JV';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from inf where bt = '" & IIf(0, "RE", "PA") & "' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
select * from addr;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from infrem where bt = '" & IIf(0, "RE", "PA") & "' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from eff where bt = '" & IIf(0, "RE", "PA") & "' order by vchno,tran_type;
-- VB6 Expression: "Select * from eff " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by vchno,tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from eff where bt = 'JV'  and tran_type = '00' order by vchno,tran_type;
-- VB6 Expression: "Select * from eff " & "where bt = 'JV'" & "  and tran_type = '00' " & "order by vchno,tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from inf where bt = 'JV'  and tran_type = '00' order by vchno,tran_type;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV'" & "  and tran_type = '00' " & "order by vchno,tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from effline where bt = '" & IIf(0, "RE", "PA") & "' order by bt,id_no,tran_type;
-- VB6 Expression: "Select * from effline " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,id_no,tran_type"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accmst where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))  and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_code in (select acc_code from addons ) or acc_code in (select acc_code_sl from addons ))" & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accmst where acc_type between '03' and '05'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type between '03' and '05' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from trantype where bt = 'JV'   and tran_type = '00';
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
Select * from trantype where bt = '" & IIf(0, "RE", "PA") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Form_Load @ 0x015eadd0]
select name from bank order by name;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015f2ff0 @ 0x015f2ff0]
select id_no from inf where bt = '${ctl_3e8.Value}'   and vchno = '${ctl_3e8.Value}'   and tran_type = '${ctl_3e8.Value}';
-- VB6 Expression: "select id_no from inf " & "where bt = '" & ctl_3e8.Value & "' " & "  and vchno = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_015f2ff0 @ 0x015f2ff0]
select name from trantype where bt = '${ctl_3e8.Value}'   and tran_type = '${ctl_3e8.Value}';
-- VB6 Expression: "select name from trantype " & "where bt = '" & ctl_3e8.Value & "' " & "  and tran_type = '" & ctl_3e8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
Me;
-- VB6 Expression: Me

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
select * from inf where bt = '${ctl_3e4}'   and tran_type = '${mField_b8}'   and vchno = '${ctl_3e4}';
-- VB6 Expression: "select * from inf " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
select * from eff where bt = '${ctl_3e4}'   and tran_type = '${mField_b8}'   and vchno = '${ctl_3e4}';
-- VB6 Expression: "select * from eff " & "where bt = '" & ctl_3e4 & "' " & "  and tran_type = '" & mField_b8 & "' " & "  and vchno = '" & ctl_3e4 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
[Recordset.Find] "acc_code = '${ctl_3e4}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3e4 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
[Recordset.Find] "vchno = '${ctl_3e4.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
select * from trantype where bt = '${ctl_3e8}'   and tran_type ='';
-- VB6 Expression: "select * from trantype " & "where bt = '" & ctl_3e8 & "' " & "  and tran_type ='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
[Recordset.Find] "acc_code = '${ctl_3e8}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3e8 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
${ctl_3e4.Value}';
-- VB6 Expression: ctl_3e4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
select * from jvxref;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
where bt1 =  ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfBillSele_DblClick @ 0x015f4160]
select * from billhist;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: msfDisc_DblClick @ 0x016041f0]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016061c0 @ 0x016061c0]
[Recordset.Find] "name = '${ctl_40c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_40c.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_0160eff0 @ 0x0160eff0]
[Recordset.Find] "chqno = '${cbo_380.Text}';
-- VB6 Expression: [Recordset.Find] "chqno = '" & cbo_380.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_01612050 @ 0x01612050]
[Recordset.Find] "id_no = '${cbo_39c.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_39c.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_01613270 @ 0x01613270]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_01613270 @ 0x01613270]
select * from trantypeser where bt = '${mField_48!no_1}'   and tran_type = '${mField_48!tran_type}'   and ser_val = '" & Format(ctl_38c.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_01615140 @ 0x01615140]
Select * from inf where bt = '" & IIf(0, "RE", "PA") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mField_4c!tran_type}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mField_4c!tran_type & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
[Recordset.Find] "id_no = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & vVar_44 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from payhist where bt = '${vVar_44}'   and our_vchno = '${vVar_4c}'   and our_tran_type = '${vVar_54}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & vVar_44 & "' " & "  and our_vchno = '" & vVar_4c & "' " & "  and our_tran_type = '" & vVar_54 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from billhist where bt = '${vVar_44}'   and vchno = '${vVar_4c}'   and tran_type = '${vVar_54}'   and acc_code = '${vVar_5c}';
-- VB6 Expression: "select * from billhist " & "where bt = '" & vVar_44 & "' " & "  and vchno = '" & vVar_4c & "' " & "  and tran_type = '" & vVar_54 & "' " & "  and acc_code = '" & vVar_5c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
[Recordset.Find] "acc_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_44 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from jvxref where bt2 = '${vVar_44}'   and vchno2 = '${vVar_4c}'   and tran_type2 = '${vVar_54}' order by vchno;
-- VB6 Expression: "select * from jvxref " & "where bt2 = '" & vVar_44 & "' " & "  and vchno2 = '" & vVar_4c & "' " & "  and tran_type2 = '" & vVar_54 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from inf where bt = '${vVar_44}'   and tran_type = '${vVar_4c}'   and vchno = '${vVar_54}';
-- VB6 Expression: "select * from inf " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and vchno = '" & vVar_54 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from eff where bt = '${vVar_44}'   and tran_type = '${vVar_4c}'   and vchno = '${vVar_54}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_44 & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and vchno = '" & vVar_54 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from trantypeser where bt = '${mField_4c}'   and tran_type = '${vVar_4c}'   and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_4c & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Delete_Pro @ 0x01618100]
select * from trantypeser where bt = '${mField_4c}'   and tran_type = '${vVar_4c}'   and ser_val = '" & Format(ctl_38c.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_4c & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and ser_val = '" & Format(ctl_38c.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
Select * from inf where bt = '" & IIf(0, "RE", "PA") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${vVar_70}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & vVar_70 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
[Recordset.Find] "acc_code = '${mField_4c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
[Recordset.Find] "compon_code = '${mField_4c}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
delete from effline where bt = '${mField_4c}'   and id_no = '${vVar_74}';
-- VB6 Expression: "delete from effline " & "where bt = '" & mField_4c & "' " & "  and id_no = '" & vVar_74 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
delete * from infrem where bt = '" & IIf(0, "RE", "PA") & "'   and id_no = '${mField_4c}';
-- VB6 Expression: "delete * from infrem " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and id_no = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
[Recordset.Find] "tran_type = '${cbo_37c}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & cbo_37c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Proc_016236d0 @ 0x016236d0]
[Recordset.Find] "vchno = '${cbo_no_1.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_no_1.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
[Recordset.Find] "id_no = '';
-- VB6 Expression: [Recordset.Find] "id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
[Recordset.Find] "remcode = '${cbo_408.Value}';
-- VB6 Expression: [Recordset.Find] "remcode = '" & cbo_408.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
select * from effline where bt = ''   and id_no = '${vVar_4c}';
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
select * from eff where bt = ''   and id_no = '${vVar_4c}' order by line_no;
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & vVar_4c & "' " & "order by line_no"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Data_Assign @ 0x0162a200]
[Recordset.Find] "line_no = '${mField_90}';
-- VB6 Expression: [Recordset.Find] "line_no = '" & mField_90 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "name = '${CrystalReport_400.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_400.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "acc_code = '${CrystalReport_414.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_414.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "compon_code = '${cbo_408}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & cbo_408 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "acc_code = '${cbo_408}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & cbo_408 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
select * from payhist where bt = '" & IIf(0, "RE", "PA") & "'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mField_64}';
-- VB6 Expression: "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mField_64 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "acc_code = '${mField_4c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Repl_Data @ 0x01630ff0]
[Recordset.Find] "compon_code = '${mField_4c}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from payhist where bt = '" & IIf(0, "RE", "PA") & "'   and our_vchno = '${cbo_no_1.Text}'   and Acc_code = '${vVar_48}' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & IIf(0, "RE", "PA") & "' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and Acc_code = '" & vVar_48 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from billhist where tran_type <> '00' and bt <> 'CN'   and bt <> 'PU';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from billhist where tran_type <> '00' and bt <> 'DN'   and bt <> 'SL';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
[Recordset.Find] "vchno = '${mField_64}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & mField_64 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from jvxref where bt2 = '" & IIf(0, "RE", "PA") & "'   and vchno2 = '${cbo_no_1.Text}'   and tran_type2 = '${mField_a8}';
-- VB6 Expression: "select * from jvxref " & "where bt2 = '" & IIf(0, "RE", "PA") & "' " & "  and vchno2 = '" & cbo_no_1.Text & "' " & "  and tran_type2 = '" & mField_a8 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
${mField_d4}  and bt1 = '${mField_4c}'   and vchno1 = '${vVar_4c}'   and tran_type1 = '${vVar_54}' order by vchno;
-- VB6 Expression: mField_d4 & "  and bt1 = '" & mField_4c & "' " & "  and vchno1 = '" & vVar_4c & "' " & "  and tran_type1 = '" & vVar_54 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from inf where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_4c}';
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_4c & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
select * from eff where bt = 'JV'   and tran_type = '00'   and vchno = '${mField_4c}';
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '00' " & "  and vchno = '" & mField_4c & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
[Recordset.Find] "acc_code = '${mField_4c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_4c & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Grd_Process @ 0x0163cf00]
[Recordset.Find] "chqno = '${cbo_380.Text}';
-- VB6 Expression: [Recordset.Find] "chqno = '" & cbo_380.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from payhist where bt = '${mField_150}'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${vVar_5c}'   and acc_code = '${vVar_64}' order by format(vchdate,'yyyymmdd'),refno;
-- VB6 Expression: "select * from payhist " & "where bt = '" & mField_150 & "' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_5c & "' " & "  and acc_code = '" & vVar_64 & "' " & "order by format(vchdate,'yyyymmdd'),refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from OpPayHist where bt <> 'CN'   and bt <> 'PU' and bt <> 'RE';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'CN' " & "  and bt <> 'PU' and bt <> 'RE' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from OpPayHist where bt <> 'DN'   and bt <> 'SL' and bt <> 'PA';
-- VB6 Expression: "select * from OpPayHist " & "where bt <> 'DN' " & "  and bt <> 'SL' and bt <> 'PA' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
[Recordset.Find] "acc_code = '${txt_330}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_330 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from trantype where bt = ''   and tran_type ='';
-- VB6 Expression: "select * from trantype " & "where bt = '" & "' " & "  and tran_type ='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from billhist where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00';
-- VB6 Expression: "select * from billhist " & "where bt <> '" & IIf(0, "DN", "CN") & "' and tran_type <> '00' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from billhist where tran_type <> '00' and bt <> 'CN'   and bt <> 'PU';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'CN' " & "  and bt <> 'PU' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from billhist where tran_type <> '00' and bt <> 'DN'   and bt <> 'SL';
-- VB6 Expression: "select * from billhist " & "where tran_type <> '00' and bt <> 'DN' " & "  and bt <> 'SL' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from eff where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "';
-- VB6 Expression: "select * from eff " & "where tran_type <> '00' and bt = '" & IIf(0, "PA", "RE") & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
${mField_d4}order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: mField_d4 & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select sum(adj_amt + excess_amt) from payhist where bt = ''   and our_vchno = ''   and our_tran_type = '${txt_330}';
-- VB6 Expression: "select sum(adj_amt + excess_amt) from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & "' " & "  and our_tran_type = '" & txt_330 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from eff where bt = 'CN'   and dbcr = 'D';
-- VB6 Expression: "select * from eff " & "where bt = 'CN' " & "  and dbcr = 'D' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select * from eff where bt = 'DN'   and dbcr = 'C';
-- VB6 Expression: "select * from eff " & "where bt = 'DN' " & "  and dbcr = 'C' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Crea_BillList @ 0x01645a50]
select sum(adj_amt+disc_amt) from payhist where bt2 = ''   and vchno = ''   and tran_type = '${txt_330}';
-- VB6 Expression: "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & txt_330 & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
delete from eff where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
delete from inf where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
[Recordset.Find] "acc_code = '${ctl_3dc.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3dc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV @ 0x016617c0]
[Recordset.Find] "acc_code = '${CrystalReport_414.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_414.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
delete from eff where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
mField_d4;
-- VB6 Expression: mField_d4

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
delete from inf where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
[Recordset.Find] "acc_code = '${ctl_3dc.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3dc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
[Recordset.Find] "compon_code = '${mField_148}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_148 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
[Recordset.Find] "acc_code = '${ctl_3e4}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3e4 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
[Recordset.Find] "acc_code = '${mField_f4}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_f4 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
select sum(adj_amt),sum(disc_amt),sum(excess_amt) from payhist;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmRecPay2006.frm :: Disc_JV_166cf90 @ 0x0166cf90]
where vchno = ';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
Select * from trantype where bt = 'JV' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
mField_9c;
-- VB6 Expression: mField_9c

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
select * from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${vVar_44}'   and acc_code = '${vVar_4c}' order by refno;
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & vVar_44 & "' " & "  and acc_code = '" & vVar_4c & "' " & "order by refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
select * from billhist where bt <> 'CN'   and acc_code = '${txt_334}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> 'CN' " & "  and acc_code = '" & txt_334 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
select * from billhist where bt <> 'DN'   and acc_code = '${txt_334}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt <> 'DN' " & "  and acc_code = '" & txt_334 & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdBill2Bill_click @ 0x0170f310]
[Recordset.Find] "tran_type ='';
-- VB6 Expression: [Recordset.Find] "tran_type ='" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cboDiscAcc_Validate @ 0x017181f0]
[Recordset.Find] "acc_code = '${CrystalReport_3c4.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_3c4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
${ctl_3bc.Value}'   and tran_type = '00' order by vchno;
-- VB6 Expression: ctl_3bc.Value & "' " & "  and tran_type = '00' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
${ctl_3bc.Value}';
-- VB6 Expression: ctl_3bc.Value & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
[Recordset.Find] "acc_code = '${ctl_3bc}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_3bc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
[Recordset.Find] "compon_code = '${mField_dc}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_dc & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
select * from jvxref;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
where bt = 'JV';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: cmdDisc_Click @ 0x01718860]
select * from eff;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0171d490 @ 0x0171d490]
delete from eff where bt = 'JV'   and vchno = '${ctl_3bc.Value}'   and tran_type = '00';
-- VB6 Expression: "delete from eff " & "where bt = 'JV' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0171d490 @ 0x0171d490]
delete from inf where bt = 'JV'   and vchno = '${ctl_3bc.Value}'   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = 'JV' " & "  and vchno = '" & ctl_3bc.Value & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01724320 @ 0x01724320]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = 'JV'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${CrystalReport_3ac.Value}'   and a.acc_code = '${CrystalReport_3b0.Value}'   and trim(vchno) = '${cbo_300.Text}'   and trim(refno) = '${cbo_308.Text}' order by format(vchdate,'yyyymmdd'),vchno,refno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'JV' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & CrystalReport_3ac.Value & "' " & "  and a.acc_code = '" & CrystalReport_3b0.Value & "' " & "  and trim(vchno) = '" & cbo_300.Text & "' " & "  and trim(refno) = '" & cbo_308.Text & "' " & "order by format(vchdate,'yyyymmdd'),vchno,refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01725670 @ 0x01725670]
select * from payhist where bt = 'JV'   and our_vchno = 'acc_code = '${mField_b8}''   and our_tran_type = '${vVar_74}'   and Acc_code = '' order by vchno;
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & "acc_code = '" & mField_b8 & "'" & "' " & "  and our_tran_type = '" & vVar_74 & "' " & "  and Acc_code = '" & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01725670 @ 0x01725670]
[Recordset.Find] "vchno = '${ctl_3b8.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3b8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0172a670 @ 0x0172a670]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0172c720 @ 0x0172c720]
select * from billhist where bt = 'JV'   and acc_code = '${mField_54!acc_code}'   and vchno = '${ctl_3b8.Value}'   and tran_type = '${ctl_3b8.Value}' order by vchno;
-- VB6 Expression: "select * from billhist " & "where bt = 'JV' " & "  and acc_code = '" & mField_54!acc_code & "' " & "  and vchno = '" & ctl_3b8.Value & "' " & "  and tran_type = '" & ctl_3b8.Value & "' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0172c720 @ 0x0172c720]
[Recordset.Find] "vchno = '${ctl_3b8.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3b8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01730bc0 @ 0x01730bc0]
[Recordset.Find] "name = '${CrystalReport_3c4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3c4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01738cc0 @ 0x01738cc0]
[Recordset.Find] "name = '${ctl_3d0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3d0.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01739230 @ 0x01739230]
${vVar_38 & ctl_3d8!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: vVar_38 & ctl_3d8!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01739230 @ 0x01739230]
Select * from inf;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01739230 @ 0x01739230]
where bt = 'JV';

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_017399b0 @ 0x017399b0]
[Recordset.Find] "tran_type = '${ctl_3c8!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_3c8!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_017399b0 @ 0x017399b0]
[Recordset.Find] "vchno = '${ctl_3c8.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_3c8.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
select * from Control where prog_name = 'INTAC';
-- VB6 Expression: "select * from Control " & "where prog_name = 'INTAC'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
select * from control;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
mField_9c;
-- VB6 Expression: mField_9c

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
select * from addr;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from inf where bt = 'JV' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from infrem where bt = 'JV' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = 'JV' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from eff where bt = 'JV' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'JV' " & "order by vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from accmst where (acc_type > '02' and  acc_type not in ('51','52'))   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type > '02' and  acc_type not in ('51','52')) " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Form_Load @ 0x0173bb30]
Select * from trantype where BT = 'JV' order by name;
-- VB6 Expression: "Select * from trantype " & "where BT = 'JV' " & "order by name"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0173efa0 @ 0x0173efa0]
[Recordset.Find] "name = '${ctl_3cc.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3cc.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01740bd0 @ 0x01740bd0]
[Recordset.Find] "id_no = '${cbo_368.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_368.Text & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01741fd0 @ 0x01741fd0]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(txt_acc_code.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(txt_acc_code.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01741fd0 @ 0x01741fd0]
select * from trantypeser where bt = '${mField_48!no_1}'   and tran_type = '${mField_48!tran_type}'   and ser_val = '" & Format(txt_acc_code.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_48!no_1 & "' " & "  and tran_type = '" & mField_48!tran_type & "' " & "  and ser_val = '" & Format(txt_acc_code.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01743d80 @ 0x01743d80]
[Recordset.Find] "name = '${ctl_3d0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3d0.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01743d80 @ 0x01743d80]
Select * from inf where bt = 'JV'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01744f40 @ 0x01744f40]
select * from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01744f40 @ 0x01744f40]
update billhist set adj_amt = adj_amt - ${mField_74!adj_amt} where bt = '${mField_74!bt}'   and vchno = '${mField_74!VchNo}'   and tran_type = '${mField_74!tran_type}';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & mField_74!adj_amt & " " & "where bt = '" & mField_74!bt & "' " & "  and vchno = '" & mField_74!VchNo & "' " & "  and tran_type = '" & mField_74!tran_type & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01744f40 @ 0x01744f40]
delete from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "delete from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
delete from billhist where bt = ''   and tran_type = ''   and vchno = '';
-- VB6 Expression: "delete from billhist " & "where bt = '" & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = '';
-- VB6 Expression: "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
update billhist set adj_amt = adj_amt - " & (0 + ") & " where bt = ''   and tran_type = 'select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = ''   and vchno = '';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
delete from inf where bt = ''   and id_no = ''   and tran_type = '00';
-- VB6 Expression: "delete from inf " & "where bt = '" & "' " & "  and id_no = '" & "' " & "  and tran_type = '00'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
update billhist set adj_amt = adj_amt - " & (0 + ") & " where bt = ''   and tran_type = 'select * from payhist where bt = ''   and our_tran_type = ''   and our_vchno = ''   and vchno = ';
-- VB6 Expression: "update billhist set adj_amt = adj_amt - " & (0 + "") & " " & "where bt = '" & "' " & "  and tran_type = '" & "select * from payhist " & "where bt = '" & "' " & "  and our_tran_type = '" & "' " & "  and our_vchno = '" & "' " & "  and vchno = '"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_01746450 @ 0x01746450]
select * from trantypeser;

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0174b370 @ 0x0174b370]
Select * from inf where bt = 'JV'   and vchno = ''   and tran_type = '${ctl_3dc.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' " & "  and vchno = '" & "' " & "  and tran_type = '" & ctl_3dc.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0174b370 @ 0x0174b370]
delete * from infrem where bt = 'JV'   and id_no = '${cbo_no_1}';
-- VB6 Expression: "delete * from infrem " & "where bt = 'JV' " & "  and id_no = '" & cbo_no_1 & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_0174b370 @ 0x0174b370]
delete * from billhist where bt = 'JV'   and id_no = '';
-- VB6 Expression: "delete * from billhist " & "where bt = 'JV' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
[Recordset.Find] "id_no = '';
-- VB6 Expression: [Recordset.Find] "id_no = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
[Recordset.Find] "remcode = '${cbo_3d4.Value}';
-- VB6 Expression: [Recordset.Find] "remcode = '" & cbo_3d4.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
select * from eff where bt = 'JV'   and id_no = '' order by line_no;
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and id_no = '" & "' " & "order by line_no"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
mField_9c;
-- VB6 Expression: mField_9c

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Data_Assign @ 0x0174f640]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_017545e0 @ 0x017545e0]
[Recordset.Find] "name = '${ctl_3d0.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_3d0.Value & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_017545e0 @ 0x017545e0]
select * from billhist where bt = '${ctl_3d0.Value}'   and tran_type = '02" = ctl_3dc.Value & "'   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = '" & ctl_3d0.Value & "' " & "  and tran_type = '" & "02" = ctl_3dc.Value & "' " & "  and vchno = '" & "'"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmJv1.frm :: Proc_017545e0 @ 0x017545e0]
select * from payhist where bt = 'JV'   and our_vchno = '${cbo_no_1.Text}'   and our_tran_type = '${mRsTemp!tran_type}' order by refno;
-- VB6 Expression: "select * from payhist " & "where bt = 'JV' " & "  and our_vchno = '" & cbo_no_1.Text & "' " & "  and our_tran_type = '" & mRsTemp!tran_type & "' " & "order by refno"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmCheP1.frm :: Proc_01821fd0 @ 0x01821fd0]
select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty from pth_po a,ptl_po b,item c where a.acc_code = '${mRs}'   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and a.bt = '${mField_58}'   and a.bt = b.bt   and b.itemcode = c.itemcode   and b.rec_qty < b.tran_qty   and not (${mRsTemp}) order by a.vchno,b.line_no;
-- VB6 Expression: "select a.vchno,b.line_no,c.name,b.unit,b.tran_nos,b.tran_qty,b.rec_qty " & "from pth_po a,ptl_po b,item c " & "where a.acc_code = '" & mRs & "' " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and a.bt = '" & mField_58 & "' " & "  and a.bt = b.bt " & "  and b.itemcode = c.itemcode " & "  and b.rec_qty < b.tran_qty " & "  and not (" & mRsTemp & ") " & "order by a.vchno,b.line_no"
