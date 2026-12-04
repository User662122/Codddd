-- =============================================================================
-- Ledger, Trial Balance, P&L, Balance Sheet, Outstanding, Stock Registers, GST, VAT & TDS SQL Queries
-- Financial Reporting & Statutory Tax Compliance SQL logic
-- Total Reconstructed SQL Logic Entries: 1442
-- =============================================================================

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_00726f50 @ 0x00726f50]
select a.*,b.refno,b.refdate from eff a, inf b where a.acc_code = '${ctl_328!acc_code}'   and  (month(a.vchdate) = " & IIf(vVar_18, " or month(a.vchdate) = ", ") & "Val(${Val(Mid(mField_90, vVar_58, ctl_328!acc_code))}))  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(vVar_a8, "yyyymmdd") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.refno,b.refdate from eff a, inf b " & "where a.acc_code = '" & ctl_328!acc_code & "' " & "  and " & " (month(a.vchdate) = " & IIf(vVar_18, " or month(a.vchdate) = ", "") & "Val(" & Val(Mid(mField_90, vVar_58, ctl_328!acc_code)) & ")" & ")" & "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(vVar_a8, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_00726f50 @ 0x00726f50]
select * from eff where acc_code = '${ctl_328!acc_code}'   and month(vchdate) in (" & Left(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'", Len(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'")) & ")   and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "'   and convert(varchar,vchdate,112) <= '" & Format(vVar_b8, "yyyymmdd") & "' order by convert(varchar,vchdate,112),vchno;
-- VB6 Expression: "select * from eff " & "where acc_code = '" & ctl_328!acc_code & "' " & "  and month(vchdate) in (" & Left(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'", Len(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'")) & ") " & "  and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "' " & "  and convert(varchar,vchdate,112) <= '" & Format(vVar_b8, "yyyymmdd") & "' " & "order by convert(varchar,vchdate,112),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_00727eb0 @ 0x00727eb0]
select * from trantype where bt = 'PU'   and name = '${gVar_1893120}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and name = '" & gVar_1893120 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_00727eb0 @ 0x00727eb0]
select * from receiptmst where receiptdocno = 'select * from trantype where bt = 'PU' '   and tran_type = '${vVar_4c}'   and bt = 'PU';
-- VB6 Expression: "select * from receiptmst " & "where receiptdocno = '" & "select * from trantype " & "where bt = 'PU' " & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and bt = 'PU' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_0072bfc0 @ 0x0072bfc0]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_0072d790 @ 0x0072d790]
SELECT eff.Acc_Code, month(eff.vchdate) AS Mnt, Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT From eff where acc_code = '${mField_8c}'  and format(vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(vVar_e4, "yyyymmdd") & "' GROUP BY eff.Acc_Code, month(eff.vchdate);
-- VB6 Expression: "SELECT eff.Acc_Code, month(eff.vchdate) AS Mnt, " & "Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & "Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT From eff " & "where acc_code = '" & mField_8c & "'" & "  and format(vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(vVar_e4, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code, month(eff.vchdate) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_0072d790 @ 0x0072d790]
${10}       dbamt = Sum(convert(float,case dbcr when 'D' then tran_amt else 0 end)),        cramt = Sum(convert(float,case dbcr when 'C' then tran_amt else 0 end)) From eff where acc_code = '${mField_8c}'  and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "'   and convert(varchar,vchdate,112) <= '" & Format(vVar_f4, "yyyymmdd") & "' GROUP BY eff.Acc_Code, month(eff.vchdate);
-- VB6 Expression: 10 & "       dbamt = Sum(convert(float,case dbcr when 'D' then tran_amt else 0 end)), " & "       cramt = Sum(convert(float,case dbcr when 'C' then tran_amt else 0 end)) " & "From eff " & "where acc_code = '" & mField_8c & "'" & "  and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "' " & "  and convert(varchar,vchdate,112) <= '" & Format(vVar_f4, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code, month(eff.vchdate) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm :: Proc_0072d790 @ 0x0072d790]
select * from trantype;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00772930 @ 0x00772930]
delete from ldr2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00772930 @ 0x00772930]
[Recordset.Find] vVar_94;
-- VB6 Expression: [Recordset.Find] vVar_94

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007764d0 @ 0x007764d0]
select * from Control where prog_name = 'STKLDR';
-- VB6 Expression: "select * from Control " & "where prog_name = 'STKLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007764d0 @ 0x007764d0]
select * from ldr2 order by itemcode;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007764d0 @ 0x007764d0]
Select * from item order by name;
-- VB6 Expression: "Select * from item " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00778380 @ 0x00778380]
select * from tmpprn1 where frm_name = 'IMMLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00778380 @ 0x00778380]
select a.itemcode,a.name,a.op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no;
-- VB6 Expression: "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00778380 @ 0x00778380]
${ctl_374.Text} yyyymmdd select a.itemcode,a.name,a.op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "select a.itemcode,a.name,a.op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no ${vVar_1a0}';
-- VB6 Expression: ctl_374.Text & " " & "yyyymmdd" & " " & "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no" & " " & vVar_1a0 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00778380 @ 0x00778380]
delete from tmpprn1 where frm_name = 'IMMLDR'   and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "';
-- VB6 Expression: "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select * from tmpprn1 where frm_name = 'IMMLDR' order by code1,format(doc_date,'yyyymmdd');
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "order by code1,format(doc_date,'yyyymmdd') "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select a.itemcode,a.name,a.op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no;
-- VB6 Expression: "select a.itemcode,a.name,a.op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Text, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select a.itemcode,a.name,(a.qtymtropstock) as op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.line_no from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),iif(b.bt = 'PU',1,iif(b.bt = 'IS',2,iif(b.bt = 'RI',3,iif(b.bt = 'SL',4,99)))),b.doc_no;
-- VB6 Expression: "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.line_no " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),iif(b.bt = 'PU',1,iif(b.bt = 'IS',2,iif(b.bt = 'RI',3,iif(b.bt = 'SL',4,99)))),b.doc_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select * from ReceiptDet where receiptdocno = ''   and itemcode = " & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & "   and line_no = ${IIf(0, 1, 0)};
-- VB6 Expression: "select * from ReceiptDet " & "where receiptdocno = '" & "' " & "  and itemcode = " & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & " " & "  and line_no = " & IIf(0, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
delete from tmpprn1 where frm_name = 'IMMLDR'   and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "';
-- VB6 Expression: "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
delete from tmpprn1 where bal_1 = 0 and  bal_11 = 0  and bal_2 = 0 and bal_22 = 0 and op_bal = 0;
-- VB6 Expression: "delete from tmpprn1 " & "where bal_1 = 0 and  bal_11 = 0  and bal_2 = 0 and bal_22 = 0 and op_bal = 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b where a.itemcode = b.itemcode   and a.qtymtropstock <> 0   and a.itemcode not in (select val(code1) from tmpprn1);
-- VB6 Expression: "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & "  and a.itemcode not in (select val(code1) from tmpprn1)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
update tmpprn1 set sr_no = 3 where bt_disp = 'RI';
-- VB6 Expression: "update tmpprn1 " & "set sr_no = 3 " & "where bt_disp = 'RI'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
delete from TmpPrn_3;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select * from tmpprn_3;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0077f7a0 @ 0x0077f7a0]
select a.itemcode,op_st from item a, ldr2 b;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select a.itemcode,a.name,(a.qtymtropstock) as op_st,b.pur_sal_rate,a.prate,        b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.id_no,b.tran_date from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no;
-- VB6 Expression: "select a.itemcode,a.name,(a.qtymtropstock) as op_st,b.pur_sal_rate,a.prate, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.id_no,b.tran_date " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select b.*, a.refno,a.refdate from ptl b, pth a where a.bt = b.bt   and a.tran_type = b.tran_type   and a.id_no = b.id_no   and b.itemcode =    and b.bt = '" & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & "'  and b.id_no = '" = vVar_1b4 & "';
-- VB6 Expression: "select b.*, a.refno,a.refdate " & "from ptl b, pth a " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.id_no = b.id_no " & "  and b.itemcode = " & " " & "  and b.bt = '" & 0 = ("PU" = 0 Or "RE" = Format(0, "yyyymmdd")) & "'" & "  and b.id_no = '" & "" = vVar_1b4 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
delete from tmpprn1 where frm_name = 'IMMLDR'   and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "';
-- VB6 Expression: "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and format(tran_date,'yyyymmdd') < '" & Format(ctl_370.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b where a.itemcode = b.itemcode   and a.qtymtropstock <> 0   and a.itemcode not in (select val(code1 & '') from tmpprn1 where frm_name = 'IMMLDR');
-- VB6 Expression: "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & "  and a.itemcode not in (select val(code1 & '') from tmpprn1 where frm_name = 'IMMLDR')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
delete from tmpprn1 where op_bal + bal_1 - bal_2 <= 0;
-- VB6 Expression: "delete from tmpprn1 " & "where op_bal + bal_1 - bal_2 <= 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1 where frm_name = 'IMMLDR' Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1 where frm_name = 'IMMLDR'   and bt = 'PU' Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1 where frm_name = 'IMMLDR'   and bt <> 'PU'   and code1 = ''   and bal_11 = 0 Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & "  and code1 = '" & "' " & "  and bal_11 = 0 " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
delete from tmpprn1_tmp;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
insert into tmpprn1_tmp select a.* from tmpprn1 a where frm_name = 'IMMLDR'   and bt = 'PU';
-- VB6 Expression: "insert into tmpprn1_tmp " & "select a.* from tmpprn1 a " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1_tmp where frm_name = 'IMMLDR'   and bt = 'PU' Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1_tmp " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1_tmp where frm_name = 'IMMLDR'   and bt <> 'PU' Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1_tmp " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select * from tmpprn1 where frm_name = 'IMMLDR'   and bt <> 'PU'   and code1 = ''   and bal_2 > bal_22 Order by code1,doc_date,bt;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and bt <> 'PU' " & "  and code1 = '" & "' " & "  and bal_2 > bal_22 " & "Order by code1,doc_date,bt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
delete from tmpprn1 where frm_name = 'IMMLDR'   and code1 in (select code1 from tmpprn1 where frm_name = 'IMMLDR' and bt = 'PU');
-- VB6 Expression: "delete from tmpprn1 " & "where frm_name = 'IMMLDR' " & "  and code1 in (select code1 from tmpprn1 where frm_name = 'IMMLDR' and bt = 'PU') "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
insert into tmpprn1 select frm_name,code1, code2, bt, vchno,tran_date,doc_no,doc_date, naration, op_bal, bal_1, bal_2, run_bal,tran_type, totnetwgt, totpcs, color_desc, name, comp_nm, day_cr, prod_1, prod_2, sr_no, bt_disp, bal_11, bal_22, accname, tax_inv_no, tax_inv_date from tmpprn1_tmp  where frm_name = 'IMMLDR';
-- VB6 Expression: "insert into tmpprn1 " & "select frm_name,code1, code2, bt, vchno,tran_date,doc_no,doc_date, naration, op_bal, bal_1, bal_2, run_bal,tran_type, totnetwgt, totpcs, color_desc, name, comp_nm, day_cr, prod_1, prod_2, sr_no, bt_disp, bal_11, bal_22, accname, tax_inv_no, tax_inv_date from tmpprn1_tmp  " & "where frm_name = 'IMMLDR' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
delete from tmpprn1_tmp;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select a.itemcode,a.name,a.op_st,b.pur_sal_rate,a.prate;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
select a.itemcode,op_st from item a, ldr2 b;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
delete from tmpprn1 where frm_name = 'IMMLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select * from tmpprn1 where frm_name = 'IMMLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'IMMLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select a.itemcode,a.name,(a.qtymtropstock) as op_st,        b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.tran_type,b.acc_code from item a, itemtrn b where a.itemcode in (select itemcode from ldr2)   and a.itemcode = b.itemcode   and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no;
-- VB6 Expression: "select a.itemcode,a.name,(a.qtymtropstock) as op_st, " & "       b.bt,b.doc_no,b.doc_date,b.tran_qty,b.old_bal,b.new_bal,b.bt_disp,b.tran_type,b.acc_code " & "from item a, itemtrn b " & "where a.itemcode in (select itemcode from ldr2) " & "  and a.itemcode = b.itemcode " & "  and format(b.doc_date,'yyyymmdd') <= '" & Format(ctl_374.Value, "yyyymmdd") & "' " & "order by a.name,format(b.doc_date,'yyyymmdd'),b.doc_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
delete from tmpfifoitem;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b where a.itemcode = b.itemcode   and a.qtymtropstock <> 0   and a.itemcode not in (select itemcode from tmpfifoitem);
-- VB6 Expression: "select a.itemcode,(a.qtymtropstock) as op_st from item a, ldr2 b " & "where a.itemcode = b.itemcode " & "  and a.qtymtropstock <> 0 " & "  and a.itemcode not in (select itemcode from tmpfifoitem)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select * from tmpfifoitem where itemcode =  order by format(vchdate,'yyyymmdd');
-- VB6 Expression: "select * from tmpfifoitem " & "where itemcode = " & " " & "order by format(vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select a.itemcode,a.name,a.op_st,;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_007960a0 @ 0x007960a0]
select a.itemcode,op_st from item a, ldr2 b;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0079a360 @ 0x0079a360]
select a.*,b.name as INAME,b.unit_code,b.rate from tmpprn1 a, item b where  a.code2 = b.itemcode   and frm_name = 'IMMLDR' order by b.name,format(a.tran_date,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name as INAME,b.unit_code,b.rate " & "from tmpprn1 a, item b " & "where  a.code2 = b.itemcode " & "  and frm_name = 'IMMLDR' " & "order by b.name,format(a.tran_date,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_0079b900 @ 0x0079b900]
Select * from item where location >= '${ctl_368.Text}'   and location <= '${ctl_37c.Text}' order by name;
-- VB6 Expression: "Select * from item " & "where location >= '" & ctl_368.Text & "' " & "  and location <= '" & ctl_37c.Text & "' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmIML.frm :: Proc_0079d150 @ 0x0079d150]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmIML.frm :: Proc_0079d150 @ 0x0079d150]
select * from item;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmIML.frm :: Proc_0079d150 @ 0x0079d150]
where name between ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmIML.frm :: Proc_0079d150 @ 0x0079d150]
order by name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0084d160 @ 0x0084d160]
select name,bls_code,cl_bal from accmst where grp_flag <> 'Y'   and cl_bal <> 0   and (bls_code is null        or trim(bls_code) = '');
-- VB6 Expression: "select name,bls_code,cl_bal " & "from accmst " & "where grp_flag <> 'Y' " & "  and cl_bal <> 0 " & "  and (bls_code is null " & "       or trim(bls_code) = '')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0084dff0 @ 0x0084dff0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,b.name,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,b.name,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0084e840 @ 0x0084e840]
select * from tmptbr where op_bal+debit+credit+cl_bal <> 0 order by name;
-- VB6 Expression: "select * from tmptbr " & "where op_bal+debit+credit+cl_bal <> 0 " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0084e840 @ 0x0084e840]
select * from tmptbr where cl_bal <> 0 order by name;
-- VB6 Expression: "select * from tmptbr " & "where cl_bal <> 0 " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0084e840 @ 0x0084e840]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
delete from tmptbr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select * from tmptbr order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select a.* from eff a, tmptbr b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "' order by a.acc_code,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "order by a.acc_code,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
Delete from tmptbr_t;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select * from tmptbr_t;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select * from tmptbr order by final_grp,name;
-- VB6 Expression: "select * " & "from tmptbr " & "order by final_grp,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00852530 @ 0x00852530]
select * from accmst where acc_code = '';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
update tmpmst set op_bal = 0, grp_flag = 'Y' where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
select * from eff where format(vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Value, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_32c.Value, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
delete from tmptbr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
select * from tmptbr order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
update tmptbr set op_bal = 0 where op_bal > 0 and op_bal <= 0.01;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
update tmptbr set cl_bal = 0 where cl_bal > 0 and cl_bal <= 0.01;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag = 'Y'   and sr_no <= 90000 order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_0085c220 @ 0x0085c220]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag <> 'Y'   and left(a.fullpath,${Len(Trim(0))}) = '${Trim(0)}' order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
delete from tmptbr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
select * from tmptbr order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
update tmptbr set op_bal = 0 where op_bal > 0 and op_bal <= 0.01;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
update tmptbr set cl_bal = 0 where cl_bal > 0 and cl_bal <= 0.01;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag = 'Y'   and sr_no <= 90000 order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag = 'Y' " & "  and sr_no <= 90000 " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00862ba0 @ 0x00862ba0]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag <> 'Y'   and left(a.fullpath,${Len(Trim(0))}) = '${Trim(0)}' order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00869a00 @ 0x00869a00]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086b770 @ 0x0086b770]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086bd30 @ 0x0086bd30]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
delete * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_1) = '${mField_c8}';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_1) = '" & mField_c8 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_2) = 'GROSS LOSS C/F';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_1) = 'GROSS LOSS B/D';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " B/D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_1) = 'GROSS LOSS C/F';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_1) = 'GROSS " & "LOSS" & " C/F'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_2) = 'GROSS LOSS B/D';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_2) = 'GROSS " & "LOSS" & " B/D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(grp_name_1) = 'Total';
-- VB6 Expression: "select * from tmpbls " & "where trim(grp_name_1) = 'Total'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
select * from tmpbls where trim(name_2) = '${mField_c8}';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_2) = '" & mField_c8 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
${mRsCheck}where trim(name_2) = 'GROSS LOSS C/F';
-- VB6 Expression: mRsCheck & "where trim(name_2) = 'GROSS " & "LOSS" & " C/F'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
update tmpbls set grp_no_1 = 0 where grp_no_1 = 99;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0086d800 @ 0x0086d800]
update tmpbls set grp_no_2 = 0 where grp_no_2 = 99;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_330.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_330.Value, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07'))   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00889db0 @ 0x00889db0]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = 'A000000000'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00889db0 @ 0x00889db0]
[Recordset.Find] "parent_code = '${ctl_338!compon_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & ctl_338!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088b810 @ 0x0088b810]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088b810 @ 0x0088b810]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088b810 @ 0x0088b810]
delete * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088b810 @ 0x0088b810]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp or grp_flag = 'Y' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
insert into tmpmst select * from accmst where acc_type = '06'    or acc_type = '07'    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' " & "   or acc_type = '07' " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
${vVar_40}where (acc_type <> '06'        and acc_type <> '07')    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: vVar_40 & "where (acc_type <> '06' " & "       and acc_type <> '07') " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where (acc_type <> '06' and acc_type <> '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_330.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_32c.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where (acc_type <> '06' and acc_type <> '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07')                       where (acc_type <> '06' and acc_type <> '07')) order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07') " & "                      where (acc_type <> '06' and acc_type <> '07')) " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a07e0 @ 0x008a07e0]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a1ef0 @ 0x008a1ef0]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a1ef0 @ 0x008a1ef0]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a23d0 @ 0x008a23d0]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a23d0 @ 0x008a23d0]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a23d0 @ 0x008a23d0]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a2c10 @ 0x008a2c10]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a2c10 @ 0x008a2c10]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a2c10 @ 0x008a2c10]
delete * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a2c10 @ 0x008a2c10]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a2c10 @ 0x008a2c10]
select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a4070 @ 0x008a4070]
[Recordset.Find] "acc_code = '${mField_58}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_58 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a4070 @ 0x008a4070]
[Recordset.Find] "acc_code = '${mRsAux!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsAux!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a4070 @ 0x008a4070]
[Recordset.Find] "acc_code = '${mRs!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRs!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_320.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_31c.Value, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_320.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9c4f0 @ 0x00a9c4f0]
update trantype set print_sel = '';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9c4f0 @ 0x00a9c4f0]
select * from tmpout order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
mField_88;
-- VB6 Expression: mField_88

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
Select * from trantype;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
where not (bt = 'SL' or bt = 'CN' or bt = 'RE');

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
order by bt,name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
where not(bt = 'PU' or bt = 'DN' or bt = 'PA' );

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
Select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
where grp_flag <> 'Y';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00a9e830 @ 0x00a9e830]
order by name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
${vVar_18 & vVar_14}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_18 & vVar_14 & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
Select * from accgrp where (acc_type = '02' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
${vVar_14}where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
select * from  AgentMst Order By Name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa0800 @ 0x00aa0800]
where acc_type <= '04';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa1cd0 @ 0x00aa1cd0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and b.grp_flag <> 'Y'   and (b.acc_type = '02' or b.acc_type = '52')   and b.sys_flag <> 'Y' order by b.name,parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa1cd0 @ 0x00aa1cd0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and b.grp_flag <> 'Y'   and (b.acc_type = '01' or b.acc_type = '51')   and b.sys_flag <> 'Y' order by b.name,parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa28f0 @ 0x00aa28f0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa28f0 @ 0x00aa28f0]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = 'A000000000'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
vVar_48;
-- VB6 Expression: vVar_48

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from ldr2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from ldr2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from accmst where grp_code = '${ctl_374.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
DELETE FROM tmpout;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from accmst order by name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname from billhist a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_364.Text, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and b.name = c.name   and (b.acc_type = '02' or b.acc_type = '52')   and not (bt = 'SL' or bt = 'DN' or bt = 'RE');
-- VB6 Expression: "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_364.Text, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and not (bt = 'SL' or bt = 'DN' or bt = 'RE') "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname from billhist a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and b.name = c.name   and (b.acc_type = '01' or b.acc_type = '51')   and not(bt = 'PU' or bt = 'CN' or bt = 'PA' )   and a.tran_amt > a.adj_amt order by a.vchdate,a.vchno,bt,a.tran_type;
-- VB6 Expression: "select a.*,b.op_bal,b.op_dbcr,b.acc_type,b.name,c.agentname " & "from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_364.Value, "yyyymmdd") & "' and '" & Format(ctl_360.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and b.name = c.name " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and not(bt = 'PU' or bt = 'CN' or bt = 'PA' ) " & "  and a.tran_amt > a.adj_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from tmpout order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from agentmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from pth where bt = '${ctl_360}'   and id_no = 'yyyymmdd';
-- VB6 Expression: "select * from pth " & "where bt = '" & ctl_360 & "' " & "  and id_no = '" & "yyyymmdd" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from opbill where bt = ''  And Tran_Type = 'yyyymmdd' and id_no = 'yyyymmdd';
-- VB6 Expression: "select * from opbill " & "where bt = '" & "' " & " And Tran_Type = '" & "yyyymmdd" & "'" & " and id_no = '" & "yyyymmdd" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select sum(adj_amt + disc_amt) as AMT  from payhist where vchno = ''   and bt2 = '${ctl_35c.Text}'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "';
-- VB6 Expression: "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from payhist where vchno = ''   and bt2 = '${ctl_35c.Text}'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_35c.Text, "yyyymmdd") & "'" & "order by our_vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from tmpout where acc_code = '' and grp_flag = 1;
-- VB6 Expression: "select * from tmpout " & "where acc_code = '" & "' and grp_flag = 1 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
${vVar_88}where a.acc_code = b.acc_code   and b.name = ''   and a.total_amt - a.adj_amt > 0;
-- VB6 Expression: vVar_88 & "where a.acc_code = b.acc_code " & "  and b.name = '" & "' " & "  and a.total_amt - a.adj_amt > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from tmpout WHERE Name = '' and grp_flag = 3 order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "WHERE Name = '" & "' " & "and grp_flag = 3 " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from payhist where vchno = ''   and bt2 = '${ctl_35c.Text}'   and tran_type = 'yyyymmdd';
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & ctl_35c.Text & "' " & "  and tran_type = '" & "yyyymmdd" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
order by vchdate,vchno,bt,tran_type;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
yyyymmdd;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select distinct bt1,vchno1,tran_type1,comp_nm from tmpout where bill_amt = adj_amt;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from tmpout where bt1 = '${Date}'   and vchno1 = 'yyyymmdd'   and comp_nm = 'yyyymmdd';
-- VB6 Expression: "delete from tmpout " & "where bt1 = '" & Date & "' " & "  and vchno1 = '" & "yyyymmdd" & "' " & "  and comp_nm = '" & "yyyymmdd" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select distinct bt1,vchno1,tran_type1,vchdate,comp_nm from tmpout where grp_flag = 1;
-- VB6 Expression: "select distinct bt1,vchno1,tran_type1,vchdate,comp_nm " & "from tmpout " & "where grp_flag = 1"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from tmpout where bt1 = '${ctl_35c.Text}'   and vchno1 = 'yyyymmdd'   and comp_nm = 'yyyymmdd';
-- VB6 Expression: "delete from tmpout " & "where bt1 = '" & ctl_35c.Text & "' " & "  and vchno1 = '" & "yyyymmdd" & "' " & "  and comp_nm = '" & "yyyymmdd" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select distinct bt1,vchno1,tran_type1,comp_nm from tmpout where bill_amt <= ${ctl_37c.Text}  and grp_flag = 1;
-- VB6 Expression: "select distinct bt1,vchno1,tran_type1,comp_nm " & "from tmpout " & "where bill_amt <= " & ctl_37c.Text & "  and grp_flag = 1"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from tmpout where bt1 = '${ctl_37c.Text}'   and vchno1 = 'yyyymmdd'   and comp_nm = 'yyyymmdd';
-- VB6 Expression: "delete from tmpout " & "where bt1 = '" & ctl_37c.Text & "' " & "  and vchno1 = '" & "yyyymmdd" & "' " & "  and comp_nm = '" & "yyyymmdd" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from tmpout where name = '' and grp_flag = 1;
-- VB6 Expression: "select * from tmpout " & "where name = '" & "' " & "and grp_flag = 1 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from tmpout where name = '';
-- VB6 Expression: "delete from tmpout " & "where name = '" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
delete from tmpout where agentname not in (select name from ldr2);
-- VB6 Expression: "delete from tmpout " & "where agentname not in (select name from ldr2)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
where acc_type <= '04';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select a.*,b.name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
where (a.bt = 'PA' or a.bt = 'DN' or (a.bt = 'JV' and a.dbcr = 'D' and a.tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
where (bt = 'RE' or bt = 'CN' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select sum(a.adj_amt);

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
where a.our_vchno = ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from effline;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00ab8c10 @ 0x00ab8c10]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00ab8c10 @ 0x00ab8c10]
select a.*,b.shortname from tmpout a, trantype b where a.bt = b.bt   and a.tran_type = b.tran_type order by a.name,format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd'),vchno1,format(a.grp_flag,'00001');
-- VB6 Expression: "select a.*,b.shortname " & "from tmpout a, trantype b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "order by a.name,format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd'),vchno1,format(a.grp_flag,'00001')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00abca50 @ 0x00abca50]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00abca50 @ 0x00abca50]
select a.*,b.shortname from tmpout a, trantype b where a.bt = b.bt   and a.tran_type = b.tran_type order by a.agentname,a.name,format(a.vchdate_key,'uuuummdd'),vchno1,format(a.grp_flag,'00001'),format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd');
-- VB6 Expression: "select a.*,b.shortname " & "from tmpout a, trantype b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "order by a.agentname,a.name,format(a.vchdate_key,'uuuummdd'),vchno1,format(a.grp_flag,'00001'),format(a.sr_no,'00001'),format(a.vchdate,'uuuummdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac0880 @ 0x00ac0880]
select * from accmst where acc_code = 'A100000001';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac0880 @ 0x00ac0880]
select * from accbom where compon_code = 'A100000001';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac0880 @ 0x00ac0880]
select * from trantype where bt = 'JV' and tran_type = '51';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select * from inf where bt = 'JV'   and tran_type = '51' order by id_no;
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "  and tran_type = '51' " & "order by id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select * from eff where bt = 'JV'   and tran_type = '51'   and id_no = '${vVar_78}' order by id_no;
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & "  and id_no = '" & vVar_78 & "' " & "order by id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select * from eff where bt = 'JV'   and tran_type = '51' order by id_no;
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and tran_type = '51' " & "order by id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select * from accmst where (final_grp = 'A000000003'        or final_grp = 'A000000004')   and grp_flag <> 'Y'   and cl_bal <> 0 order by name;
-- VB6 Expression: "select * from accmst " & "where (final_grp = 'A000000003' " & "       or final_grp = 'A000000004') " & "  and grp_flag <> 'Y' " & "  and cl_bal <> 0 " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAuto.frm :: Proc_00ac1640 @ 0x00ac1640]
select uid from uid;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6d380 @ 0x00c6d380]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6d380 @ 0x00c6d380]
${vVar_20 & vVar_1c}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6d380 @ 0x00c6d380]
Select * from trantype where (bt = 'PU' or bt = 'CN' or bt = 'JV') order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6d380 @ 0x00c6d380]
${vVar_1c}where (bt = 'SL' or bt = 'DN' or bt = 'JV') order by bt,name;
-- VB6 Expression: vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
DELETE FROM tmpout;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select * from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select a.* from billhist a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Text, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and (${gVar_18935ac})   and adj_amt < tran_amt;
-- VB6 Expression: "select a.* from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Text, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select a.* from billhist a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and (${gVar_18935ac})   and adj_amt < tran_amt order by a.vchdate,a.vchno,bt,a.tran_type;
-- VB6 Expression: "select a.* from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac & ") " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select * from tmpout order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select * from payhist where vchno = ''   and bt2 = ''   and tran_type = 'yyyymmdd' order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "order by our_vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
${vVar_68}'   and total_amt - adj_amt > 0;
-- VB6 Expression: vVar_68 & "' " & "  and total_amt - adj_amt > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select a.* from billhist a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and (${gVar_18935ac};
-- VB6 Expression: "select a.* from billhist a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_324.Value, "yyyymmdd") & "'  and '" & Format(ctl_320.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and (" & gVar_18935ac

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
Select * from tmpout where tran_type = '98' and BT = 'SL';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
Select * from tmpout where tran_type = '01' and bt = 'SL' and vchno = '${Mid(0, 1, 8)}';
-- VB6 Expression: "Select * from tmpout where tran_type = '01' and bt = 'SL' and vchno = '" & Mid(0, 1, 8) & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
Select * from tmpout;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
update tmpout set pnd_amt = bill_amt + adj_amt;
-- VB6 Expression: "update tmpout " & "set pnd_amt = bill_amt + adj_amt"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
delete from tmpout where bt <> 'SL'   or (bill_amt = 0 And adj_amt = 0 And pnd_amt = 0);
-- VB6 Expression: "delete from tmpout " & "where bt <> 'SL' " & "  or (bill_amt = 0 And adj_amt = 0 And pnd_amt = 0) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select * from oppayhist;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
where acc_code = ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select * from eff;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
where (bt = 'PA' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
where (bt = 'RE' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
order by vchdate,vchno,bt,tran_type;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
select sum(adj_amt);

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_PLA.frm :: Proc_00c6ffe0 @ 0x00c6ffe0]
where our_vchno = ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm :: Proc_00c7c1e0 @ 0x00c7c1e0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm :: Proc_00c7e8a0 @ 0x00c7e8a0]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm :: Proc_00c7e8a0 @ 0x00c7e8a0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm :: Proc_00c7e8a0 @ 0x00c7e8a0]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumTree.frm :: Proc_00c7e8a0 @ 0x00c7e8a0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb75c0 @ 0x00cb75c0]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb8d90 @ 0x00cb8d90]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb8d90 @ 0x00cb8d90]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9300 @ 0x00cb9300]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9300 @ 0x00cb9300]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9300 @ 0x00cb9300]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9300 @ 0x00cb9300]
select * from accbom where compon_code in (select acc_code from accmst                       where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9300 @ 0x00cb9300]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
delete * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from accbom where compon_code in (select acc_code from accmst                       where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where not(acc_type = '06' or acc_type = '07') or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cb9f30 @ 0x00cb9f30]
select sum(debit),sum(credit) from tmpplr where left(trim(name),2) <> '**' and tot_flag <> '1';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cbc1c0 @ 0x00cbc1c0]
[Recordset.Find] "acc_code = '${mField_58}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_58 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cbc1c0 @ 0x00cbc1c0]
[Recordset.Find] "acc_code = '${mRsAux!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsAux!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cbc1c0 @ 0x00cbc1c0]
[Recordset.Find] "acc_code = '${mRs!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRs!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
update tmpmst set op_bal = 0 where grp_flag = 'Y';
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
select * from eff where format(vchdate,'yyyymmdd') <= '" & Format(ctl_320.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
where compon_code in (select acc_code from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
where acc_type = '06' or acc_type = '07' or grp_flag = 'Y');

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
where not (acc_type = '06' or acc_type = '07') or grp_flag = 'Y');

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
update tmpmst set op_bal = 0 where grp_flag = 'Y';
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_324.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_324.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_324.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_320.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_324.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_320.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cced40 @ 0x00cced40]
TRANSFORM Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS TVAL SELECT  d.final_grp,d.name, Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS tran_amt From eff a,accmst d Where a.acc_code = d.acc_code   and (d.final_grp = 'A000000003' or d.final_grp = 'A000000004') GROUP BY d.final_grp,d.name PIVOT format(a.vchdate,'yyyy-mm');
-- VB6 Expression: "TRANSFORM Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS TVAL " & "SELECT  d.final_grp,d.name, Sum(iif(a.dbcr = 'C',a.tran_amt,(-1) * a.tran_amt)) AS tran_amt " & "From eff a,accmst d " & "Where a.acc_code = d.acc_code " & "  and (d.final_grp = 'A000000003' or d.final_grp = 'A000000004') " & "GROUP BY d.final_grp,d.name " & "PIVOT format(a.vchdate,'yyyy-mm')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e2f820 @ 0x00e2f820]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e30e60 @ 0x00e30e60]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and (b.final_grp = 'A000000001' or b.final_grp = 'A000000002') order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and (b.final_grp = 'A000000001' or b.final_grp = 'A000000002') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e31180 @ 0x00e31180]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select a.*,b.bls_code from accbom a,accmst b where a.parent_code = b.acc_code order by b.bls_code,a.parent_code,a.compon_code;
-- VB6 Expression: "select a.*,b.bls_code " & "from accbom a,accmst b " & "where a.parent_code = b.acc_code " & "order by b.bls_code,a.parent_code,a.compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select a.*,b.bls_code,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code;
-- VB6 Expression: "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
delete * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
[Recordset.Find] "acc_code = 'A000000003';
-- VB6 Expression: [Recordset.Find] "acc_code = 'A000000003'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
[Recordset.Find] "acc_code = 'A000000004';
-- VB6 Expression: [Recordset.Find] "acc_code = 'A000000004'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e32280 @ 0x00e32280]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e33930 @ 0x00e33930]
[Recordset.Find] "acc_code = '${mField_58}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_58 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e33930 @ 0x00e33930]
[Recordset.Find] "acc_code = '${mRsAux!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsAux!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e33930 @ 0x00e33930]
[Recordset.Find] "acc_code = '${mRs!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRs!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
update tmpmst set op_bal = 0, grp_flag = 'Y' where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
select * from eff where format(vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e4a0c0 @ 0x00e4a0c0]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = 'A000000000'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e4a0c0 @ 0x00e4a0c0]
[Recordset.Find] "parent_code = '${ctl_328!compon_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & ctl_328!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e4b950 @ 0x00e4b950]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e51660 @ 0x00e51660]
select * from tmpout;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
select * from control where prog_name = 'SLVCHDOC';
-- VB6 Expression: "select * from control " & "where prog_name = 'SLVCHDOC'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
Select * from trantype where (bt = 'PU' or bt = 'CN' or bt = 'JV') order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
${vVar_1c}where (bt = 'SL' or bt = 'DN' or bt = 'JV') order by bt,name;
-- VB6 Expression: vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e53b10 @ 0x00e53b10]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
DELETE FROM tmpout;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from agentmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
delete from ldr2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from ldr2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from accmst where grp_code = '${ctl_37c.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_37c.Value & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
)   and adj_amt < tran_amt order by a.vchdate,a.vchno,bt,a.tran_type;
-- VB6 Expression: ") " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from tmpout order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select sum(adj_amt + disc_amt) as AMT  from payhist where vchno = '${txt_prog_name}'   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "';
-- VB6 Expression: "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from payhist where vchno = ''   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & "order by our_vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT from jvxref a, eff b where a.vchno1 = ''   and a.bt1 = 'yyyymmdd'   and a.tran_type1= 'yyyymmdd'   and a.vchno2 = '${ctl_364.Text}'   and a.bt2 = 'select * from payhist where vchno = ''   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'   and a.tran_type2 = '${vVar_1f8}'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.dbcr = 'D' group by b.bt,b.tran_type,b.vchno,b.vchdate;
-- VB6 Expression: "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' " & "group by b.bt,b.tran_type,b.vchno,b.vchdate"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT from jvxref a, eff b where a.vchno1 = ''   and a.bt1 = 'yyyymmdd'   and a.tran_type1= 'yyyymmdd'   and a.vchno2 = '${ctl_364.Text}'   and a.bt2 = 'select * from payhist where vchno = ''   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'   and a.tran_type2 = '${vVar_1f8}'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.dbcr = 'D';
-- VB6 Expression: "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.dbcr = 'D' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select a.*,b.agentname from eff a, ldr1 b where a.bt = '" & IIf(0, "PA", "RE") & "'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from pth where bt = 'PA'   and id_no = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = '" & IIf(0, "PA", "RE") & "' ';
-- VB6 Expression: "select * from pth " & "where bt = '" & "PA" & "' " & "  and id_no = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from opbill where bt = '${txt_prog_name}'  And Tran_Type = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = '" & IIf(0, "PA", "RE") & "' ' and id_no = '${ctl_36c.Text}';
-- VB6 Expression: "select * from opbill " & "where bt = '" & txt_prog_name & "' " & " And Tran_Type = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & "'" & " and id_no = '" & ctl_36c.Text & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select sum(adj_amt) from payhist where bt = '${txt_prog_name}'   and our_vchno = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = '" & IIf(0, "PA", "RE") & "' '   and our_tran_type = '${ctl_36c.Text}'   and acc_code = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = '" & IIf(0, "PA", "RE") & "'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '';
-- VB6 Expression: "select sum(adj_amt) from payhist " & "where bt = '" & txt_prog_name & "' " & "  and our_vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = '" & IIf(0, "PA", "RE") & "' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from payhist where vchno = '${txt_prog_name}'   and bt2 = 'yyyymmdd'   and tran_type = '${ctl_36c.Text}'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & ctl_36c.Text & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & "order by our_vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from payhist where bt = '${txt_prog_name}'   and our_vchno = 'yyyymmdd'   and our_tran_type = '${ctl_36c.Text}'   and acc_code = '${ctl_364.Text}'   and bt2 = 'CN';
-- VB6 Expression: "select * from payhist " & "where bt = '" & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & ctl_364.Text & "' " & "  and bt2 = 'CN' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
${vVar_a8 & vVar_b8 & txt_prog_name}'   and our_vchno = 'yyyymmdd'   and our_tran_type = '${ctl_36c.Text}'   and acc_code = '${ctl_364.Text}'   and bt2 = 'DN';
-- VB6 Expression: vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & "  and our_tran_type = '" & ctl_36c.Text & "' " & "  and acc_code = '" & ctl_364.Text & "' " & "  and bt2 = 'DN' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select a.*,b.agentname from eff a, ldr1 b where a.bt = 'CN'   and a.dbcr = 'D'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'CN' " & "  and a.dbcr = 'D' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Text, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select a.*,b.agentname from eff a, ldr1 b where a.bt = 'DN'   and a.dbcr = 'C'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from pth where bt = '${ctl_36c.Value}'   and id_no = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = 'DN'   and a.dbcr = 'C'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "';
-- VB6 Expression: "select * from pth " & "where bt = '" & ctl_36c.Value & "' " & "  and id_no = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from opbill where bt = '${txt_prog_name}'  And Tran_Type = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = 'DN'   and a.dbcr = 'C'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and id_no = 'yyyymmdd';
-- VB6 Expression: "select * from opbill " & "where bt = '" & txt_prog_name & "' " & " And Tran_Type = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "'" & " and id_no = '" & "yyyymmdd" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select sum(adj_amt+disc_amt) from payhist where bt2 = '${txt_prog_name}'   and vchno = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = 'DN'   and a.dbcr = 'C'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "'   and tran_type = 'yyyymmdd'   and acc_code = 'select a.*,b.agentname from eff a, ldr1 b where a.bt = 'DN'   and a.dbcr = 'C'   and a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' order by format(a.vchdate,'yyyymmdd'),vchno';
-- VB6 Expression: "select sum(adj_amt+disc_amt) from payhist " & "where bt2 = '" & txt_prog_name & "' " & "  and vchno = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & "select a.*,b.agentname " & "from eff a, ldr1 b " & "where a.bt = 'DN' " & "  and a.dbcr = 'C' " & "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_36c.Value, "yyyymmdd") & "' and '" & Format(txt_prog_name.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),vchno" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from payhist where vchno = '${txt_prog_name}'   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'" & "order by our_vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from payhist where bt = '${txt_prog_name}'   and our_vchno = 'yyyymmdd'   and our_tran_type = 'yyyymmdd'   and acc_code = '${ctl_364.Text}'   and bt2 = 'CN';
-- VB6 Expression: "select * from payhist " & "where bt = '" & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & ctl_364.Text & "' " & "  and bt2 = 'CN' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
${vVar_a8 & vVar_b8 & txt_prog_name}'   and our_vchno = 'yyyymmdd'   and our_tran_type = 'yyyymmdd'   and acc_code = '${ctl_364.Text}'   and bt2 = 'DN';
-- VB6 Expression: vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' " & "  and acc_code = '" & ctl_364.Text & "' " & "  and bt2 = 'DN' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from tmpout where acc_code = '${txt_prog_name}';
-- VB6 Expression: "select * from tmpout " & "where acc_code = '" & txt_prog_name & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
${vVar_a8 & txt_prog_name}'   and total_amt - adj_amt > 0;
-- VB6 Expression: vVar_a8 & txt_prog_name & "' " & "  and total_amt - adj_amt > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
${vVar_a8 & vVar_b8 & txt_prog_name}'   and our_vchno = 'yyyymmdd'   and our_tran_type = 'yyyymmdd';
-- VB6 Expression: vVar_a8 & vVar_b8 & txt_prog_name & "' " & "  and our_vchno = '" & "yyyymmdd" & "' " & "  and our_tran_type = '" & "yyyymmdd" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select sum(adj_amt + excess_amt) from payhist where ((our_vchno = ''   and bt = '" & ((0 And "DN" = 0) And "C" = vVar_a8 & txt_prog_name & "' ") & "'   and our_tran_type = 'yyyymmdd      or (vchno = '${ctl_364.Text}'   and bt2 = 'select * from payhist where vchno = '${txt_prog_name}'   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'   and tran_type = '${vVar_1f8}'))   and acc_code = 'select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT from jvxref a, eff b where a.vchno1 = ''   and a.bt1 = 'yyyymmdd'   and a.tran_type1= 'yyyymmdd'   and a.vchno2 = '${ctl_364.Text}'   and a.bt2 = 'select * from payhist where vchno = ''   and bt2 = 'yyyymmdd'   and tran_type = 'yyyymmdd'   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "'   and a.tran_type2 = '${vVar_1f8}'   and a.bt = b.bt   and a.tran_type = b.tran_type ';
-- VB6 Expression: "select sum(adj_amt + excess_amt) " & "from payhist " & "where ((our_vchno = '" & "' " & "  and bt = '" & ((0 And "DN" = 0) And "C" = vVar_a8 & txt_prog_name & "' ") & "' " & "  and our_tran_type = '" & "yyyymmdd" & " " & "     or (vchno = '" & ctl_364.Text & "' " & "  and bt2 = '" & "select * " & "from payhist " & "where vchno = '" & txt_prog_name & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & "  and tran_type = '" & vVar_1f8 & "')) " & "  and acc_code = '" & "select b.bt,b.tran_type,b.vchno,b.vchdate,sum(b.tran_amt) as TRANAMT " & "from jvxref a, eff b " & "where a.vchno1 = '" & "' " & "  and a.bt1 = '" & "yyyymmdd" & "' " & "  and a.tran_type1= '" & "yyyymmdd" & "' " & "  and a.vchno2 = '" & ctl_364.Text & "' " & "  and a.bt2 = '" & "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & "yyyymmdd" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_364.Text, "yyyymmdd") & "' " & "  and a.tran_type2 = '" & vVar_1f8 & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from effline where bt = ''   and id_no = '" & (0 > ("select sum(adj_amt + excess_amt) from payhist where ((our_vchno = '" - 0) Or IsNull("select sum(adj_amt + excess_amt) from payhist where ((our_vchno = ''   and bt = '")) & "'   and line_no = yyyymmdd;
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and id_no = '" & (0 > ("select sum(adj_amt + excess_amt) " & "from payhist " & "where ((our_vchno = '" - 0) Or IsNull("select sum(adj_amt + excess_amt) " & "from payhist " & "where ((our_vchno = '" & "' " & "  and bt = '")) & "' " & "  and line_no = " & "yyyymmdd"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select distinct bt1,vchno1,tran_type1 from tmpout where bill_amt = adj_amt and grp_flag = 1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
delete from tmpout where bt1 = '${Date}' and vchno1 = '${ctl_364.Text}' and tran_type1 = '" & Format(ctl_364.Text, "yyyymmdd") & "';
-- VB6 Expression: "delete from tmpout where bt1 = '" & Date & "' and vchno1 = '" & ctl_364.Text & "' and tran_type1 = '" & Format(ctl_364.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
delete from tmpout where agentname not in (select name from ldr2);
-- VB6 Expression: "delete from tmpout " & "where agentname not in (select name from ldr2)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from tmpout where bt = 'SL'   and len(bill_no & '') > 0;
-- VB6 Expression: "select * from tmpout " & "where bt = 'SL' " & "  and len(bill_no & '') > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select a.*,c.agentname;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
where format(a.vchdate,'yyyymmdd') between ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from oppayhist;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
select * from eff;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
where (bt = 'PA' or bt = 'DN' or bt = 'SL' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e568e0 @ 0x00e568e0]
order by vchdate,vchno,bt,tran_type;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7b8a0 @ 0x00e7b8a0]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y'   and trim(right(name,5)) <> '(EXC)';
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7b8a0 @ 0x00e7b8a0]
${prg_334 & vVar_4c}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y'   and trim(right(name,5)) <> '(EXC)'   and trim(right(name,5)) = '(EXC)' order by name;
-- VB6 Expression: prg_334 & vVar_4c & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "  and trim(right(name,5)) <> '(EXC)' " & "  and trim(right(name,5)) = '(EXC)' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7b8a0 @ 0x00e7b8a0]
Select * from accgrp where (acc_type = '02' or acc_type = '52')   and trim(right(name,5)) <> '(EXC)';
-- VB6 Expression: "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "  and trim(right(name,5)) <> '(EXC)' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7b8a0 @ 0x00e7b8a0]
${vVar_4c}where (acc_type = '01' or acc_type = '51')   and trim(right(name,5)) <> '(EXC)'   and trim(right(name,5)) = '(EXC)' order by name;
-- VB6 Expression: vVar_4c & "where (acc_type = '01' or acc_type = '51') " & "  and trim(right(name,5)) <> '(EXC)' " & "  and trim(right(name,5)) = '(EXC)' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7b8a0 @ 0x00e7b8a0]
select * from  AgentMst Order By Name;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7e0e0 @ 0x00e7e0e0]
select a.*,b.name AS ANAME,c.shortname from tmpout a, accmst b, trantype c where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname " & "from tmpout a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7e0e0 @ 0x00e7e0e0]
select a.*,b.name AS ANAME,c.shortname,d.city from tmpout a, accmst b, trantype c, addr d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and a.acc_code = d.acc_code order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname,d.city " & "from tmpout a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code " & "order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e7e0e0 @ 0x00e7e0e0]
delete from tmpout where grp_flag = 3 or grp_flag = 4;
-- VB6 Expression: "delete from tmpout " & "where grp_flag = 3 or grp_flag = 4 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand.frm :: Proc_00e85a40 @ 0x00e85a40]
select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME from tmpout a, accmst b, trantype c, accgrp d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and b.grp_code = d.grp_code order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME " & "from tmpout a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & "order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8ac60 @ 0x00e8ac60]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8d160 @ 0x00e8d160]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8d160 @ 0x00e8d160]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8d160 @ 0x00e8d160]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8d160 @ 0x00e8d160]
select a.*,b.name,b.grp_flag from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name,b.grp_flag from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
select * from tmpprn2;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_340.Text, "yyyymmdd") & "'   and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_340.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
select * from eff where bt = ''   and id_no = '${(IIf(0, 0, 0) + ctl_344.Text)}'   and acc_code <> '${vVar_17c}' and dbcr <> '${vVar_1ac}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & (IIf(0, 0, 0) + ctl_344.Text) & "' " & "  and acc_code <> '" & vVar_17c & "' and dbcr <> '" & vVar_1ac & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
code1 = ''   and code2 = 'select * from eff where bt = ''   and id_no = '';
-- VB6 Expression: "code1 = '" & "' " & "  and code2 = '" & "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
delete from tmpprn2 where code2_flg <> 'Y';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnSumAcTree.frm :: Proc_00e8e330 @ 0x00e8e330]
where code2 = ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed00e0 @ 0x00ed00e0]
delete from ldr3;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed00e0 @ 0x00ed00e0]
select * from ldr3 order by acc_code_grp,acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed00e0 @ 0x00ed00e0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
select a.*,b.name,b.grp_flag from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name,b.grp_flag from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed2890 @ 0x00ed2890]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and b.grp_flag = 'Y' order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and b.grp_flag = 'Y' " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_348.Text, "yyyymmdd") & "';
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_348.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select * from trantype order by bt,tran_type  and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = '${vVar_194}'   and acc_code2 = '${vVar_1d4}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_194 & "' " & "  and acc_code2 = '" & vVar_1d4 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select * from effline where bt = ''   and vchno = 'yyyymmdd'   and tran_type = '${vVar_194}'   and line_no = ${IIf(0 = vVar_1d4, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_194 & "' " & "  and line_no = " & IIf(0 = vVar_1d4, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select * from effline where bt = ''   and vchno = 'bt = ''   and tran_type = ''   and tran_type = '" & (0 Or " = ") & "'   and line_no = " & IIf(0 = IIf((0 Or " = Trim(0)), 0, Trim(0) & "'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)), 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = "") & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select naration from ptl where bt = ''   and id_no = 'bt = ''   and tran_type = ''   and acc_code = '" & (0 Or " = ") & "';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & (0 Or "" = "") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ed3960 @ 0x00ed3960]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,d.acc_code_grp from accmst a, eff b, inf c, ldr3 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_348.Text, "yyyymmdd") & "';
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,d.acc_code_grp " & "from accmst a, eff b, inf c, ldr3 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_348.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select * from trantype order by bt,tran_type  and b.tran_type <> '51' order by d.sr_no,d.acc_code_grp,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type" & "  and b.tran_type <> '51' " & "order by d.sr_no,d.acc_code_grp,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,b.acc_code_grp  from accmst a ,ldr3 b where a.acc_code = b.acc_code    and a.acc_code not in (select acc_code from eff)   and b.acc_code_grp = '${ctl_348.Text}'   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,b.acc_code_grp  " & "from accmst a ,ldr3 b " & "where a.acc_code = b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and b.acc_code_grp = '" & ctl_348.Text & "' " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select * from eff where bt = ''   and tran_type = 'yyyymmdd'   and vchno = '${vVar_1bc}'   and acc_code2 = '${vVar_1fc}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & "yyyymmdd" & "' " & "  and vchno = '" & vVar_1bc & "' " & "  and acc_code2 = '" & vVar_1fc & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select * from effline where bt = ''   and vchno = 'yyyymmdd'   and tran_type = '${vVar_1bc}'   and line_no = ${IIf(0 = vVar_1fc, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "yyyymmdd" & "' " & "  and tran_type = '" & vVar_1bc & "' " & "  and line_no = " & IIf(0 = vVar_1fc, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select * from effline where bt = ''   and vchno = ''" = 0 & "'   and tran_type = 'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)}'   and line_no = " & IIf(0 = IIf((0 Or " = 0), 0, Trim(0) & "'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)), 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "'" & "" = 0 & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = 0), 0, Trim(0) & "'" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeACGrp.frm :: Proc_00ee1ed0 @ 0x00ee1ed0]
select naration from ptl where bt = ''   and id_no = ''" = 0 & "'   and acc_code = 'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)}';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "'" & "" = 0 & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef1f90 @ 0x00ef1f90]
select acc_code,name from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef1f90 @ 0x00ef1f90]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef1f90 @ 0x00ef1f90]
Select distinct refno from inf where bt = 'RE' and refno is not null order by refno;
-- VB6 Expression: "Select distinct refno from inf " & "where bt = 'RE' and refno is not null " & "order by refno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef22d0 @ 0x00ef22d0]
select * from inf where bt = 'RE'   and refno between '${ctl_30c.Value}' and '${CrystalReport1.Value}' order by refno;
-- VB6 Expression: "select * from inf " & "where bt = 'RE' " & "  and refno between '" & ctl_30c.Value & "' and '" & CrystalReport1.Value & "' " & "order by refno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef22d0 @ 0x00ef22d0]
select * from eff where bt = 'No Data For Listing'   and id_no = '${vVar_c4}'   and acc_code <> '${vVar_104}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "No Data For Listing" & "' " & "  and id_no = '" & vVar_c4 & "' " & "  and acc_code <> '" & vVar_104 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBSP.frm :: Proc_00ef22d0 @ 0x00ef22d0]
select * from effline where bt = 'JV'   and id_no = '${vVar_c4}'   and acc_code = '${vVar_104}'   and line_no = ${vVar_144};
-- VB6 Expression: "select * from effline " & "where bt = '" & "JV" & "' " & "  and id_no = '" & vVar_c4 & "' " & "  and acc_code = '" & vVar_104 & "' " & "  and line_no = " & vVar_144

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01036180 @ 0x01036180]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01037eb0 @ 0x01037eb0]
select * from control where prog_name = 'ONHAND';
-- VB6 Expression: "select * from control " & "where prog_name = 'ONHAND'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01037eb0 @ 0x01037eb0]
select * from accmst where acc_code = '" & mField_4c!Series & Format(mField_4c!no_1, "000000000") & "';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & mField_4c!Series & Format(mField_4c!no_1, "000000000") & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01037eb0 @ 0x01037eb0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01038a80 @ 0x01038a80]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,iif(lvl> 2,b.name,bls_code),compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,iif(lvl> 2,b.name,bls_code),compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
delete * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select * from tmpbls where trim(name_1) = '${mField_b0}';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_1) = '" & mField_b0 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select * from tmpbls where trim(name_2) = 'Net Profit';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_2) = 'Net Profit'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_0103aab0 @ 0x0103aab0]
select * from tmpbls where trim(name_2) = '${mField_b0}';
-- VB6 Expression: "select * from tmpbls " & "where trim(name_2) = '" & mField_b0 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01040130 @ 0x01040130]
[Recordset.Find] "acc_code = '${mField_60}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_60 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01040130 @ 0x01040130]
[Recordset.Find] "acc_code = '${mRsAux!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsAux!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01040130 @ 0x01040130]
[Recordset.Find] "acc_code = '${mRs!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRs!compon_code & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
update tmpmst set op_bal = 0, grp_flag = 'Y' where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
select * from eff where format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Value, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y'))   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y')) " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07' or grp_flag = 'Y')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060180 @ 0x01060180]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060180 @ 0x01060180]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060180 @ 0x01060180]
delete * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060180 @ 0x01060180]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07' or grp_flag = 'Y'    or acc_code = final_grp;
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' or grp_flag = 'Y' " & "   or acc_code = final_grp "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' or grp_flag = 'Y') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_01066440 @ 0x01066440]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_01066440 @ 0x01066440]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_01067050 @ 0x01067050]
select * from control where prog_name = 'CASHONHAND';
-- VB6 Expression: "select * from control " & "where prog_name = 'CASHONHAND'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_01067050 @ 0x01067050]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_01067050 @ 0x01067050]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select * from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select a.* from accmst a, ldr1 b where a.acc_code = b.acc_code;
-- VB6 Expression: "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT from eff a, ldr1 b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "group by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,        e.name as name2 from eff b, inf c, accmst e where b.acc_code = e.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.dbcr = 'C'   and c.tran_type = b.tran_type   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' order by format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2 " & "from eff b, inf c, accmst e " & "where b.acc_code = e.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.dbcr = 'C' " & "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,        e.name as name2,f.ldr_seq from eff b, inf c, accmst e, ldr_seq f where b.acc_code = e.acc_code   and c.bt = f.bt   and c.bt = b.bt   and c.vchno = b.vchno   and b.dbcr = 'D'   and c.tran_type = b.tran_type   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.vchno;
-- VB6 Expression: "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2,f.ldr_seq " & "from eff b, inf c, accmst e, ldr_seq f " & "where b.acc_code = e.acc_code " & "  and c.bt = f.bt " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.dbcr = 'D' " & "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_010673a0 @ 0x010673a0]
select * from pth where (bt = 'SL' or bt = 'PU')   and paymode = 'CH';
-- VB6 Expression: "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & "  and paymode = 'CH' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select * from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select a.* from accmst a, ldr1 b where a.acc_code = b.acc_code;
-- VB6 Expression: "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select * from pth where (bt = 'SL' or bt = 'PU')   and paymode = 'CH'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "';
-- VB6 Expression: "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & "  and paymode = 'CH' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT from eff a, ldr1 b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "group by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select b.vchdate,b.bt,b.tran_type,b.vchno,b.dbcr,b.acc_code,b.acc_code2,b.tran_amt,b.naration,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,        e.name as name2,iif(b.dbcr = 'D','1','2') as dbcrsr,b.line_no,F.LDR_SEQ from eff b, inf c, accmst e, ldr_seq f where b.acc_code = e.acc_code   and c.bt = f.bt   and c.bt = b.bt   and c.vchno = b.vchno   and c.tran_type = b.tran_type   and format(b.vchdate,'yyyymmdd') = '" & Format(Me, "yyyymmdd") & "' order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.bt,b.tran_type,b.vchno,b.dbcr;
-- VB6 Expression: "select b.vchdate,b.bt,b.tran_type,b.vchno,b.dbcr,b.acc_code,b.acc_code2,b.tran_amt,b.naration, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2,iif(b.dbcr = 'D','1','2') as dbcrsr,b.line_no,F.LDR_SEQ " & "from eff b, inf c, accmst e, ldr_seq f " & "where b.acc_code = e.acc_code " & "  and c.bt = f.bt " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') = '" & Format(Me, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.bt,b.tran_type,b.vchno,b.dbcr"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select * from effline where bt = 'yyyymmdd'   and vchno = 'bt = 'yyyymmdd'   and id_no = '" & ("SL" = "yyyymmdd" Or "PU" = Format(Me, "yyyymmdd") & "yyyymmdd") & "'   and tran_type = 'select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT from eff a, ldr1 b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' '   and line_no = ${IIf(0 = vVar_184, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "yyyymmdd" & "' " & "  and vchno = '" & "bt = '" & "yyyymmdd" & "' " & "  and id_no = '" & ("SL" = "yyyymmdd" Or "PU" = Format(Me, "yyyymmdd") & "yyyymmdd") & "' " & "  and tran_type = '" & "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "' " & "  and line_no = " & IIf(0 = vVar_184, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm :: Proc_0106abc0 @ 0x0106abc0]
select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT from eff a, ldr1 b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(mField_60, "yyyymmdd") & "' group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & Format(mField_60, "yyyymmdd") & "' " & "group by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01070320 @ 0x01070320]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01072020 @ 0x01072020]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and (b.final_grp = 'A000000003' or b.final_grp = 'A000000004') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01072690 @ 0x01072690]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01076330 @ 0x01076330]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01076330 @ 0x01076330]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01076330 @ 0x01076330]
select * from accbom order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01076330 @ 0x01076330]
delete * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01076330 @ 0x01076330]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select a.*,b.name from accbom a,accmst b where a.compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07'                          or grp_flag = 'Y')   and a.compon_code = b.acc_code order by a.parent_code,iif(b.lvl> 2,b.name,b.bls_code),a.compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' " & "                         or grp_flag = 'Y') " & "  and a.compon_code = b.acc_code " & "order by a.parent_code,iif(b.lvl> 2,b.name,b.bls_code),a.compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select a.*,b.name,b.grp_flag from accbom a,accmst b where a.compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07'                          or grp_flag = 'Y')   and a.compon_code = b.acc_code order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code;
-- VB6 Expression: "select a.*,b.name,b.grp_flag from accbom a,accmst b " & "where a.compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' " & "                         or grp_flag = 'Y') " & "  and a.compon_code = b.acc_code " & "order by a.parent_code,trim(b.bls_code & ''),b.name,a.compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
delete * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select * from tmpbls;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
update tmpbls set grp_no_1 = 0 where grp_no_1 = 99;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
update tmpbls set grp_no_2 = 0 where grp_no_2 = 99;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select * from accbom where compon_code not in (select acc_code from accmst                       where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code not in (select acc_code from accmst " & "                      where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01078980 @ 0x01078980]
select a.*,b.bls_code,b.name from accbom a,accmst b where a.compon_code = b.acc_code   and compon_code not in (select acc_code from accmst                       where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') order by a.parent_code, trim(b.bls_code & ''),b.name,a.compon_code;
-- VB6 Expression: "select a.*,b.bls_code,b.name " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and compon_code not in (select acc_code from accmst " & "                      where (acc_type = '06' or acc_type = '07') and grp_flag <> 'Y') " & "order by a.parent_code, trim(b.bls_code & ''),b.name,a.compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Value, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') < '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07'))   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where not(acc_type = '06' or acc_type = '07')) order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where not(acc_type = '06' or acc_type = '07')) " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and tran_type <> '51' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and tran_type <> '51' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f3b0 @ 0x0108f3b0]
select * from tmpmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f3b0 @ 0x0108f3b0]
select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07') order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07') " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f3b0 @ 0x0108f3b0]
delete * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f3b0 @ 0x0108f3b0]
select * from tmpplr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp;
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07') order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
where acc_type = '06' or acc_type = '07' where (acc_type <> '06' and acc_type <> '07')    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: "where acc_type = '06' or acc_type = '07' " & "where (acc_type <> '06' and acc_type <> '07') " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
update tmpmst set op_bal = 0 where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0 " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where acc_type = '06' or acc_type = '07'                          or grp_flag = 'Y') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Text, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where acc_type = '06' or acc_type = '07' " & "                         or grp_flag = 'Y') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
select * from eff where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "'   and acc_code in (select acc_code from accmst                    where (acc_type <> '06' and acc_type <> '07')                       or grp_flag = 'Y') order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') >= '" & Format(ctl_300.Value, "yyyymmdd") & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and acc_code in (select acc_code from accmst " & "                   where (acc_type <> '06' and acc_type <> '07') " & "                      or grp_flag = 'Y') " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
Select * from accbom where compon_code in (select acc_code from accmst                       where acc_type = '06' or acc_type = '07'                          or grp_flag = 'Y') order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "where compon_code in (select acc_code from accmst " & "                      where acc_type = '06' or acc_type = '07' " & "                         or grp_flag = 'Y') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
${vVar_44 & vVar_40}                      where (acc_type <> '06' and acc_type <> '07')                          or grp_flag = 'Y') order by compon_code,parent_code;
-- VB6 Expression: vVar_44 & vVar_40 & "                      where (acc_type <> '06' and acc_type <> '07') " & "                         or grp_flag = 'Y') " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_01196780 @ 0x01196780]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,b.name,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,b.name,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_01196a70 @ 0x01196a70]
select * from tmptbr where op_bal+debit+credit+cl_bal <> 0 order by name;
-- VB6 Expression: "select * from tmptbr " & "where op_bal+debit+credit+cl_bal <> 0 " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_01196a70 @ 0x01196a70]
select * from tmptbr where cl_bal <> 0 order by name;
-- VB6 Expression: "select * from tmptbr " & "where cl_bal <> 0 " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_01196a70 @ 0x01196a70]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
delete from tmptbr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select * from tmptbr order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select a.* from eff a, tmptbr b where a.acc_code = b.acc_code   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' order by a.acc_code,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.* from eff a, tmptbr b " & "where a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "order by a.acc_code,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
Delete from tmptbr_t;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select * from tmptbr_t;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select * from tmptbr order by final_grp,name;
-- VB6 Expression: "select * " & "from tmptbr " & "order by final_grp,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119a4a0 @ 0x0119a4a0]
select * from accmst where acc_code = '';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
delete from tmpmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
update tmpmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update tmpmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
update tmpmst set op_bal = 0, grp_flag = 'Y' where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update tmpmst " & "set op_bal = 0, grp_flag = 'Y' " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
select * from eff where format(vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' order by acc_code;
-- VB6 Expression: "select * from eff " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_308.Text, "yyyymmdd") & "' " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
Select * from tmpmst order by acc_code;
-- VB6 Expression: "Select * from tmpmst " & "order by acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
delete from tmptbr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select * from Ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select * from accmst order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
vVar_174;
-- VB6 Expression: vVar_174

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
vVar_1a4;
-- VB6 Expression: vVar_1a4

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select * from tmptbr order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag = 'Y' and sr_no <= 90000 order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag = 'Y' and sr_no <= 90000 " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select a.* from tmptbr a, accmst b where a.acc_code = b.acc_code   and b.grp_flag <> 'Y'   and left(a.fullpath,${Len(Trim(0))}) = '${Trim(0)}' order by a.acc_code;
-- VB6 Expression: "select a.* from tmptbr a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and left(a.fullpath," & Len(Trim(0)) & ") = '" & Trim(0) & "' " & "order by a.acc_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
from eff a, Ldr1 b where a.acc_Code = b.Acc_Code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
group by a.Acc_Code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_011a4070 @ 0x011a4070]
select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMTEff,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMTeff;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
vVar_70;
-- VB6 Expression: vVar_70

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
where grp_flag <> 'Y';

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
select * from tmpprn1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011aa540 @ 0x011aa540]
order by sr_no,code1,format(tran_date,'yyyymmdd'),prod_1,bal_11,format(tran_date,'yyyymmdd'),sr_no;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ad8d0 @ 0x011ad8d0]
select * from control where prog_name = 'SLVCHDOC';
-- VB6 Expression: "select * from control " & "where prog_name = 'SLVCHDOC'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ad8d0 @ 0x011ad8d0]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ad8d0 @ 0x011ad8d0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ad8d0 @ 0x011ad8d0]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ad8d0 @ 0x011ad8d0]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ae930 @ 0x011ae930]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011ae930 @ 0x011ae930]
select a.*, (b.name) as name  from tmpprn1 a, accmst b where a.code1 = b.acc_code   and a.frm_name = 'ACCLDR' order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no;
-- VB6 Expression: "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b4090 @ 0x011b4090]
select * from addr where acc_code = '${mField_44!code1}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & mField_44!code1 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & "'   and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and vchno = '${vVar_1a0}'   and dbcr = '${vVar_1e0}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & "  and dbcr = '" & vVar_1e0 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and vchno = '${vVar_1a0}'   and acc_code2 = '${vVar_1e0}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_1a0 & "' " & "  and acc_code2 = '" & vVar_1e0 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and tran_type = '${vVar_1a0}'   and line_no = ${IIf(0 = vVar_1e0, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_1a0 & "' " & "  and line_no = " & IIf(0 = vVar_1e0, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and tran_type = '';
-- VB6 Expression: "bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and tran_type = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = 'bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and tran_type = ''   and tran_type = '" & (0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))) & "';
-- VB6 Expression: "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from effline where bt = ''   and vchno = 'bt = ''   and tran_type = ''   and tran_type = '" & (0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")) & "'   and line_no = " & IIf(0 = IIf((0 Or " = "), 0, Trim(0) & "'" & IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '" & IIf(" = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '"), ", ") & Trim(0)), 1, 0);
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")) & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '"), "", "") & Trim(0)), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select naration from ptl where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'${Trim(0)))}'   and id_no = '" & IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & "'   and acc_code = '" & (0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")) & "';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "' " & "  and acc_code = '" & (0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select * from pth where bt = '" & Trim(IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '" & IIf(" = Trim(IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & "'   and tran_type = '" & IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & "select naration from ptl where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'${Trim(0)))}'   and id_no = '" & IIf(" = Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & "bt = '' and tran_type = 'select * from pth where bt = '" & Trim(IIf((0 Or " = Trim(IIf(" = Trim("), ", ") & Trim("select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'${Trim(0)))}'   and vchno = '' and id_no = '")), 0, Trim(0) & "'" & Trim(0))), ", ") & "' ';
-- VB6 Expression: "select * from pth " & "where bt = '" & Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "' " & "  and tran_type = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "select naration from ptl " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and id_no = '" & IIf("" = Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Trim(IIf((0 Or "" = Trim(IIf("" = Trim(""), "", "") & Trim("select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' "))), 0, Trim(0) & "'" & Trim(0))) & "' " & "  and vchno = '" & "' and " & "id_no = '")), 0, Trim(0) & "'" & Trim(0))), "", "") & "' " & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011b63d0 @ 0x011b63d0]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
delete from tmpprn1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & "   and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no;
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & " " & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT from eff a, Ldr1 b where a.acc_Code = b.Acc_Code And (format(VchDate,'yyyymmdd') >= '" & Format(gSeries, "yyyymmdd") & "' and format(VchDate,'yyyymmdd') <  '" & Format(ctl_348.Text, "yyyymmdd") & "  group by a.Acc_Code;
-- VB6 Expression: "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & Format(ctl_348.Text, "yyyymmdd") & " " & " group by a.Acc_Code "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "'   and vchno = '" & Format(ctl_348.Text, "yyyymmdd") & "'   and acc_code2 = 'select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & " ';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and vchno = '" & Format(ctl_348.Text, "yyyymmdd") & "' " & "  and acc_code2 = '" & "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & " " & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "'   and tran_type = '" & Format(ctl_348.Text, "yyyymmdd") & "'   and line_no = " & IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0);
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "' " & "  and tran_type = '" & Format(ctl_348.Text, "yyyymmdd") & "' " & "  and line_no = " & IIf(0 = "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_348.Text, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_344.Text, "yyyymmdd") & " ", 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = 'bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and tran_type = ''   and tran_type = '" & (0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))) & "';
-- VB6 Expression: "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from pth where bt = '" & Len("bt = '' and tran_type = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = '' and id_no = '") & "'   and vchno = '" & IIf(" = Trim("), ", ") & "'   and tran_type = 'bt = '' and tran_type = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = '' and id_no = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = 'bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and tran_type = ''   and tran_type = '';
-- VB6 Expression: "select * from pth " & "where bt = '" & Len("bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & "id_no = '") & "' " & "  and vchno = '" & IIf("" = Trim(""), "", "") & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select * from effline where bt = '" & Len(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = "))) & "'   and vchno = ''" & (0 = " And "acc_code = ''" = ") & "'   and tran_type = 'bt = '' and tran_type = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = '' and id_no = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = 'bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and tran_type = ''   and tran_type = ''   and line_no = " & IIf(0 = "bt = '' and tran_type = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = '' and id_no = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = 'bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and tran_type = ''   and tran_type = ''   and line_no = '", 1, 0);
-- VB6 Expression: "select * from effline " & "where bt = '" & Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = ""))) & "' " & "  and vchno = '" & "'" & (0 = "" And "acc_code = '" & "'" = "") & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & "' " & "  and line_no = " & IIf(0 = "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & "' " & "  and line_no = '", 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select naration from ptl where bt = '" & Len(Mid(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = ")), 2, Len(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = ")))) & IIf(" = Trim(Mid(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = ")), 2, Len(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = "))))), ", ") & Len(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = ")))) & "'   and id_no = '" & IIf(" = Trim(Mid(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = ")), 2, Len(IIf((" Or " = "), ", "'" & (0 = " And "acc_code = ''" = "))))), ", ") & "'   and acc_code = 'bt = '' and tran_type = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = '' and id_no = 'select * from pth where bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and vchno = 'bt = '" & Len(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf(" = Trim(IIf((0 Or " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), ", ")) & "'   and tran_type = ''   and tran_type = '';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & Len(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")))) & IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = ""))))), "", "") & Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")))) & "' " & "  and id_no = '" & IIf("" = Trim(Mid(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = "")), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = "" And "acc_code = '" & "'" = ""))))), "", "") & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "' and " & "id_no = '" & "select * from pth " & "where bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and vchno = '" & "bt = '" & Len(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0)) & IIf("" = Trim(IIf((0 Or "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0))), 0, Trim(0) & "'" & Trim(0))), "", "")) & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree.frm :: Proc_011c9430 @ 0x011c9430]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_01270d10 @ 0x01270d10]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_012731f0 @ 0x012731f0]
select * from control where prog_name = 'SLVCHDOC';
-- VB6 Expression: "select * from control " & "where prog_name = 'SLVCHDOC'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_012731f0 @ 0x012731f0]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_012731f0 @ 0x012731f0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_012731f0 @ 0x012731f0]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_012731f0 @ 0x012731f0]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_01274220 @ 0x01274220]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_01274220 @ 0x01274220]
select a.*, (b.name) as name  from tmpprn1 a, accmst b where a.code1 = b.acc_code   and a.frm_name = 'ACCLDR' order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no;
-- VB6 Expression: "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & "order by a.sr_no,b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & "'   and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and vchno = '${vVar_19c}'   and dbcr = '${vVar_1dc}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & "  and dbcr = '" & vVar_1dc & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and vchno = '${vVar_19c}'   and acc_code2 = '${vVar_1dc}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and vchno = '" & vVar_19c & "' " & "  and acc_code2 = '" & vVar_1dc & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "'   and tran_type = '${vVar_19c}'   and line_no = ${IIf(0 = vVar_1dc, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" = vVar_2c) & "' " & "  and tran_type = '" & vVar_19c & "' " & "  and line_no = " & IIf(0 = vVar_1dc, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select * from effline where bt = ''   and vchno = 'bt = ''   and tran_type = ''   and tran_type = '" & (0 Or " = ") & "'   and line_no = " & IIf(0 = IIf((0 Or " = Trim(0)), 0, Trim(0) & "'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)), 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = "") & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = Trim(0)), 0, Trim(0) & "'" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0)), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select naration from ptl where bt = ''   and id_no = 'bt = ''   and tran_type = ''   and acc_code = '" & (0 Or " = ") & "';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & (0 Or "" = "") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0127aab0 @ 0x0127aab0]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
delete from tmpprn1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid from accmst a, eff b, inf c, ldr1 d where a.acc_code = d.acc_code   and b.acc_code = a.acc_code   and c.uid = b.uid   AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & "   and b.tran_type <> '51' order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no;
-- VB6 Expression: "select d.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no,c.uid " & "from accmst a, eff b, inf c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and b.acc_code = a.acc_code " & "  and c.uid = b.uid " & "  AND (format(b.vchdate,'yyyymmdd') >= '" & Format(ctl_35c.Value, "yyyymmdd") & "'" & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_360.Value, "yyyymmdd") & " " & "  and b.tran_type <> '51' " & "order by d.sr_no,a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT from eff a, Ldr1 b where a.acc_Code = b.Acc_Code And (format(VchDate,'yyyymmdd') >= '" & Format(gSeries, "yyyymmdd") & "' and format(VchDate,'yyyymmdd') <  '" & Format(ctl_35c.Value, "yyyymmdd") & "  group by a.Acc_Code;
-- VB6 Expression: "select a.Acc_Code,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & "from eff a, Ldr1 b where a.acc_Code = b.Acc_Code " & "And (format(VchDate,'yyyymmdd') >= '" & Format(gSeries, "yyyymmdd") & "'" & " and format(VchDate,'yyyymmdd') <  '" & Format(ctl_35c.Value, "yyyymmdd") & " " & " group by a.Acc_Code "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select * from eff where uid =    and acc_code2 = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "';
-- VB6 Expression: "select * from eff " & "where uid = " & " " & "  and acc_code2 = '" & ("*From " = Left(0, 6) And "JV" <> vVar_38) & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select * from effline where uid =    and line_no = " & IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0);
-- VB6 Expression: "select * from effline " & "where uid = " & " " & "  and line_no = " & IIf(0 = ("*From " = Left(0, 6) And "JV" <> vVar_38), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select * from effline where uid = " & Len(IIf((" Or " = "), ", "'${(0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))}   and line_no = " & IIf(0 = "'${(0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value), 1, 0)};
-- VB6 Expression: "select * from effline " & "where uid = " & Len(IIf(("" Or "" = ""), "", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))) & " " & "  and line_no = " & IIf(0 = "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select naration from ptl where bt = '" & Len(Mid(IIf((" Or " = "), ", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)), 2, Len(IIf((" Or " = "), ", "'${(0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))))}'" & Len(IIf((" Or " = "), ", "'${(0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value))))}'   and id_no = ''${(0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)}'   and acc_code = '';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & Len(Mid(IIf(("" Or "" = ""), "", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)), 2, Len(IIf(("" Or "" = ""), "", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "'" & Len(IIf(("" Or "" = ""), "", "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value)))) & "' " & "  and id_no = '" & "'" & (0 = ctl_358.Value And ((0 * 10000) + 0x7a120) = ctl_358.Value) & "' " & "  and acc_code = '" & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/FrmLdrPrnTree_Query.frm :: Proc_0128b950 @ 0x0128b950]
select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a ,ldr1 b where a.acc_code =b.acc_code    and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select b.sr_no,a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a ,ldr1 b " & "where a.acc_code =b.acc_code  " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
Delete from TmpOutstanding;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
SELECT BillHist.ID_NO, BillHist.BT, PayHist.BT AS BT1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, 0 AS bill_amt, PayHist.Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS TOTAL_amt, '' AS grp_flag, PayHist.VchDate AS payhist_vchdate, '2' AS MyOrder FROM TmpSelectionAcc INNER JOIN (BillHist INNER JOIN PayHist ON (BillHist.BT = PayHist.BT2) AND (BillHist.VchNo = PayHist.VchNo) AND (BillHist.Tran_Type = PayHist.Tran_Type)) ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & ";
-- VB6 Expression: "SELECT BillHist.ID_NO, BillHist.BT, PayHist.BT AS BT1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, 0 AS bill_amt, PayHist.Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS TOTAL_amt, '' AS grp_flag, PayHist.VchDate AS payhist_vchdate, '2' AS MyOrder" & " FROM TmpSelectionAcc INNER JOIN (BillHist INNER JOIN PayHist ON (BillHist.BT = PayHist.BT2) AND (BillHist.VchNo = PayHist.VchNo) AND (BillHist.Tran_Type = PayHist.Tran_Type)) ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code" & " where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & " "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
SELECT BillHist.ID_NO, BillHist.BT, '' AS bt1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, BillHist.Tran_amt AS bill_amt, '' AS Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS grp_flag, '' AS payhist_vchdate, '1' AS MyOrder, QueryOutstand_SUM.SumOfAdj_Amt AS Total_Amt FROM (TmpSelectionAcc INNER JOIN BillHist ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code) INNER JOIN QueryOutstand_SUM ON (BillHist.BT = QueryOutstand_SUM.BT) AND (BillHist.ID_NO = QueryOutstand_SUM.ID_NO) where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & ";
-- VB6 Expression: "SELECT BillHist.ID_NO, BillHist.BT, '' AS bt1, BillHist.VchNo AS bill_no, BillHist.VchDate AS bill_date, BillHist.Acc_Code, BillHist.Tran_amt AS bill_amt, '' AS Adj_Amt, '' AS Pnd_Amt, '' AS Comp_nm, '' AS Days, '' AS Agent_Name, BillHist.Tran_Type, '' AS grp_flag, '' AS payhist_vchdate, '1' AS MyOrder, QueryOutstand_SUM.SumOfAdj_Amt AS Total_Amt" & " FROM (TmpSelectionAcc INNER JOIN BillHist ON TmpSelectionAcc.Acc_Code = BillHist.Acc_Code) INNER JOIN QueryOutstand_SUM ON (BillHist.BT = QueryOutstand_SUM.BT) AND (BillHist.ID_NO = QueryOutstand_SUM.ID_NO)" & " where(format(billhist.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & " "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type) Where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and eff.tran_type <> '00')) AND (([EFF].[Tran_amt]-IIf(IsNull([QuerySumCr].[SumOfAdj_Amt]),0,[QuerySumCr].[SumOfAdj_Amt])) > 0) And (format(EFF.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & ";
-- VB6 Expression: " SELECT EFF.ID_NO, EFF.BT, EFF.BT AS BT1, EFF.VchNo AS Bill_No, EFF.VchDate AS Bill_Date, EFF.Acc_Code, 0 AS Bill_Amt, (EFF.Tran_amt-IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt)) AS Adj_amt, 0 AS Pnd_Amt, '' AS Comp_nm, 0 AS Days, '' AS Agent_Name, 'hp' AS Tran_Type, IIf(IsNull([QuerySumCr].SumOfAdj_Amt),0,[QuerySumCr].SumOfAdj_Amt) AS Total_Amt, 0 AS grp_Flag, CDate(Format(Now(),'dd/mm/yyyy')) AS PayHist_VchDate, 4 AS MyOrder" & " FROM (EFF INNER JOIN TmpSelectionAcc ON EFF.Acc_Code = TmpSelectionAcc.Acc_Code) LEFT JOIN QuerySumCr ON (EFF.BT = QuerySumCr.bt2) AND (EFF.VchNo = QuerySumCr.Our_VchNo) AND (EFF.Tran_Type = QuerySumCr.Our_Tran_Type)" & " Where (bt = 'RE' or bt = 'CN' or bt = 'PU' or (bt = 'JV' and dbcr = 'C' and eff.tran_type <> '00'))" & " AND (([EFF].[Tran_amt]-IIf(IsNull([QuerySumCr].[SumOfAdj_Amt]),0,[QuerySumCr].[SumOfAdj_Amt])) > 0)" & " And (format(EFF.vchdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & " "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
SELECT OpPayhist.ID_NO, OpPayhist.BT, '' AS BT1, OpPayhist.VchNo AS Bill_No, OpPayhist.VchDate AS Bill_Date, OpPayhist.Acc_Code, 0 as bill_amt, 0 as adj_amt,  (TOTAL_AMT-ADJ_AMT) AS Pnd_Amt, '' as comp_nm, 0 as days, '' as agent_Name,'hp' as tran_type, 0 as Total_Amt, 0 as Grp_flag, Now as payhist_vchdate, '4' as MyOrder FROM OpPayhist INNER JOIN TmpSelectionAcc ON OpPayhist.Acc_Code = TmpSelectionAcc.Acc_Code Where (([TOTAL_AMT] - [ADJ_AMT]) > 0);
-- VB6 Expression: "SELECT OpPayhist.ID_NO, OpPayhist.BT, '' AS BT1, OpPayhist.VchNo AS Bill_No, OpPayhist.VchDate AS Bill_Date, OpPayhist.Acc_Code, 0 as bill_amt, 0 as adj_amt,  (TOTAL_AMT-ADJ_AMT) AS Pnd_Amt, '' as comp_nm, 0 as days, '' as agent_Name,'hp' as tran_type, 0 as Total_Amt, 0 as Grp_flag, Now as payhist_vchdate, '4' as MyOrder " & "FROM OpPayhist INNER JOIN TmpSelectionAcc ON OpPayhist.Acc_Code = TmpSelectionAcc.Acc_Code" & " Where (([TOTAL_AMT] - [ADJ_AMT]) > 0)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOutUnion];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update tmpoutstanding set yourorder = 1 where yourorder = 0;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryUnAdj];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update TmpOutstanding set yourorder = 4 where yourorder = 0;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update TmpOutstanding set Adj_Amt = Total_Amt where Adj_Amt is null;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update TmpOutstanding set Adj_Amt = 0 where isnull(Adj_amt);

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update TmpOutstanding set Pnd_Amt = Bill_Amt - Adj_Amt;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update TmpOutstanding set BT1 = BT where BT1 is null or BT1 = '';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOpPay];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
update tmpoutstanding set yourorder = 4 where yourorder = 0;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
Select * from TmpSelectionAcc;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
INSERT INTO TmpOutstanding( Acc_Code, YourOrder) values ('${rs_1c!acc_code}',3);
-- VB6 Expression: "INSERT INTO TmpOutstanding( Acc_Code, YourOrder) values ('" & rs_1c!acc_code & "',3)"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
UPDATE TmpOutstanding INNER JOIN AccMst ON TmpOutstanding.Acc_Code = AccMst.Acc_code SET TmpOutstanding.Party_Name = [AccMst]![Name];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
Where (bt = 'PA' or bt = 'DN' or bt = 'SL' or (bt = 'JV' and dbcr = 'D' and eff.tran_type <> '00'));

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
Select * from  tmpoutstanding where Acc_Code = ';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
select * from control where prog_name = 'SLVCHDOC';
-- VB6 Expression: "select * from control " & "where prog_name = 'SLVCHDOC'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
select * from addr;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
Select * from trantype where (bt = 'PU' or bt = 'CN' or bt = 'JV') order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
${vVar_1c}where (bt = 'SL' or bt = 'DN' or bt = 'JV') order by bt,name;
-- VB6 Expression: vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e8e80 @ 0x012e8e80]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012ec430 @ 0x012ec430]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y';
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012ec430 @ 0x012ec430]
${vVar_34}Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y'   and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_34 & "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012ec430 @ 0x012ec430]
Select * from accgrp where (acc_type = '02' or acc_type = '52') where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012edbf0 @ 0x012edbf0]
select a.*,b.name AS ANAME,c.shortname from tmpout a, accmst b, trantype c where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname " & "from tmpout a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "order by b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012edbf0 @ 0x012edbf0]
select a.*,b.name AS ANAME,c.shortname,d.city from tmpout a, accmst b, trantype c, addr d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and a.acc_code = d.acc_code order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname,d.city " & "from tmpout a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code " & "order by d.city,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012f5340 @ 0x012f5340]
select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME from tmpout a, accmst b, trantype c, accgrp d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and b.grp_code = d.grp_code order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name AS ANAME,c.shortname,d.grp_code,d.name As GNAME " & "from tmpout a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & "order by d.name,b.name,a.sr_no,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
delete from tmpprn1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
delete from ldr1;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
vVar_1c4;
-- VB6 Expression: vVar_1c4

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
[Recordset.Find] vVar_100;
-- VB6 Expression: [Recordset.Find] vVar_100

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
select a.*, b.name as [ANAME];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
where a.acc_code = b.acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01327de0 @ 0x01327de0]
order by a.acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132acf0 @ 0x0132acf0]
select * from Control where prog_name = 'LDRPRN';
-- VB6 Expression: "select * from Control " & "where prog_name = 'LDRPRN'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132acf0 @ 0x0132acf0]
select * from ldr1 order by acc_code;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132acf0 @ 0x0132acf0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132acf0 @ 0x0132acf0]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132acf0 @ 0x0132acf0]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132b9f0 @ 0x0132b9f0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132b9f0 @ 0x0132b9f0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132b9f0 @ 0x0132b9f0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132b9f0 @ 0x0132b9f0]
${ctl_318.Text} yyyymmdd select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate from accmst a, eff b, inf c where a.acc_code in (select acc_code from ldr1)   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno ${vVar_190}';
-- VB6 Expression: ctl_318.Text & " " & "yyyymmdd" & " " & "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate " & "from accmst a, eff b, inf c " & "where a.acc_code in (select acc_code from ldr1) " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno" & " " & vVar_190 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0132b9f0 @ 0x0132b9f0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.acc_code in (select acc_code from ldr1)   and a.acc_code not in (select acc_code from eff)   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.acc_code in (select acc_code from ldr1) " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01333710 @ 0x01333710]
select name,format(tran_date,'yyyymmdd') AS TDATE,comp_nm,op_bal,sum(bal_1) AS DBBAL,sum(bal_2) AS CRBAL from tmpprn1 where frm_name = 'ACCLDR' group by name,format(tran_date,'yyyymmdd'),comp_nm,op_bal;
-- VB6 Expression: "select name,format(tran_date,'yyyymmdd') AS TDATE,comp_nm,op_bal,sum(bal_1) AS DBBAL,sum(bal_2) AS CRBAL " & "from tmpprn1 " & "where frm_name = 'ACCLDR' " & "group by name,format(tran_date,'yyyymmdd'),comp_nm,op_bal"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01335ba0 @ 0x01335ba0]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = 'A000000000'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c where a.name = ''   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "'   and b.tran_type <> '51' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & "  and b.tran_type <> '51' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from effline where bt = ''   and vchno = 'bt = ''   and tran_type = ''   and tran_type = '" & (0 Or " = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '" & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '"), ", ") & "bt = '' and tran_type = '' and id_no = '")) & "'   and line_no = " & IIf(0 = IIf((0 Or " = "), 0, Trim(0) & "'" & IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '" & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '"), ", ") & "bt = '' and tran_type = '' and id_no = '" & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '" & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '"), ", ") & "bt = '' and tran_type = '' and id_no = '"), ", ") & Trim(0)), 1, 0);
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and tran_type = '" & (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '")) & "' " & "  and line_no = " & IIf(0 = IIf((0 Or "" = ""), 0, Trim(0) & "'" & IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '"), "", "") & Trim(0)), 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select naration from ptl where bt = ''   and id_no = 'bt = ''   and tran_type = ''   and acc_code = '" & (0 Or " = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '" & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", ")) & IIf(" = Trim(IIf((0 Or " = " = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", "))), 0, Trim(0) & "'" & Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ") & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0) & IIf(" = Trim(Trim(0) & IIf(" = Trim(Trim(0)), ", ") & Trim(0)), ", ")), ", "))), ", ") & "bt = '' and tran_type = '' and id_no = '"), ", ") & "bt = '' and tran_type = '' and id_no = '")) & "';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "bt = '" & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & (0 Or "" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", "")) & IIf("" = Trim(IIf((0 Or "" = "" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", ""))), 0, Trim(0) & "'" & Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "") & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0) & IIf("" = Trim(Trim(0) & IIf("" = Trim(Trim(0)), "", "") & Trim(0)), "", "")), "", ""))), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '"), "", "") & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '")) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.name = 'select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no '   and a.acc_code not in (select acc_code from eff)   and a.sys_flag <> 'Y'   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.name = '" & "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "' " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.sys_flag <> 'Y' " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from tmpprn1 where frm_name = 'ACCLDR' order by name,format(tran_date,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & "order by name,format(tran_date,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select distinct op_bal,comp_nm from tmpprn1 where name = '';
-- VB6 Expression: "select distinct op_bal,comp_nm from tmpprn1 " & "where name = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from tmpprn1 where frm_name = 'ACCLDR' order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & "order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
delete from tmpprn1 where frm_name = 'ACCLDR';

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from trantype order by bt,tran_type;
-- VB6 Expression: "select * from trantype " & "order by bt,tran_type"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no from accmst a, eff b, inf c where a.name = ''   and b.acc_code = a.acc_code   and c.bt = b.bt   and c.vchno = b.vchno   and b.tran_type = c.tran_type   and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "';
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "from accmst a, eff b, inf c " & "where a.name = '" & "' " & "  and b.acc_code = a.acc_code " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & "  and b.tran_type = c.tran_type " & "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
and b.tran_type <> '51' order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no;
-- VB6 Expression: "  and b.tran_type <> '51' " & "order by a.name,format(b.vchdate,'yyyymmdd'),b.vchno,b.bt,c.id_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from effline where bt = ''   and vchno = ''${Trim(0)}'   and tran_type = 'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)}'   and line_no = " & IIf(0 = "bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)}'   and line_no = '", 1, 0);
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & "'" & Trim(0) & "' " & "  and tran_type = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & "  and line_no = " & IIf(0 = "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' " & "  and line_no = '", 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select naration from ptl where bt = ''   and id_no = ''${Trim(0)}'   and acc_code = 'bt = '' and tran_type = '' and id_no = '${Trim(0)}'${Trim(0)}';
-- VB6 Expression: "select naration from ptl " & "where bt = '" & "' " & "  and id_no = '" & "'" & Trim(0) & "' " & "  and acc_code = '" & "bt = '" & "' and " & "tran_type = '" & "' and " & "id_no = '" & Trim(0) & "'" & Trim(0) & "' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select a.acc_code,a.name,a.op_bal,a.op_dbcr  from accmst a  where a.name = 'select a.acc_code,a.name,a.op_bal,a.op_dbcr,        b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type,        c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no '   and a.acc_code not in (select acc_code from eff)   and a.sys_flag <> 'Y'   and a.op_bal > 0;
-- VB6 Expression: "select a.acc_code,a.name,a.op_bal,a.op_dbcr  " & "from accmst a  " & "where a.name = '" & "select a.acc_code,a.name,a.op_bal,a.op_dbcr, " & "       b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no " & "' " & "  and a.acc_code not in (select acc_code from eff) " & "  and a.sys_flag <> 'Y' " & "  and a.op_bal > 0 "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from tmpprn1 where frm_name = 'ACCLDR' order by name,format(tran_date,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & "order by name,format(tran_date,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select distinct op_bal,comp_nm from tmpprn1 where name = '';
-- VB6 Expression: "select distinct op_bal,comp_nm from tmpprn1 " & "where name = '" & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from tmpprn1 where frm_name = 'ACCLDR' order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR' " & "order by name,comp_nm,format(tran_date,'yyyymmdd'),vchno"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0135ba10 @ 0x0135ba10]
update tmpprn1 set sr_no = 0 where frm_name = 'ACCLDR';
-- VB6 Expression: "update tmpprn1 " & "set sr_no = 0 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0135ba10 @ 0x0135ba10]
select * from tmpprn1 where frm_name = 'ACCLDR';
-- VB6 Expression: "select * from tmpprn1 " & "where frm_name = 'ACCLDR'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0135ba10 @ 0x0135ba10]
select a.*, (b.name) as name  from tmpprn1 a, accmst b where a.code1 = b.acc_code   and a.frm_name = 'ACCLDR' order by b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no;
-- VB6 Expression: "select a.*, (b.name) as name  " & "from tmpprn1 a, accmst b " & "where a.code1 = b.acc_code " & "  and a.frm_name = 'ACCLDR' " & "order by b.name,format(a.tran_date,'yyyymmdd'),a.bal_11,format(a.tran_date,'yyyymmdd'),a.sr_no"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_0135ba10 @ 0x0135ba10]
rs_e4;
-- VB6 Expression: rs_e4

-- [Source: Forms/Reports_Registers_Stock_Tax/frmYspInq.frm :: Proc_0076d3a0 @ 0x0076d3a0]
TRANSFORM Sum(PTH.NetAmt) AS [The Value] SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'), Sum(PTH.NetAmt) AS [Total Of NetAmt] From PTH where PTH.bt = 'SL' or PTH.bt = 'PU' GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY') PIVOT PTH.BT;
-- VB6 Expression: "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'), Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH " & "where PTH.bt = 'SL' or PTH.bt = 'PU' " & "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY') " & "PIVOT PTH.BT "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmYspInq.frm :: Proc_0076d3a0 @ 0x0076d3a0]
TRANSFORM Sum(PTH.NetAmt) AS [The Value] SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] From PTH where PTH.bt = 'SL' or PTH.bt = 'PU' GROUP BY '999999',' TOTAL ' PIVOT PTH.BT;
-- VB6 Expression: "TRANSFORM Sum(PTH.NetAmt) AS [The Value] " & "SELECT '999999',' TOTAL ', Sum(PTH.NetAmt) AS [Total Of NetAmt] " & "From PTH " & "where PTH.bt = 'SL' or PTH.bt = 'PU' " & "GROUP BY '999999',' TOTAL ' " & "PIVOT PTH.BT "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmYspInq.frm :: Proc_00770000 @ 0x00770000]
delete from tmpgraph;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmYspInq.frm :: Proc_00770000 @ 0x00770000]
select * from tmpgraph;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_0080e3d0 @ 0x0080e3d0]
select vchdate,vchno,naration,tran_amt,tran_type from eff where acc_code = '${CrystalReport1.Value}'   and format(vchdate,'yyyymmdd') >= '" & Format(ctl_324.Text, "yyyymmdd") & "'   and bt = '" & IIf("RE", "RE", "PA") & "' order by vchdate,vchno;
-- VB6 Expression: "select vchdate,vchno,naration,tran_amt,tran_type " & "from eff " & "where acc_code = '" & CrystalReport1.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_324.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf("RE", "RE", "PA") & "' " & "order by vchdate,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_0080f920 @ 0x0080f920]
select * from trantype where bt = '" & IIf("RE", "RE", "PA") & "'   and tran_type = '';
-- VB6 Expression: "select * from trantype " & "where bt = '" & IIf("RE", "RE", "PA") & "' " & "  and tran_type = '" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_0080f920 @ 0x0080f920]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_008111f0 @ 0x008111f0]
Select * from accmst where acc_type = '02' or acc_type  = '01'    or acc_type = '51' or acc_type = '52' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '02' or acc_type  = '01' " & "   or acc_type = '51' or acc_type = '52' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_008111f0 @ 0x008111f0]
select * from item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_00811530 @ 0x00811530]
select sum(adj_amt) from payhist where our_vchno = ''   and bt = '" & IIf("RE", "RE", "PA") & "'   and our_tran_type = '';
-- VB6 Expression: "select sum(adj_amt) " & "from payhist " & "where our_vchno = '" & "' " & "  and bt = '" & IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPrpInq.frm :: Proc_00811530 @ 0x00811530]
select refno,refdate,vchno,vchdate,bill_amt,adj_amt,tran_type from payhist where our_vchno = '${CStr(Val(mField_44.Fields(0)))}'   and bt = '" & IIf("RE", "RE", "PA") & "'   and our_tran_type = '' order by refno;
-- VB6 Expression: "select refno,refdate,vchno,vchdate,bill_amt,adj_amt,tran_type " & "from payhist " & "where our_vchno = '" & CStr(Val(mField_44.Fields(0))) & "' " & "  and bt = '" & IIf("RE", "RE", "PA") & "' " & "  and our_tran_type = '" & "' " & "order by refno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJvReg.frm :: Proc_008f13f0 @ 0x008f13f0]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJvReg.frm :: Proc_008f2460 @ 0x008f2460]
Select * from trantype where bt = 'JV' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJvReg.frm :: Proc_008f2800 @ 0x008f2800]
select a.*,b.naration as infnar,b.refNo,b.refdate,c.name from eff a,inf b, accmst c where a.bt = 'JV'   and b.bt = 'JV'   and a.tran_type = '${ctl_314.Value}'   and b.tran_type = '${ctl_314.Value}'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_310.Text, "yyyymmdd") & "' and '" & Format(ctl_30c.Text, "yyyymmdd") & "'   and a.acc_code = c.acc_code   and a.vchno = b.vchno order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.naration as infnar,b.refNo,b.refdate,c.name " & "from eff a,inf b, accmst c " & "where a.bt = 'JV' " & "  and b.bt = 'JV' " & "  and a.tran_type = '" & ctl_314.Value & "' " & "  and b.tran_type = '" & ctl_314.Value & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_310.Text, "yyyymmdd") & "' and '" & Format(ctl_30c.Text, "yyyymmdd") & "' " & "  and a.acc_code = c.acc_code " & "  and a.vchno = b.vchno " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJvReg.frm :: Proc_008f2800 @ 0x008f2800]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00916000 @ 0x00916000]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00916000 @ 0x00916000]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00916000 @ 0x00916000]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00916000 @ 0x00916000]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918090 @ 0x00918090]
select * from control;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918090 @ 0x00918090]
[Recordset.Find] "prog_name = 'RECTRNEMB';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNEMB'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918090 @ 0x00918090]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918090 @ 0x00918090]
select * from AccMst where Acc_type = '52' order by name;
-- VB6 Expression: "select * from AccMst " & "where Acc_type = '52' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918090 @ 0x00918090]
select * from Item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918640 @ 0x00918640]
select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname from receiptmst a, item b, accmst c, issuemst d ,receiptdet e where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Text, "yyyymmdd") & "'   and e.issuedocno = d.issuedocno   and a.itemcode = b.itemcode   and d.millcode = c.acc_code   and a.tran_type = '${IIf(16392, 0, mField_68)}'   and d.tran_type = '" & IIf(8, "02", "01") & "'   and a.tran_type = e.tran_type   and a.receiptdocno = e.receiptdocno  order by a.receiptdocno;
-- VB6 Expression: "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & "from receiptmst a, item b, accmst c, issuemst d ,receiptdet e " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(16392, 0, mField_68) & "' " & "  and d.tran_type = '" & IIf(8, "02", "01") & "' " & "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & "order by a.receiptdocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918640 @ 0x00918640]
select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname from receiptmst a, item b, accmst c, issuemst d, receiptdet e where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "'   and e.issuedocno = d.issuedocno   and a.itemcode = b.itemcode   and d.millcode = c.acc_code   and a.tran_type = '${IIf(mField_68, mField_64, mField_68)}'   and d.tran_type = '" & IIf("02", "02", "01") & "'   and a.tran_type = e.tran_type   and a.receiptdocno = e.receiptdocno  order by c.name,a.receiptdocno;
-- VB6 Expression: "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & "order by c.name,a.receiptdocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm :: Proc_00918640 @ 0x00918640]
select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname from receiptmst a, item b, accmst c, issuemst d, receiptdet e where format(a.receiptdocdate,'yyyymmdd') between '" & Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' and '" & Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "'   and e.issuedocno = d.issuedocno   and a.itemcode = b.itemcode   and d.millcode = c.acc_code   and a.tran_type = '${IIf(mField_68, mField_64, mField_68)}'   and d.tran_type = '" & IIf("02", "02", "01") & "'   and a.tran_type = e.tran_type   and a.receiptdocno = e.receiptdocno  order by b.name,a.receiptdocno;
-- VB6 Expression: "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' and '" & Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & "order by b.name,a.receiptdocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurReg.frm :: Proc_00979980 @ 0x00979980]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurReg.frm :: Proc_0097a130 @ 0x0097a130]
select a.*,b.name from inf a, accmst b where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "'   and b.acc_code = a.acc_code  and a.tran_type in (mtrantype)  and a.bt = '" & IIf(0, "SL", "PU") & "' order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name " & "from inf a, accmst b " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and b.acc_code = a.acc_code  and a.tran_type in (mtrantype)" & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurReg.frm :: Proc_0097a130 @ 0x0097a130]
select sum(a.tran_amt)as taxamt,a.taxcode from inf a, accmst b where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "'   and b.acc_code = a.acc_code and a.tran_type in (mtrantype)  and a.bt = '" & IIf(0, "SL", "PU") & "' group by a.taxcode;
-- VB6 Expression: "select sum(a.tran_amt)as taxamt,a.taxcode " & "from inf a, accmst b " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and b.acc_code = a.acc_code and a.tran_type in (mtrantype)" & "  and a.bt = '" & IIf(0, "SL", "PU") & "' " & "group by a.taxcode "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurReg.frm :: Proc_0097a130 @ 0x0097a130]
select * from addr order by acc_code;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a2f980 @ 0x00a2f980]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a2f980 @ 0x00a2f980]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a2f980 @ 0x00a2f980]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a2f980 @ 0x00a2f980]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
select * from Item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
${gDefaultTranType} Register Printing${Me}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: gDefaultTranType & " Register Printing" & Me & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a31490 @ 0x00a31490]
gVar_18935bc;
-- VB6 Expression: gVar_18935bc

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a36450 @ 0x00a36450]
select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and g.acc_code = f.acc_code   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by f.name,c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a36450 @ 0x00a36450]
select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and g.acc_code = f.acc_code   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By f.name,c.name;
-- VB6 Expression: "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By f.name,c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a3ae00 @ 0x00a3ae00]
select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm :: Proc_00a3ae00 @ 0x00a3ae00]
select c.name as nameI,sum(d.netamt) as netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(CrystalReport_320.Value, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By c.name;
-- VB6 Expression: "select c.name as nameI,sum(d.netamt) as netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
Select * from trantype where (bt = 'PU' or bt = 'CN' or bt = 'JV') order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where (bt = 'PU' or bt = 'CN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
${vVar_1c}where (bt = 'SL' or bt = 'DN' or bt = 'JV') order by bt,name;
-- VB6 Expression: vVar_1c & "where (bt = 'SL' or bt = 'DN' or bt = 'JV') " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
Select * from trantype order by bt,name;
-- VB6 Expression: "Select * from trantype " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
Select * from accmst where grp_flag <> 'Y'   and (sys_flag <> 'Y' or acc_code = 'A100000001') order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ad8320 @ 0x00ad8320]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select * from accmst where grp_code = '${ctl_374.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select * from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
${vVar_170}  and a.tran_amt > a.adj_amt order by a.vchdate,a.vchno,bt,a.tran_type;
-- VB6 Expression: vVar_170 & "  and a.tran_amt > a.adj_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
DELETE FROM tmpfifo;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select * from tmpfifo order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpfifo " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
order by a.vchdate,a.vchno,a.bt,a.tran_type;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'PA' or bt = 'JV' or bt = 'DN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
bt2 = '${ctl_358.Value}'   and vchno = 'select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= ''   and tran_type = '${ctl_35c.Text}';
-- VB6 Expression: "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & "' " & "  and tran_type = '" & ctl_35c.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select acc_code,sum(tran_amt) from eff where dbcr = 'D'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and (${gVar_18935ac})   and bt <> 'PU' group by acc_code;
-- VB6 Expression: "select acc_code,sum(tran_amt) " & "from eff " & "where dbcr = 'D' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and (" & gVar_18935ac & ") " & "  and bt <> 'PU' " & "group by acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select acc_code,sum(tran_amt) from eff where dbcr = 'C'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and (${gVar_18935ac})   and bt <> 'SL' group by acc_code;
-- VB6 Expression: "select acc_code,sum(tran_amt) " & "from eff " & "where dbcr = 'C' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and (" & gVar_18935ac & ") " & "  and bt <> 'SL' " & "group by acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select a.acc_code,sum(tran_amt) from eff a, ldr1 b where a.dbcr = 'C'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code  group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
Select acc_code,sum(total_amt) as tamt from oppayhist where format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' group by acc_code;
-- VB6 Expression: "Select acc_code,sum(total_amt) as tamt " & "from oppayhist " & "where format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "group by acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
Select acc_code,sum(total_amt) as tamt from oppayhist where acc_code = '${ctl_358.Text}'   and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' group by acc_code;
-- VB6 Expression: "Select acc_code,sum(total_amt) as tamt " & "from oppayhist where acc_code = '" & ctl_358.Text & "' " & "  and format(vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "group by acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
delete from tmpfifo where acc_code not in (select acc_code from ldr1)    or bill_amt <= adj_amt;
-- VB6 Expression: "delete from tmpfifo " & "where acc_code not in (select acc_code from ldr1) " & "   or bill_amt <= adj_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
${vVar_224}where acc_code not in (select acc_code from ldr1);
-- VB6 Expression: vVar_224 & "where acc_code not in (select acc_code from ldr1)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
update tmpfifo set bill_amt = bill_amt - adj_amt;
-- VB6 Expression: "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select a.* from billhist a, accmst b, ldr1 c;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
where format(a.vchdate,'yyyymmdd') between ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00adabb0 @ 0x00adabb0]
where a.dbcr = 'D';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select * from accmst where grp_code = '${ctl_374.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select * from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
and left(a.vchno,2) <> 'O-'   and a.tran_amt > a.adj_amt order by a.vchdate,a.vchno,bt,a.tran_type;
-- VB6 Expression: "  and left(a.vchno,2) <> 'O-' " & "  and a.tran_amt > a.adj_amt " & "order by a.vchdate,a.vchno,bt,a.tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
DELETE FROM tmpfifo;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select * from tmpfifo order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpfifo " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select b.* from accmst b, ldr1 c where b.acc_code = c.acc_code   and (b.acc_type = '02' or b.acc_type = '52')   and (b.acc_type = '01' or b.acc_type = '51') order by b.acc_code;
-- VB6 Expression: "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type  from eff a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and (b.acc_type = '02' or b.acc_type = '52')   and BT = 'RE'    and left(a.vchno,2) <> 'O-' order by a.vchdate,a.vchno,a.bt,a.tran_type;
-- VB6 Expression: "select a.*,b.op_bal,b.op_dbcr,b.acc_type  " & "from eff a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Text, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and BT = 'RE'  " & "  and left(a.vchno,2) <> 'O-' " & "order by a.vchdate,a.vchno,a.bt,a.tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select a.*,b.op_bal,b.op_dbcr,b.acc_type from eff a, accmst b, ldr1 c where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Value, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and (b.acc_type = '01' or b.acc_type = '51')   and BT = 'PA'    and left(a.vchno,2) <> 'O-' order by a.vchdate,a.vchno,a.bt,a.tran_type;
-- VB6 Expression: "select a.*,b.op_bal,b.op_dbcr,b.acc_type " & "from eff a, accmst b, ldr1 c " & "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_360.Value, "yyyymmdd") & "' and '" & Format(ctl_35c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and BT = 'PA'  " & "  and left(a.vchno,2) <> 'O-' " & "order by a.vchdate,a.vchno,a.bt,a.tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'PA' or bt = 'JV' or bt = 'DN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
bt2 = '${ctl_358.Value}'   and vchno = 'select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= ''   and tran_type = 'select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type';
-- VB6 Expression: "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & "' " & "  and tran_type = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select a.acc_code,sum(tran_amt) from eff a, ldr1 b where a.dbcr = 'D'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code  group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'D' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
select a.acc_code,sum(tran_amt) from eff a, ldr1 b where a.dbcr = 'C'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and a.acc_code = b.acc_code  group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
delete from tmpfifo where acc_code not in (select acc_code from ldr1)    or bill_amt <= adj_amt;
-- VB6 Expression: "delete from tmpfifo " & "where acc_code not in (select acc_code from ldr1) " & "   or bill_amt <= adj_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
${ctl_330}where acc_code not in (select acc_code from ldr1);
-- VB6 Expression: ctl_330 & "where acc_code not in (select acc_code from ldr1)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00ae59b0 @ 0x00ae59b0]
update tmpfifo set bill_amt = bill_amt - adj_amt;
-- VB6 Expression: "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select * from accmst where grp_code = '${ctl_374.Value}';
-- VB6 Expression: "select * from accmst " & "where grp_code = '" & ctl_374.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select * from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
DELETE FROM tmpfifo;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select * from tmpfifo order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpfifo " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select b.* from accmst b, ldr1 c where b.acc_code = c.acc_code   and (b.acc_type = '02' or b.acc_type = '52')   and (b.acc_type = '01' or b.acc_type = '51') order by b.acc_code;
-- VB6 Expression: "select b.* from accmst b, ldr1 c " & "where b.acc_code = c.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "order by b.acc_code"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt from inf a, eff b, ldr1 c, accmst d where b.dbcr = 'C'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and (${mField_ac})   and left(a.vchno,2) <> 'O-'   and b.acc_code = c.acc_code    and b.acc_code = d.acc_code    and (d.acc_type = '02' or d.acc_type = '52') group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code;
-- VB6 Expression: "select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt " & "from inf a, eff b, ldr1 c, accmst d " & "where b.dbcr = 'C' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and (" & mField_ac & ") " & "  and left(a.vchno,2) <> 'O-' " & "  and b.acc_code = c.acc_code  " & "  and b.acc_code = d.acc_code  " & "  and (d.acc_type = '02' or d.acc_type = '52') " & "group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt from inf a, eff b, ldr1 c, accmst d where b.dbcr = 'D'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and (${mField_ac})   and left(a.vchno,2) <> 'O-'   and b.acc_code = c.acc_code    and b.acc_code = d.acc_code    and (d.acc_type = '01' or d.acc_type = '51') group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code;
-- VB6 Expression: "select a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code,sum(b.tran_amt) as tran_amt " & "from inf a, eff b, ldr1 c, accmst d " & "where b.dbcr = 'D' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and (" & mField_ac & ") " & "  and left(a.vchno,2) <> 'O-' " & "  and b.acc_code = c.acc_code  " & "  and b.acc_code = d.acc_code  " & "  and (d.acc_type = '01' or d.acc_type = '51') " & "group by a.vchdate,a.vchno,a.bt,a.tran_type,a.refno,a.refdate,b.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'PA' or bt = 'JV' or bt = 'DN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'PA' or bt = 'JV' or bt = 'DN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type;
-- VB6 Expression: "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
bt2 = '${ctl_358.Value}'   and vchno = 'select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= ''   and tran_type = 'select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT from payhist where (bt = 'RE' or bt = 'JV' or bt = 'CN')   and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and left(vchno,2) <> 'O-' group by bt2,vchno,tran_type';
-- VB6 Expression: "bt2 = '" & ctl_358.Value & "' " & "  and vchno = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & "' " & "  and tran_type = '" & "select bt2,vchno,tran_type,sum(adj_amt) as ADJAMT " & "from payhist " & "where (bt = 'RE' or bt = 'JV' or bt = 'CN') " & "  and format(our_vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and left(vchno,2) <> 'O-' " & "group by bt2,vchno,tran_type" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select a.acc_code,sum(tran_amt) from eff a, ldr1 b where a.dbcr = 'D'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code  group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'D' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
select a.acc_code,sum(tran_amt) from eff a, ldr1 b where a.dbcr = 'C'   and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "'   and a.acc_code = b.acc_code  group by a.acc_code;
-- VB6 Expression: "select a.acc_code,sum(tran_amt) " & "from eff a, ldr1 b " & "where a.dbcr = 'C' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_358.Value, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code  " & "group by a.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
delete from tmpfifo where (acc_code not in (select acc_code from ldr1))    or bill_amt <= adj_amt;
-- VB6 Expression: "delete from tmpfifo " & "where (acc_code not in (select acc_code from ldr1)) " & "   or bill_amt <= adj_amt "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
${ctl_330}where acc_code not in (select acc_code from ldr1);
-- VB6 Expression: ctl_330 & "where acc_code not in (select acc_code from ldr1)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00af1a50 @ 0x00af1a50]
update tmpfifo set bill_amt = bill_amt - adj_amt;
-- VB6 Expression: "update tmpfifo " & "set bill_amt = bill_amt - adj_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
${vVar_18 & vVar_14}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_18 & vVar_14 & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
Select * from accgrp where (acc_type = '02' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accgrp " & "where (acc_type = '02' or acc_type = '52') " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
${vVar_14}where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: vVar_14 & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
select * from  AgentMst Order By Name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afce00 @ 0x00afce00]
where acc_type <= '04';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afeb30 @ 0x00afeb30]
select a.*,b.name,c.shortname,d.city from tmpfifo a, accmst b, trantype c, addr d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and a.acc_code = d.acc_code;
-- VB6 Expression: "select a.*,b.name,c.shortname,d.city " & "from tmpfifo a, accmst b, trantype c, addr d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.acc_code = d.acc_code "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00afeb30 @ 0x00afeb30]
select a.*,b.name,c.shortname from tmpfifo a, accmst b, trantype c where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt  Union select a.*,b.name,'OP' from tmpfifo a, accmst b where a.acc_code = b.acc_code and a.bt = 'OP' order by 13,3Union select a.*,b.name,'OP',d.city from tmpfifo a, accmst b, addr d where a.acc_code = b.acc_code   and a.acc_code = d.acc_code and a.bt = 'OP' order by 14,13,3;
-- VB6 Expression: "select a.*,b.name,c.shortname " & "from tmpfifo a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & " Union " & "select a.*,b.name,'OP' " & "from tmpfifo a, accmst b " & "where a.acc_code = b.acc_code and a.bt = 'OP' " & "order by 13,3" & "Union " & "select a.*,b.name,'OP',d.city " & "from tmpfifo a, accmst b, addr d " & "where a.acc_code = b.acc_code " & "  and a.acc_code = d.acc_code and a.bt = 'OP' " & "order by 14,13,3"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00b06500 @ 0x00b06500]
select a.*,b.name,c.shortname,d.grp_code,d.name As GNAME from tmpfifo a, accmst b, trantype c, accgrp d where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt   and b.grp_code = d.grp_code order by d.name,b.name,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name,c.shortname,d.grp_code,d.name As GNAME " & "from tmpfifo a, accmst b, trantype c, accgrp d " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and b.grp_code = d.grp_code " & "order by d.name,b.name,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmFIFO.frm :: Proc_00b09930 @ 0x00b09930]
select a.*,b.name,c.shortname,f.name As ANAME from tmpfifo a, accmst b, trantype c, pth d, ldr2 e, agentmst f where a.acc_code = b.acc_code   and a.tran_type = c.tran_type   and a.bt = c.bt    and a.bt = d.bt   and a.tran_type = d.tran_type   and a.vchno = d.vchno   and d.agentcode = e.itemcode and d.agentcode = f.agentcode order by f.name,b.name,format(a.vchdate,'yyyymmdd');
-- VB6 Expression: "select a.*,b.name,c.shortname,f.name As ANAME " & "from tmpfifo a, accmst b, trantype c, pth d, ldr2 e, agentmst f " & "where a.acc_code = b.acc_code " & "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & " " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and a.vchno = d.vchno " & "  and d.agentcode = e.itemcode and d.agentcode = f.agentcode " & "order by f.name,b.name,format(a.vchdate,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPndSaudaReg.frm :: Proc_00b102c0 @ 0x00b102c0]
select * from agentmst order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPndSaudaReg.frm :: Proc_00b102c0 @ 0x00b102c0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b12300 @ 0x00b12300]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b12300 @ 0x00b12300]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b12300 @ 0x00b12300]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b12300 @ 0x00b12300]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b142a0 @ 0x00b142a0]
select * from AccMst where (Acc_type = '52'    or acc_type = '02')   and grp_flag = 'N' order by name;
-- VB6 Expression: "select * from AccMst " & "where (Acc_type = '52' " & "   or acc_type = '02') " & "  and grp_flag = 'N' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b142a0 @ 0x00b142a0]
${10}where Acc_type = '52'   and grp_flag = 'N' order by name;
-- VB6 Expression: 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b142a0 @ 0x00b142a0]
select * from Item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno   and a.bt = d.bt   and a.tran_type = d.tran_type   and a.tran_type = '" & IIf(8, "02", "01") & "' order by a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by a.issuedocno,d.srno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.tran_type = '" & IIf(8, "02", "01") & "' order by a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by a.issuedocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno   and a.bt = d.bt   and a.tran_type = d.tran_type   and a.tran_type = '" & IIf(8, "02", "01") & "' order by c.name,a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by c.name,a.issuedocno,d.srno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.tran_type = '" & IIf("02", "02", "01") & "' order by c.name,a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & IIf("02", "02", "01") & "' " & "order by c.name,a.issuedocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno   and a.bt = d.bt   and a.tran_type = d.tran_type   and a.tran_type = '" & IIf(8, "02", "01") & "' order by b.name,a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by b.name,a.issuedocno,d.srno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm :: Proc_00b14560 @ 0x00b14560]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.tran_type = '" & IIf("02", "02", "01") & "' order by b.name,a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & IIf("02", "02", "01") & "' " & "order by b.name,a.issuedocno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b581b0 @ 0x00b581b0]
[Recordset.Filter] "Cat_Desc ='';
-- VB6 Expression: [Recordset.Filter] "Cat_Desc ='" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b581b0 @ 0x00b581b0]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
${vVar_20 & vVar_1c}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_20 & vVar_1c & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
select * from agentmst order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
Select * from accmst where grp_flag <> 'Y'   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
Select * from trantype where (bt = '${gVar_18935bc}' or bt = ' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where (bt = '" & gVar_18935bc & "' or bt = '" & " " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
select * from addons order by disp_sr,name;
-- VB6 Expression: "select * from addons " & "order by disp_sr,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b59dd0 @ 0x00b59dd0]
Select * From CatMast order by Cat_Desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b627e0 @ 0x00b627e0]
select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt,        f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname from agentmst a, inf b, ptl c, item d, trantype e, accmst f where a.agentcode = b.agentcode   and b.bt = c.bt   and b.id_no = c.id_no   and b.tran_type = c.tran_type   and b.bt = e.bt   and b.tran_type = e.tran_type   and b.acc_code = f.acc_code   and c.itemcode = d.itemcode   and ${mField_74}   and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & "   and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & "   and a.agentcode in (${gVar_18935b4});
-- VB6 Expression: "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname " & "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b627e0 @ 0x00b627e0]
${mSql}  and D.CatNo in (${mField_78})order by a.name,b.vchdate,b.bt,b.id_no,b.vchno;
-- VB6 Expression: mSql & "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b662b0 @ 0x00b662b0]
select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt,        f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type from agentmst a, inf b, ptl c, item d, trantype e, accmst f where a.agentcode = b.agentcode   and b.bt = c.bt   and b.id_no = c.id_no   and b.tran_type = c.tran_type   and b.bt = e.bt   and b.tran_type = e.tran_type   and b.acc_code = f.acc_code   and c.itemcode = d.itemcode   and ${mField_74}   and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & "   and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & "   and a.agentcode in (${gVar_18935b4})   and D.CatNo in (${mField_78})order by a.name,b.vchdate,b.bt,b.id_no,b.vchno;
-- VB6 Expression: "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & "       f.name,d.name as nameI,c.tran_qty,c.unit_rate, (c.unit_rate - c.pur_rate) as unit_rateprofit,c.value as Pvalue,e.shortname,b.tran_type " & "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b662b0 @ 0x00b662b0]
select * from QueryAddonPthlPTH where bt = '${ctl_348.Text}'   and tran_type = '" & ((0 And ctl_348.Text = ctl_348.Text) And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "'   and vchno = '${CrystalReport_344.Text}';
-- VB6 Expression: "select * from QueryAddonPthlPTH " & "where bt = '" & ctl_348.Text & "' " & "  and tran_type = '" & ((0 And ctl_348.Text = ctl_348.Text) And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & "  and vchno = '" & CrystalReport_344.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6bb00 @ 0x00b6bb00]
select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt,        f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos from agentmst a, inf b, ptl c, item d, trantype e, accmst f where a.agentcode = b.agentcode   and b.bt = c.bt   and b.id_no = c.id_no   and b.tran_type = c.tran_type   and b.bt = e.bt   and b.tran_type = e.tran_type   and b.acc_code = f.acc_code   and c.itemcode = d.itemcode   and ${mField_74}   and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & "   and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & "   and a.agentcode in (${gVar_18935b4})   and D.CatNo in (${mField_78})order by a.name,b.vchdate,b.bt,b.id_no,b.vchno;
-- VB6 Expression: "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6bb00 @ 0x00b6bb00]
delete from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6bb00 @ 0x00b6bb00]
select * from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6bb00 @ 0x00b6bb00]
select * from QueryAddonPthlPTH where bt = ''   and tran_type = '" & ((0 And " = ") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "'   and vchno = '${CrystalReport_344.Text}';
-- VB6 Expression: "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & "  and tran_type = '" & ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & "  and vchno = '" & CrystalReport_344.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6fc70 @ 0x00b6fc70]
select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt,        f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos from agentmst a, inf b, ptl c, item d, trantype e, accmst f where a.agentcode = b.agentcode   and b.bt = c.bt   and b.id_no = c.id_no   and b.tran_type = c.tran_type   and b.bt = e.bt   and b.tran_type = e.tran_type   and b.acc_code = f.acc_code   and c.itemcode = d.itemcode   and ${mField_74}   and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & "   and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & "   and a.agentcode in (${gVar_18935b4})   and D.CatNo in (${mField_78})order by a.name,b.vchdate,b.bt,b.id_no,b.vchno;
-- VB6 Expression: "select b.bt,b.id_no,a.name as nameA,a.agentcode,b.vchno,b.vchdate,b.refno,b.naration,b.taxcode,b.tran_amt, " & "       f.name,d.name as nameI,c.tran_qty,c.unit_rate,c.value as Pvalue,e.shortname,b.tran_type,b.acc_code,c.itemcode,c.rate_per,c.tran_nos " & "from agentmst a, inf b, ptl c, item d, trantype e, accmst f " & "where a.agentcode = b.agentcode " & "  and b.bt = c.bt " & "  and b.id_no = c.id_no " & "  and b.tran_type = c.tran_type " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and b.acc_code = f.acc_code " & "  and c.itemcode = d.itemcode " & "  and " & mField_74 & " " & "  and b.VchDate >= cdate('" & Format(ctl_348.Text, "dd-MMM-yyyy") & " " & "  and b.VchDate <= cdate('" & Format(CrystalReport_344.Text, "dd-MMM-yyyy") & " " & "  and a.agentcode in (" & gVar_18935b4 & ") " & "  and D.CatNo in (" & mField_78 & ")" & "order by a.name,b.vchdate,b.bt,b.id_no,b.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6fc70 @ 0x00b6fc70]
delete from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6fc70 @ 0x00b6fc70]
select * from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAgent.frm :: Proc_00b6fc70 @ 0x00b6fc70]
select * from QueryAddonPthlPTH where bt = ''   and tran_type = '" & ((0 And " = ") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "'   and vchno = '${CrystalReport_344.Text}';
-- VB6 Expression: "select * from QueryAddonPthlPTH " & "where bt = '" & "' " & "  and tran_type = '" & ((0 And "" = "") And Format(ctl_348.Text, "dd-MMM-yyyy") = gVar_18935bc) & "' " & "  and vchno = '" & CrystalReport_344.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSaudaReg.frm :: Proc_00b75f10 @ 0x00b75f10]
select * from agentmst order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSaudaReg.frm :: Proc_00b75f10 @ 0x00b75f10]
Select * from accmst where acc_code not in (select parent_code from accbom)   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSaudaReg.frm :: Proc_00b75f10 @ 0x00b75f10]
${vVar_20 & vVar_1c}  and (acc_type = '02')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: vVar_20 & vVar_1c & "  and (acc_type = '02') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRepDesignWiseColoePend.frm :: Proc_00bb0c70 @ 0x00bb0c70]
Select * from DesignMst Order by DesignDocNo;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRepMillWiseStock.frm :: Proc_00bb1ef0 @ 0x00bb1ef0]
Select * from AccMst Order by Acc_Code;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
Delete * from YarnRecVsSal;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
select * from YarnRecVsSal;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
select * from RecDet where format(recdocdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' order by RecDocNo,SrNo;
-- VB6 Expression: "select * from RecDet " & "where format(recdocdate,'yyyymmdd') between '" & Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "order by RecDocNo,SrNo"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
Select * from SalDet where RecDocNo =  and Rec_SrNo = ${rs_20!recdocno} order by SalDocNo, SrNo;
-- VB6 Expression: "Select * from SalDet where RecDocNo =" & "  and Rec_SrNo = " & rs_20!recdocno & " order by SalDocNo, SrNo"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
Select * from Salmst where saldocNo = ${rs_20!saldocno};
-- VB6 Expression: "Select * from Salmst where saldocNo = " & rs_20!saldocno

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm :: Proc_00bc07d0 @ 0x00bc07d0]
Select * from accmst where acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: "Select * from accmst where acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc2790 @ 0x00bc2790]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.SuppCode = '${ctl_4a4.Value}' And Sauda.Fin ='N';
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & "' And Sauda.Fin ='N'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc2790 @ 0x00bc2790]
SELECT  ItemCode,Name,TotRecPcs,TotRecMts,TotSalePcs,TotSaleMts,(TotRecPcs)-(TotSalePcs) as BalancePcs,(TotRecMts)-(TotSaleMts) as BalanceMts FROM Item;
-- VB6 Expression: "SELECT  ItemCode,Name,TotRecPcs,TotRecMts,TotSalePcs,TotSaleMts,(TotRecPcs)-(TotSalePcs) as BalancePcs,(TotRecMts)-(TotSaleMts) as BalanceMts " & "FROM Item"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc3bc0 @ 0x00bc3bc0]
[Recordset.Find] "name = '${ctl_4ec.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_4ec.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc3fb0 @ 0x00bc3fb0]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.SuppCode = '${ctl_4a4.Value}' And Sauda.Fin ='N' And Sauda.AgentCode = ${CrystalReport_4a0.Value};
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & ctl_4a4.Value & "' And Sauda.Fin ='N' And Sauda.AgentCode = " & CrystalReport_4a0.Value

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc48c0 @ 0x00bc48c0]
Please Select A/c Name From Selection List;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc5180 @ 0x00bc5180]
select a.*,b.name from mr a, item b where a.itemcode = ${ctl_4e0.Value}   and a.rowitem = b.itemcode;
-- VB6 Expression: "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & ctl_4e0.Value & " " & "  and a.rowitem = b.itemcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc9070 @ 0x00bc9070]
[Recordset.Find] "name = '${ctl_4f4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_4f4.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc9070 @ 0x00bc9070]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}'   and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bc9070 @ 0x00bc9070]
Me & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: Me & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bca240 @ 0x00bca240]
[Recordset.Find] "tran_type = '${ctl_4f0!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_4f0!tran_type & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bca240 @ 0x00bca240]
[Recordset.Find] "vchno = '${ctl_4f0.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_4f0.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from control;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and id_no < '9000000000'   and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) order by vchdate,bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no < '9000000000' " & "  and bt+tran_type+vchno not in (select bt+tran_type+receiptdocno from receiptmst) " & "order by vchdate,bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and id_no < '9000000000' order by vchdate,bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and id_no < '9000000000' " & "order by vchdate,bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from infrem where bt = '" & IIf(0, "PU", "SL") & "' order by bt,tran_type,vchno,remcode;
-- VB6 Expression: "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,tran_type,vchno,remcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from eff where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accmst where (acc_type = '03' or acc_type = '04')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '03' or acc_type = '04') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accmst where acc_type In ('" & IIf(0, "02','52", "01','51") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accmst where acc_code not in (select parent_code from accbom)   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from accmst where final_grp = '" & IIf(0, "A000000004", "A000000003") & "'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where final_grp = '" & IIf(0, "A000000004", "A000000003") & "' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from agentmst order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from unitmst order by Unit;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from taxcode order by taxcode;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from AddOns order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from AddOns1 order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from PTH where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from PTHL where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTHL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from PTHL1 where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTHL1 " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from PTL where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
Select * from PTLR where bt = '" & IIf(0, "PU", "SL") & "' order by vchno;
-- VB6 Expression: "Select * from PTLR " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
select * from trantype where tran_type = '98'   and bt = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select * from trantype " & "where tran_type = '98' " & "  and bt = '" & IIf(0, "PU", "SL") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode WHERE Sauda.Fin ='N';
-- VB6 Expression: "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.Fin ='N'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
SELECT * FROM DesignMst;
-- VB6 Expression: "SELECT * " & "FROM DesignMst"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
SELECT * from Sauda;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
SELECT * from PurTakaDet;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bd1230 @ 0x00bd1230]
SELECT * from DesignTaka;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00be4aa0 @ 0x00be4aa0]
[Recordset.Find] "id_no = '${cbo_SaleMeter.Text}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & cbo_SaleMeter.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00be9bd0 @ 0x00be9bd0]
Select * from DesignTaka where DesignDocNo = ${CStr(Val(cbo_498.Value))} Order by DesignDocNo,SrNo;
-- VB6 Expression: "Select * from DesignTaka where DesignDocNo = " & CStr(Val(cbo_498.Value)) & " Order by DesignDocNo,SrNo"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf1ba0 @ 0x00bf1ba0]
select * from trantypeser where bt = '${cbo_no_1}'   and tran_type = '${cbo_no_1!tran_type}'   and ser_val = '" & Format(ctl_494.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_494.Text, "yyyymm") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf1ba0 @ 0x00bf1ba0]
select * from trantypeser where bt = '${mField_44!no_1}'   and tran_type = '${mField_44!tran_type}'   and ser_val = '" & Format(ctl_494.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & Format(ctl_494.Text, "yymmdd") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf3950 @ 0x00bf3950]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf4850 @ 0x00bf4850]
[Recordset.Find] "Prog_name = 'PTLSrNo';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PTLSrNo'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf5b20 @ 0x00bf5b20]
select * from billhist where bt = '${ctl_4b0.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf6db0 @ 0x00bf6db0]
select * from billhist where bt = '${ctl_4b0.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}'   and adj_amt > 0;
-- VB6 Expression: "select * from billhist " & "where bt = '" & ctl_4b0.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and adj_amt > 0 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf6db0 @ 0x00bf6db0]
select * from payhist where bt2 = '${ctl_4b0.Value}'   and vchno = '${cbo_no_1.Text}'   and tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: "select * from payhist " & "where bt2 = '" & ctl_4b0.Value & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf6db0 @ 0x00bf6db0]
;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf6db0 @ 0x00bf6db0]
select * from trantypeser;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
${[Recordset.Find] 15 & ctl_4a4.Value}';
-- VB6 Expression: [Recordset.Find] 15 & ctl_4a4.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_44.Text}'   and tran_type = '98' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '98' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_44.Text}'   and tran_type = '${mRsTemp!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_44.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
[Recordset.Find] "Prog_name = 'SL';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'SL'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
[Recordset.Find] "Prog_name = 'PTLSrNo';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PTLSrNo'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
Select * from sauda where SaudaDocNo = ${cbo_49c.Value};
-- VB6 Expression: "Select * from sauda where SaudaDocNo = " & cbo_49c.Value

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
[Recordset.Find] "tran_type = '${mRsTemp!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRsTemp!tran_type & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bf90c0 @ 0x00bf90c0]
[Recordset.Find] "vchno = '${vVar_44.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & vVar_44.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bfc6d0 @ 0x00bfc6d0]
Select * from ExcPla where bt = ''   and vchno = '" & IIf("+" = 0, "Cash", "Credit") & "'   and tran_type = '98'   and tran_type2 = '${vVar_e4}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & "' " & "  and vchno = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & vVar_e4 & "' " & "order by bt,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bfc6d0 @ 0x00bfc6d0]
select a.*,b.name from pthl a, addons b where a.bt = ''   and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name from pthl a, addons b " & "where a.bt = '" & "' " & "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bfc6d0 @ 0x00bfc6d0]
select a.*,b.name from pthl1 a, addons1 b where a.bt = ''   and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "'   and a.addons = b.addons;
-- VB6 Expression: "select a.*,b.name " & "from pthl1 a, addons1 b " & "where a.bt = '" & "' " & "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.addons = b.addons "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bfc6d0 @ 0x00bfc6d0]
select a.*,b.name from ptl a, item b where a.bt = ''   and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "'   and a.itemcode = b.itemcode;
-- VB6 Expression: "select a.*,b.name from ptl a, item b " & "where a.bt = '" & "' " & "  and a.id_no = '" & IIf("+" = 0, "Cash", "Credit") & "' " & "  and a.itemcode = b.itemcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00bfc6d0 @ 0x00bfc6d0]
select a.*,b.name from ptlr a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${mField_6c!VchNo}'   and tran_type = '${mField_6c!tran_type}'   and a.itemcode = b.itemcode order by line_no;
-- VB6 Expression: "select a.*,b.name from ptlr a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & mField_6c!VchNo & "' " & "  and tran_type = '" & mField_6c!tran_type & "' " & "  and a.itemcode = b.itemcode " & "order by line_no"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
[Recordset.Find] "name = '${ctl_4a4.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_4a4.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
${[Recordset.Find] 15 & ctl_4b0.Value}';
-- VB6 Expression: [Recordset.Find] 15 & ctl_4b0.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
${2 & ctl_4b0.Value}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${vVar_90.Text}';
-- VB6 Expression: 2 & ctl_4b0.Value & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & vVar_90.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
Select * from Item Where Item.ItemCode = ${CStr(Val(txt_4d8.Value))};
-- VB6 Expression: "Select * from Item Where Item.ItemCode = " & CStr(Val(txt_4d8.Value))

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
[Recordset.Find] "itemcode = ${txt_4d8.Value};
-- VB6 Expression: [Recordset.Find] "itemcode = " & txt_4d8.Value

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
[Recordset.Find] "itemcode = ${ctl_4bc.Value};
-- VB6 Expression: [Recordset.Find] "itemcode = " & ctl_4bc.Value

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${vVar_84.Text}'   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & vVar_84.Text & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
Select * from ExcPla where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = '${cbo_no_1.Text}'   and tran_type = '98'   and tran_type2 = '${mRsTemp!tran_type}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mRsTemp!tran_type & "' " & "order by bt,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
[Recordset.Find] "tran_type = '${mField_6c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_6c!tran_type & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c05660 @ 0x00c05660]
select * from billhist;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
select * from eff where bt = '${vVar_50}'   and id_no = '${vVar_a0}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '" & vVar_a0 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
delete * from billhist where bt = '${vVar_50}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff where bt = '${vVar_50}'   and id_no = '") & "'   and vchno = '${vVar_e0}';
-- VB6 Expression: "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
select * from ItemTrn where bt = '" & IIf(0, "PU", "SL") & "'   and doc_no = 'delete * from billhist where bt = '${vVar_50}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff where bt = '${vVar_50}'   and id_no = '") & "' '   and tran_type = 'delete * from billhist where bt = '${vVar_50}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff where bt = '${vVar_50}'   and id_no = '") & "'   and vchno = '${vVar_e0}'' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and doc_no = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
select * from ptlr where bt = '" & IIf(0, "PU", "SL") & "'   and vchno = 'delete * from billhist where bt = '${vVar_50}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff where bt = '${vVar_50}'   and id_no = '") & "' '   and tran_type = 'delete * from billhist where bt = '${vVar_50}'   and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff where bt = '${vVar_50}'   and id_no = '") & "'   and vchno = '${vVar_e0}'' order by line_no;
-- VB6 Expression: "select * from ptlr " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and vchno = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "' " & "  and tran_type = '" & "delete * from billhist " & "where bt = '" & vVar_50 & "' " & "  and tran_type = '" & ((0 + ("acc_code = '" & vVar_50 - vVar_50)) - "select * from eff " & "where bt = '" & vVar_50 & "' " & "  and id_no = '") & "' " & "  and vchno = '" & vVar_e0 & "'" & "' " & "order by line_no"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
select * from inf where bt = 'PU'   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from inf " & "where bt = '" & "PU" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
Select * from ExcPla;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c1fa70 @ 0x00c1fa70]
order by bt,vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c29e40 @ 0x00c29e40]
[Recordset.Find] "name = '${ctl_4a8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_4a8.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
delete from billprnH;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
select * from billprn order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprn " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
select * from billprnH order by bt,tran_type,vchno;
-- VB6 Expression: "select * from billprnH " & "order by bt,tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = ''   and vchno between 'select * from billprnH order by bt,tran_type,vchno' and 'name = '${ctl_4b0.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & "' " & "  and vchno between '" & "select * from billprnH " & "order by bt,tran_type,vchno" & "' and '" & "name = '" & ctl_4b0.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = ''   and vchno between '${8}' and ''   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & 8 & "' and '" & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
Select a.*,b.name from pthl a, addons b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = ''   and vchno between '' and ''   and a.addons = b.addons order by bt,vchno;
-- VB6 Expression: "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & "' " & "  and vchno between '" & "' and '" & "' " & "  and a.addons = b.addons " & "order by bt,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2a1d0 @ 0x00c2a1d0]
select * from infrem where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = ''   and vchno = '' order by remCode;
-- VB6 Expression: "select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "' " & "order by remCode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2fc80 @ 0x00c2fc80]
select * from remmst where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmst " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmPurTWSSumItem.frm :: Proc_00c2fc80 @ 0x00c2fc80]
select * from remmstP where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${mRsTemp!tran_type}' order by remcode;
-- VB6 Expression: "select * from remmstP " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "order by remcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
select sum(QtyMtrOpStock) as sumOfOpSt  FROM item,CatMast WHERE item.CatNo=CatMast.CatNo and catmast.cat_type = 1;
-- VB6 Expression: "select sum(QtyMtrOpStock) as sumOfOpSt " & " FROM item,CatMast" & " WHERE item.CatNo=CatMast.CatNo" & " and catmast.cat_type = 1"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
SELECT sum(TRAN_QTY) AS sumOfOpSt From itemTRN  WHERE (BT<>'PU' AND BT<>'RE' AND BT<>'RI' AND BT<>'CP' AND BT<>'JR' AND BT<>'PR') and doc_date>#" & Format(gSeries, "MM/dd/yyyy") & "#,' and doc_date<#" & Format(ctl_310.Value, "MM/dd/yyyy") & "#,';
-- VB6 Expression: "SELECT sum(TRAN_QTY) AS sumOfOpSt" & " From itemTRN " & " WHERE (BT<>'PU' AND BT<>'RE' AND BT<>'RI' AND BT<>'CP' AND BT<>'JR' AND BT<>'PR')" & " and doc_date>#" & Format(gSeries, "MM/dd/yyyy") & "#,'" & " and doc_date<#" & Format(ctl_310.Value, "MM/dd/yyyy") & "#,'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
select doc_date,sum(tran_qty) as SumOfProdQty from itemtrn  where (BT='JR' OR BT='PR')  AND (doc_Date=#" & Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "# Group By doc_date;
-- VB6 Expression: "select doc_date,sum(tran_qty) as SumOfProdQty from itemtrn " & " where (BT='JR' OR BT='PR') " & " AND (doc_Date=#" & Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "#" & " Group By doc_date"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
select * from INF  where BT='SL'  AND (vchDate=#" & Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "#;
-- VB6 Expression: "select * from INF " & " where BT='SL' " & " AND (vchDate=#" & Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "#"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
SELECT PTL.Net_Value,PTL.Tran_Qty  FROM PTL   WHERE PTL.BT='SL' AND PTL.ID_NO='${rs_24!id_no}';
-- VB6 Expression: "SELECT PTL.Net_Value,PTL.Tran_Qty " & " FROM PTL  " & " WHERE PTL.BT='SL' AND PTL.ID_NO='" & rs_24!id_no & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
SELECT PTHL.Amount as bedamt FROM PTHL   WHERE PTHL.AddOns=1 AND PTHL.BT='SL' and  PTHL.ID_NO='${rs_24!id_no}';
-- VB6 Expression: "SELECT PTHL.Amount as bedamt" & " FROM PTHL  " & " WHERE PTHL.AddOns=1 AND PTHL.BT='SL' and  PTHL.ID_NO='" & rs_24!id_no & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm :: Proc_00ca93f0 @ 0x00ca93f0]
SELECT PTHL.Amount as sedamt FROM PTHL   WHERE PTHL.AddOns=3 AND PTHL.BT='SL' and  PTHL.ID_NO='${rs_24!id_no}';
-- VB6 Expression: "SELECT PTHL.Amount as sedamt" & " FROM PTHL  " & " WHERE PTHL.AddOns=3 AND PTHL.BT='SL' and  PTHL.ID_NO='" & rs_24!id_no & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: ProcSetLabel @ 0x00dfec10]
select * from company;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
delete * from tempfinal;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
select a.party_cd,a.item_cd,b.name as PartyName,c.name as ItemName, sum(a.qty) as QTY from jobissue a ,accMst b,item c where a.party_cd=b.acc_code   and a.item_cd=c.itemcode   and format(billdt,'yyyymmdd') < '" & Format(ctl_324.Value, "yyyymmdd") & "' group by a.party_cd,a.item_cd,b.name,c.name;
-- VB6 Expression: "select a.party_cd,a.item_cd,b.name as PartyName,c.name as ItemName, sum(a.qty) as QTY " & "from jobissue a ,accMst b,item c " & "where a.party_cd=b.acc_code " & "  and a.item_cd=c.itemcode " & "  and format(billdt,'yyyymmdd') < '" & Format(ctl_324.Value, "yyyymmdd") & "' " & "group by a.party_cd,a.item_cd,b.name,c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
mRsCheck;
-- VB6 Expression: mRsCheck

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
select sum(a.ret_qty_kg) as QTYREC, sum(wastage) as QTYWAST from jobreceipt a, jobissue b where a.billno = b.billno   and b.party_cd = '${vVar_dc}'   and format(receiptdt,'yyyymmdd') < '" & Format(ctl_324.Value, "yyyymmdd") & "';
-- VB6 Expression: "select sum(a.ret_qty_kg) as QTYREC, sum(wastage) as QTYWAST " & "from jobreceipt a, jobissue b " & "where a.billno = b.billno " & "  and b.party_cd = '" & vVar_dc & "' " & "  and format(receiptdt,'yyyymmdd') < '" & Format(ctl_324.Value, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,RECEIPTQTYWGT,WASTAGE,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,        'OP. STOCK','       '${vVar_e4}',${Val(0)}'${Val(0)},-1 );
-- VB6 Expression: "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,RECEIPTQTYWGT,WASTAGE,sr_no) " & "VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#, " & "       'OP. STOCK'," & "'" & "       '" & vVar_e4 & "'," & Val(0) & "'" & Val(0) & ",-1 )"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
select a.*,b.name as PartyName,c.name as ItemName from jobissue a ,accMst b,item c where a.party_cd=b.acc_code  and a.item_cd=c.itemcode  and format(billdt,'yyyymmdd') = '" & Format(ctl_324.Value, "yyyymmdd") & "';
-- VB6 Expression: "select a.*,b.name as PartyName,c.name as ItemName from jobissue a ,accMst b,item c" & " where a.party_cd=b.acc_code " & " and a.item_cd=c.itemcode " & " and format(billdt,'yyyymmdd') = '" & Format(ctl_324.Value, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'${ctl_32c}',${vVar_e4},#${vVar_ec}',${Val(Trim(vVar_f4))},#" & Format(vVar_fc, "mm/dd/yyyy") & "#,'');
-- VB6 Expression: "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & ctl_32c & "'," & vVar_e4 & ",#" & vVar_ec & "'," & Val(Trim(vVar_f4)) & ",#" & Format(vVar_fc, "mm/dd/yyyy") & "#,'" & "'" & ")"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,DIFF,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'',${vVar_e4},#${vVar_ec}',${Val(Trim(0))},#" & Format(0, "mm/dd/yyyy") & "#, ');
-- VB6 Expression: "insert into tempfinal (ISSUEDATE,ITEMNAME,ISSUEQTYWGT,PARTYNAME,CHLNNO,CHLNDATE,DIFF,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & "'," & vVar_e4 & ",#" & vVar_ec & "'," & Val(Trim(0)) & ",#" & Format(0, "mm/dd/yyyy") & "#, " & "'" & ")"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
SELECT JOBReceipt.*, AccMst.Name as partyname,  Item.Name as itemname FROM ((JOBReceipt INNER JOIN JOBIssue ON JOBReceipt.BILLNO = JOBIssue.BILLNO) INNER JOIN AccMst ON JOBIssue.PARTY_CD = AccMst.Acc_code) INNER JOIN Item ON JOBReceipt.RET_ItemCode = Item.ItemCode Where (JOBReceipt.ReceiptDT = #" & Format(ctl_324.Value, "mm/dd/yyyy") & "#;
-- VB6 Expression: "SELECT JOBReceipt.*, AccMst.Name as partyname,  Item.Name as itemname " & "FROM ((JOBReceipt INNER JOIN JOBIssue ON JOBReceipt.BILLNO = JOBIssue.BILLNO) INNER JOIN AccMst ON JOBIssue.PARTY_CD = AccMst.Acc_code) INNER JOIN Item ON JOBReceipt.RET_ItemCode = Item.ItemCode " & "Where (JOBReceipt.ReceiptDT = #" & Format(ctl_324.Value, "mm/dd/yyyy") & "#"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
insert into TEMPFINAL(ISSUEDATE,PARTYNAME,PRODUCEITEM,RECEIPTNO,RECEIPTDATE,RECEIPTQTYWGT,RECEIPTQTYMTR,DIFF,WASTAGE,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'','${vVar_e4}',${Val(Trim(0))},#" & Format(0, "mm/dd/yyyy") & "#, '${vVar_104}'${(0 - 0)}'${vVar_10c}');
-- VB6 Expression: "insert into TEMPFINAL(ISSUEDATE,PARTYNAME,PRODUCEITEM,RECEIPTNO,RECEIPTDATE,RECEIPTQTYWGT,RECEIPTQTYMTR,DIFF,WASTAGE,sr_no) VALUES(#" & Format(ctl_324.Value, "mm/dd/yyyy") & "#,'" & "','" & vVar_e4 & "'," & Val(Trim(0)) & ",#" & Format(0, "mm/dd/yyyy") & "#, " & "'" & vVar_104 & "'" & (0 - 0) & "'" & vVar_10c & "'" & ")"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmJobRegister.frm :: procSetReport_New @ 0x00dfffb0]
select * from tempfinal order by partyname,issuedate,sr_no;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e07b50 @ 0x00e07b50]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e07b50 @ 0x00e07b50]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
Select * from accmst where grp_flag <> 'Y'   and acc_type <> '01'   and acc_type <> '02'   and acc_type <> '51'   and acc_type <> '52'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type <> '01' " & "  and acc_type <> '02' " & "  and acc_type <> '51' " & "  and acc_type <> '52' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
Select * from accmst where grp_flag <> 'Y'   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e08d30 @ 0x00e08d30]
${vVar_20 & vVar_1c & gVar_18935bc}' order by bt,name;
-- VB6 Expression: vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm :: Proc_00e0e520 @ 0x00e0e520]
select e.name,a.bt,a.id_no,b.acc_code,d.name as nameA,a.vchno,a.vchdate,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        c.shortname,b.tran_qty,tran_nos from inf a, ptl b, trantype c, accmst d, accmst e, ldr1 f where a.bt = b.bt   and a.id_no = b.id_no   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.acc_code = d.acc_code   and b.acc_code = e.acc_code   and a.tran_type in (${gVar_18935b0})   and a.VchDate >= cdate('" & Format(ctl_350.Text, "dd-MMM-yyyy") & "   and a.VchDate <= cdate('" & Format(ctl_34c.Text, "dd-MMM-yyyy") & "   and b.acc_code = f.acc_code   and b.bt = '${gVar_18935bc}'   and b.line_no = 1 order by e.name,a.vchdate,a.bt,a.id_no,a.vchno;
-- VB6 Expression: "select e.name,a.bt,a.id_no,b.acc_code,d.name as nameA,a.vchno,a.vchdate,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       c.shortname,b.tran_qty,tran_nos " & "from inf a, ptl b, trantype c, accmst d, accmst e, ldr1 f " & "where a.bt = b.bt " & "  and a.id_no = b.id_no " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & "  and b.acc_code = e.acc_code " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and a.VchDate >= cdate('" & Format(ctl_350.Text, "dd-MMM-yyyy") & " " & "  and a.VchDate <= cdate('" & Format(ctl_34c.Text, "dd-MMM-yyyy") & " " & "  and b.acc_code = f.acc_code " & "  and b.bt = '" & gVar_18935bc & "' " & "  and b.line_no = 1 " & "order by e.name,a.vchdate,a.bt,a.id_no,a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ea82f0 @ 0x00ea82f0]
select * from inf where bt = 'PU';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ea82f0 @ 0x00ea82f0]
update pth set acc_code = '${mField_48!acc_code}' where bt = '${mField_48!bt}'   and vchno = '${mField_48!VchNo}'   and tran_type = '${mField_48!tran_type}';
-- VB6 Expression: "update pth set acc_code = '" & mField_48!acc_code & "' " & "where bt = '" & mField_48!bt & "' " & "  and vchno = '" & mField_48!VchNo & "' " & "  and tran_type = '" & mField_48!tran_type & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ea82f0 @ 0x00ea82f0]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ea82f0 @ 0x00ea82f0]
select * from addons order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ea82f0 @ 0x00ea82f0]
select * from taxcode order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eace00 @ 0x00eace00]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eace00 @ 0x00eace00]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eace00 @ 0x00eace00]
Select * from trantype where bt = 'PU' or bt = 'CN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eace00 @ 0x00eace00]
${ctl_34c}where bt = 'SL' or bt = 'DN' order by bt,name;
-- VB6 Expression: ctl_34c & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eace00 @ 0x00eace00]
Select * from trantype where bt = 'DN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eaff50 @ 0x00eaff50]
Select * from accmst where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from addons where fieldname = 'ADDTAX' or fieldname = 'ADDVAT';
-- VB6 Expression: "select * from addons " & "where fieldname = 'ADDTAX' or fieldname = 'ADDVAT' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from addons where name = 'EXCISE DUTY' or fieldname = 'EXC'    or name = 'EDU CESS' or fieldname = 'EDU';
-- VB6 Expression: "select * from addons " & "where name = 'EXCISE DUTY' or fieldname = 'EXC' " & "   or name = 'EDU CESS' or fieldname = 'EDU' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from addons where name = 'GVAT' or fieldname = 'GVAT';
-- VB6 Expression: "select * from addons " & "where name = 'GVAT' or fieldname = 'GVAT' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo, sum(amount) as EXCAMT From PTHL where pthl.Tran_Type in (${mField_6c})   and pthl.bt = '${mField_ec}' GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo;
-- VB6 Expression: "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo, sum(amount) as EXCAMT " & "From PTHL " & "where pthl.Tran_Type in (" & mField_6c & ") " & "  and pthl.bt = '" & mField_ec & "' " & "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from pthl where Tran_Type in (${mField_6c})   and addons = 999   and pthl.bt = '${mField_ec}' order by tran_type,vchno;
-- VB6 Expression: "select * from pthl " & "where Tran_Type in (" & mField_6c & ") " & "  and addons = 999 " & "  and pthl.bt = '" & mField_ec & "' " & "order by tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
TRANSFORM sum(PTHL.Amount) AS [CSTAmount] SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo From PTHL,ADDONS where pthl.bt = '${mField_ec}'   and pthl.Tran_Type in (${mField_6c})   and pthl.addons in (${mField_74})   and pthl.addons = addons.addons GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo PIVOT addons.name;
-- VB6 Expression: "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & "where pthl.bt = '" & mField_ec & "' " & "  and pthl.Tran_Type in (" & mField_6c & ") " & "  and pthl.addons in (" & mField_74 & ") " & "  and pthl.addons = addons.addons " & "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate From PTH, ACCMST, TRANTYPE where PTH.Acc_Code in (${gVar_18935b4})   and ${mField_70}   and PTH.Acc_Code = ACCMST.Acc_Code   and PTH.Bt = TRANTYPE.Bt   and pth.bt = '${mField_ec}'   and PTH.Tran_Type = TRANTYPE.Tran_Type   and PTH.TaxCode in (${mField_68})   and format(vchdate,'yyyymmdd') between '" & Format(ctl_354.Text, "yyyymmdd") & "' and '" & Format(ctl_350.Text, "yyyymmdd") & "' GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate PIVOT PTH.TaxCode;
-- VB6 Expression: "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & mField_70 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & "  and pth.bt = '" & mField_ec & "' " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.TaxCode in (" & mField_68 & ") " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_354.Text, "yyyymmdd") & "' and '" & Format(ctl_350.Text, "yyyymmdd") & "' " & "GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & "PIVOT PTH.TaxCode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
delete  from tmpcolreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from tmpcolreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select acc_code from ptl where id_no = '${ctl_350}'   and bt = '${mField_ec}';
-- VB6 Expression: "select acc_code from ptl " & "where id_no = '" & ctl_350 & "' " & "  and bt = '" & mField_ec & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select * from pth where id_no = '${ctl_350}'   and bt = '${mField_ec}';
-- VB6 Expression: "select * from pth " & "where id_no = '" & ctl_350 & "' " & "  and bt = '" & mField_ec & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select a.* from pthl a, tmpcolreg b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.addons in (${mField_74});
-- VB6 Expression: "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & mField_74 & ") "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select a.* from pthl a, tmpcolreg b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.addons in (${Left(Trim(vVar_98}, "), Len(Trim(vVar_98 & ", "))) & ");
-- VB6 Expression: "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ") "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eb06b0 @ 0x00eb06b0]
select a.* from pth a, tmpcolreg b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno;
-- VB6 Expression: "select a.* from pth a, tmpcolreg b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eba970 @ 0x00eba970]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eba970 @ 0x00eba970]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00eba970 @ 0x00eba970]
select a.* from tmpcolreg a order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ec2f10 @ 0x00ec2f10]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ec2f10 @ 0x00ec2f10]
select a.taxcode,sum(a.BillAmt) as billamt,sum(a.CSTAmt) as CSTAmt,sum(Field_10) as  Field_10,sum(Field_12) as  Field_12 from tmpcolreg a group by taxcode;
-- VB6 Expression: "select a.taxcode,sum(a.BillAmt) as billamt,sum(a.CSTAmt) as CSTAmt,sum(Field_10) as  Field_10,sum(Field_12) as  Field_12 " & "from tmpcolreg a " & "group by taxcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ec2f10 @ 0x00ec2f10]
select * from taxcode where taxcode = '${ctl_354.Value}';
-- VB6 Expression: "select * from taxcode " & "where taxcode = '" & ctl_354.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ec8c90 @ 0x00ec8c90]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm :: Proc_00ec8c90 @ 0x00ec8c90]
select a.* from tmpcolreg a order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fc8b50 @ 0x00fc8b50]
delete from tds where tds_no = '${mField_44!tds_no}';
-- VB6 Expression: "delete from tds " & "where tds_no = '" & mField_44!tds_no & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fca490 @ 0x00fca490]
select * from TDS where tds_no = '${txt_acc_code.Text}' order by format(cr_date,'yyyymmdd');
-- VB6 Expression: "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & "order by format(cr_date,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fca490 @ 0x00fca490]
[Recordset.Find] "acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
select * from control where prog_name = 'TDS';
-- VB6 Expression: "select * from control " & "where prog_name = 'TDS'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
Select * from accmst where acc_type = '03'  order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type = '03'  " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
Select * from accmst where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
select * from tds_section order by nat_of_pay;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
select * from tds order by tds_no,format(cr_date,'yyyymmdd');
-- VB6 Expression: "select * from tds " & "order by tds_no,format(cr_date,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcd180 @ 0x00fcd180]
select distinct tds_no from tds;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcf8a0 @ 0x00fcf8a0]
select * from TDS where tds_no = '${mField_44!tds_no}' order by format(cr_date,'yyyymmdd');
-- VB6 Expression: "select * from TDS " & "where tds_no = '" & mField_44!tds_no & "' " & "order by format(cr_date,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcf8a0 @ 0x00fcf8a0]
[Recordset.Find] "acc_code = '${mField_44!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_44!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fcf8a0 @ 0x00fcf8a0]
[Recordset.Find] "acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fd11f0 @ 0x00fd11f0]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fd11f0 @ 0x00fd11f0]
delete from tds where tds_no = '${txt_acc_code.Text}';
-- VB6 Expression: "delete from tds " & "where tds_no = '" & txt_acc_code.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fd11f0 @ 0x00fd11f0]
[Recordset.Find] "tds_no = '${txt_acc_code.Text}';
-- VB6 Expression: [Recordset.Find] "tds_no = '" & txt_acc_code.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fd2be0 @ 0x00fd2be0]
select * from TDS where tds_no = '${txt_acc_code.Text}' order by format(cr_date,'yyyymmdd');
-- VB6 Expression: "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & "order by format(cr_date,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS.frm :: Proc_00fd2be0 @ 0x00fd2be0]
[Recordset.Find] "acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd42c0 @ 0x00fd42c0]
Name and Address Of the Person  | TDS Circle where  | Name And Address Of the person;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd5b60 @ 0x00fd5b60]
select * from company;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd5b60 @ 0x00fd5b60]
select * from tds where tds_no between '${ctl_30c.Value}' and '${ctl_308.Value}' order by tds_no,format(cr_date,'yyyymmdd');
-- VB6 Expression: "select * from tds " & "where tds_no between '" & ctl_30c.Value & "' and '" & ctl_308.Value & "' " & "order by tds_no,format(cr_date,'yyyymmdd')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd5b60 @ 0x00fd5b60]
select * from accmst where acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd5b60 @ 0x00fd5b60]
select * from addr where acc_code = '${mRsTemp!acc_code}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & mRsTemp!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd7630 @ 0x00fd7630]
select distinct tds_no from tds;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd7630 @ 0x00fd7630]
select grp_code,name from accmst;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm :: Proc_00fd7630 @ 0x00fd7630]
select * from tds_section order by nat_of_pay;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fd7eb0 @ 0x00fd7eb0]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fd9b30 @ 0x00fd9b30]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fd9b30 @ 0x00fd9b30]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fd9b30 @ 0x00fd9b30]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fd9b30 @ 0x00fd9b30]
Select * From CatMast order by Cat_Desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 from Inf a, ptl b where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(a.VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(a.VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 from Inf a, ptl b, Item as C, CatMast as D where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Value, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.itemcode = c.ItemCode   and c.CatNo = D.CatNo   and D.CatNo in (${mField_64}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & "from Inf a, ptl b, Item as C, CatMast as D " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Value, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.itemcode = c.ItemCode " & "  and c.CatNo = D.CatNo " & "  and D.CatNo in (" & mField_64 & ")" & " order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
select a.* from pthl a, syssetupo b where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(a.addons,'00000') = format(b.value,'00000')   and b.field_name = 'CENVATE';
-- VB6 Expression: "select a.* " & "from pthl a, syssetupo b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(a.addons,'00000') = format(b.value,'00000') " & "  and b.field_name = 'CENVATE' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
delete from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
select * from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fdf150 @ 0x00fdf150]
tran_type = ''   and id_no = 'select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 from Inf a, ptl b, Item as C, CatMast as D where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(VchDate,'yyyymmdd') between '';
-- VB6 Expression: "tran_type = '" & "' " & "  and id_no = '" & "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ACC_CODE2 " & "from Inf a, ptl b, Item as C, CatMast as D " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fe18f0 @ 0x00fe18f0]
select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC from Inf a, ptl b where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.line_no = 1 order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC " & "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & Format(ctl_340.Text, "yyyymmdd") & "' and '" & Format(ctl_33c.Text, "yyyymmdd") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.line_no = 1 " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fe18f0 @ 0x00fe18f0]
select a.* from pthl a, syssetupo b where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(a.addons,'00000') = format(b.value,'00000')   and b.field_name = 'CENVATE';
-- VB6 Expression: "select a.* " & "from pthl a, syssetupo b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(a.addons,'00000') = format(b.value,'00000') " & "  and b.field_name = 'CENVATE' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fe18f0 @ 0x00fe18f0]
delete from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fe18f0 @ 0x00fe18f0]
select * from tmppurreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fe18f0 @ 0x00fe18f0]
tran_type = ''   and id_no = 'select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC from Inf a, ptl b where a.bt = '${gVar_18935bc}'   and a.tran_type in (${mField_74})   and format(VchDate,'yyyymmdd') between '';
-- VB6 Expression: "tran_type = '" & "' " & "  and id_no = '" & "select a.*,b.itemcode,b.tran_qty,b.unit_rate,b.value,b.acc_code as ITEMACC " & "from Inf a, ptl b " & "where a.bt = '" & gVar_18935bc & "' " & "  and a.tran_type in (" & mField_74 & ") " & "  and format(VchDate,'yyyymmdd') between '" & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: salpurregSum_Cen @ 0x00fe6520]
select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno,        c.shortName,d.name,e.name as name2,f.name as nameI,        b.goodamt,b.addamt,b.lessamt from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.acc_code = d.acc_code   and a.acc_code2 = e.acc_code   and a.itemcode = f.itemcode order by a.vchdate,a.vchno,c.shortname;
-- VB6 Expression: "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & "       c.shortName,d.name,e.name as name2,f.name as nameI, " & "       b.goodamt,b.addamt,b.lessamt " & "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode " & "order by a.vchdate,a.vchno,c.shortname"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: salpurregSum_Cen @ 0x00fe6520]
0;
-- VB6 Expression: 0

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: salpurregSum_Cen @ 0x00fe6520]
select * from remmst where bt = 'SL' and shortname = 'WEIGHT';
-- VB6 Expression: "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: salpurregSum_Cen @ 0x00fe6520]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: salpurregSum_Cen @ 0x00fe6520]
select * from infrem where bt = '${ctl_304.Text}'   and id_no = '${vVar_124}'   and remcode = '${vVar_164}';
-- VB6 Expression: "select * from infrem " & "where bt = '" & ctl_304.Text & "' " & "  and id_no = '" & vVar_124 & "' " & "  and remcode = '" & vVar_164 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fea560 @ 0x00fea560]
select a.taxcode,d.name,sum(a.tran_amt) AS TRANAMT from tmppurreg a, accmst d where a.acc_code = d.acc_code group by a.taxcode,d.name;
-- VB6 Expression: "select a.taxcode,d.name,sum(a.tran_amt) AS TRANAMT " & "from tmppurreg a, accmst d " & "where a.acc_code = d.acc_code " & "group by a.taxcode,d.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fea560 @ 0x00fea560]
select * from taxcode;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fea560 @ 0x00fea560]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fea560 @ 0x00fea560]
TRANSFORM Sum(a.tran_amt) AS TVALUE SELECT a.TaxCode, d.name, Sum(a.tran_amt) AS tran_amt From TmpPurReg a,accmst d where a.acc_code = d.acc_code GROUP BY a.TaxCode, d.name PIVOT a.Acc_code2;
-- VB6 Expression: "TRANSFORM Sum(a.tran_amt) AS TVALUE " & "SELECT a.TaxCode, d.name, Sum(a.tran_amt) AS tran_amt " & "From TmpPurReg a,accmst d " & "where a.acc_code = d.acc_code " & "GROUP BY a.TaxCode, d.name " & "PIVOT a.Acc_code2"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00fea560 @ 0x00fea560]
${0xfeecd5}SELECT a.Acc_code2, d.name, Sum(a.tran_amt) AS tran_amt From TmpPurReg a,accmst d where a.acc_code = d.acc_code GROUP BY a.Acc_code2, d.name PIVOT a.TaxCode;
-- VB6 Expression: 0xfeecd5 & "SELECT a.Acc_code2, d.name, Sum(a.tran_amt) AS tran_amt " & "From TmpPurReg a,accmst d " & "where a.acc_code = d.acc_code " & "GROUP BY a.Acc_code2, d.name " & "PIVOT a.TaxCode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00feffa0 @ 0x00feffa0]
select a.vchno,a.vchdate,a.refno,a.refdate,a.bt,a.id_no,b.acc_code,a.naration,       b.naration as EFFNaration,b.tran_amt,b.dbcr,c.name,d.shortname  from inf a, eff b, accmst c,trantype d where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.bt = d.bt   and a.tran_type = d.tran_type   and b.tran_type in (${mField_74})   and a.VchDate >= cdate('" & Format(ctl_340.Text, "dd-MMM-yyyy") & "   and a.VchDate <= cdate('" & Format(ctl_33c.Text, "dd-MMM-yyyy") & "   and a.bt = 'JV' order by a.vchdate,a.vchno,a.bt,a.id_no;
-- VB6 Expression: "select a.vchno,a.vchdate,a.refno,a.refdate,a.bt,a.id_no,b.acc_code,a.naration," & "       b.naration as EFFNaration,b.tran_amt,b.dbcr,c.name,d.shortname  " & "from inf a, eff b, accmst c,trantype d " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and b.tran_type in (" & mField_74 & ") " & "  and a.VchDate >= cdate('" & Format(ctl_340.Text, "dd-MMM-yyyy") & " " & "  and a.VchDate <= cdate('" & Format(ctl_33c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = 'JV' " & "order by a.vchdate,a.vchno,a.bt,a.id_no"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff2520 @ 0x00ff2520]
select b.per,count(*),sum(b.amount) as amount from tmppurreg a, pthl b, addons c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.addons = c.addons   and trim(c.name) = 'GVAT' group by b.per Union select b.per,count(*),sum(b.amount) as amount from tmppurreg a, ptll b, addons c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.addons = c.addons   and trim(c.name) = 'GVAT' group by b.per;
-- VB6 Expression: "select b.per,count(*),sum(b.amount) as amount " & "from tmppurreg a, pthl b, addons c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & "group by b.per " & "Union " & "select b.per,count(*),sum(b.amount) as amount " & "from tmppurreg a, ptll b, addons c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.addons = c.addons " & "  and trim(c.name) = 'GVAT' " & "group by b.per"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff2520 @ 0x00ff2520]
select a.* from pthl a, tmppurreg b,addons c  where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.addons = c.addons   and trim(c.name) = 'GVAT';
-- VB6 Expression: "select a.* " & "from pthl a, tmppurreg b,addons c  " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons = c.addons " & "  and trim(c.name) = 'GVAT'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff2520 @ 0x00ff2520]
select a.* from ptll a, tmppurreg b,addons c  where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.addons = c.addons   and trim(c.name) = 'GVAT';
-- VB6 Expression: "select a.* " & "from ptll a, tmppurreg b,addons c  " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons = c.addons " & "  and trim(c.name) = 'GVAT'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff2520 @ 0x00ff2520]
select * from tmppurreg order by taxcode;
-- VB6 Expression: "select * from tmppurreg " & "order by taxcode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff2520 @ 0x00ff2520]
select * from ptl where bt = '${mField_48!uom}'   and vchno = 'bt = '${mField_48!uom}' and tran_type = '${vVar_c4}'   and tran_type = 'bt = '${mField_48!uom}' and tran_type = '${vVar_c4}' and vchno = '${vVar_104}';
-- VB6 Expression: "select * from ptl " & "where bt = '" & mField_48!uom & "' " & "  and vchno = '" & "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & "' " & "  and tran_type = '" & "bt = '" & mField_48!uom & "' " & "and tran_type = '" & vVar_c4 & "' " & "and vchno = '" & vVar_104 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
select * from taxcode order by taxcode;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno,        c.shortName,d.name,e.name as name2,f.name as nameI,        b.goodamt,b.addamt,b.lessamt,b.refdate,c.name as nameTT from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.acc_code = d.acc_code   and a.acc_code2 = e.acc_code   and a.itemcode = f.itemcode order by c.shortname,a.vchdate,a.vchno,c.shortname;
-- VB6 Expression: "select a.*,b.tran_qty as PTHTRANQTY,b.tran_nos as PTHTRANNOS,b.refno, " & "       c.shortName,d.name,e.name as name2,f.name as nameI, " & "       b.goodamt,b.addamt,b.lessamt,b.refdate,c.name as nameTT " & "from tmppurreg a, pth b, trantype c, accmst d, accmst e, item f " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.acc_code = d.acc_code " & "  and a.acc_code2 = e.acc_code " & "  and a.itemcode = f.itemcode " & "order by c.shortname,a.vchdate,a.vchno,c.shortname"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
select * from remmst where bt = 'SL' and shortname = 'WEIGHT';
-- VB6 Expression: "select * from remmst " & "where bt = 'SL' and shortname = 'WEIGHT'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
select * from infrem where bt = '${ctl_304.Text}'   and id_no = '${vVar_138}'   and remcode = '${vVar_178}';
-- VB6 Expression: "select * from infrem " & "where bt = '" & ctl_304.Text & "' " & "  and id_no = '" & vVar_138 & "' " & "  and remcode = '" & vVar_178 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSel.frm :: Proc_00ff5820 @ 0x00ff5820]
order by c.shortname,b.refdate,b.refno,a.vchno,c.shortname;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffb330 @ 0x00ffb330]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffb330 @ 0x00ffb330]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
${mField_48 & mRsAux}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: mField_48 & mRsAux & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
Select * from accmst where grp_flag <> 'Y'   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_00ffc990 @ 0x00ffc990]
${vVar_20 & vVar_1c & gVar_18935bc}' order by bt,name;
-- VB6 Expression: vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_01001ae0 @ 0x01001ae0]
select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c, ldr1 d where a.acc_code = d.acc_code   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and a.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and a.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & "   and a.bt = '${gVar_18935bc}' order by b.name,a.vchdate,a.vchno;
-- VB6 Expression: "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c, ldr1 d " & "where a.acc_code = d.acc_code " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and a.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and a.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = '" & gVar_18935bc & "' " & "order by b.name,a.vchdate,a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm :: Proc_01001ae0 @ 0x01001ae0]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d7210 @ 0x010d7210]
[Recordset.Filter] "Cat_Desc =' and {INF.TaxCode} in ('${Left(Trim(ctl_354.Value}, "), Len(Trim(ctl_354.Value & ", "))) & "';
-- VB6 Expression: [Recordset.Filter] "Cat_Desc ='" & " and {INF.TaxCode} in ('" & Left(Trim(ctl_354.Value & ", "), Len(Trim(ctl_354.Value & ", "))) & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d7210 @ 0x010d7210]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
select * from accgrp where (acc_type = '01' or acc_type = '51') order by name;
-- VB6 Expression: "select * from accgrp " & "where (acc_type = '01' or acc_type = '51') " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * from accmst where grp_flag <> 'Y'   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
${vVar_20 & vVar_1c & gVar_18935bc}' order by bt,name;
-- VB6 Expression: vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
Select * From CatMast order by Cat_Desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010d9220 @ 0x010d9220]
select * from taxcode order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010e0280 @ 0x010e0280]
select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "   and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & "   and a.bt = '${gVar_18935bc}'   and a.taxcode in (${mField_74}) order by b.name,a.vchdate,a.vchno;
-- VB6 Expression: "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & gVar_18935bc & "' " & "  and a.taxcode in (" & mField_74 & ") " & "order by b.name,a.vchdate,a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010e0280 @ 0x010e0280]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010e0280 @ 0x010e0280]
select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e, CatMast F where d.bt = '${ctl_340.Text}'   and d.id_no = 'select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "'   and d.tran_type = ''   and d.itemcode = e.itemcode   and e.catno = f.catno   and f.catno in (${mSql});
-- VB6 Expression: "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & "  and d.id_no = '" & "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "' " & "  and d.tran_type = '" & "' " & "  and d.itemcode = e.itemcode " & "  and e.catno = f.catno " & "  and f.catno in (" & mSql & ")"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010e0280 @ 0x010e0280]
select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e where d.bt = '${30}'   and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '${ctl_340.Text}'" = gVar_18935bc) & "'   and d.tran_type = '" & IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e, CatMast F where d.bt = '${ctl_340.Text}'   and d.id_no = 'select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd"), ") & "'   and d.itemcode = e.itemcode;
-- VB6 Expression: "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" & IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & "  and d.id_no = '" & "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd"), "") & "' " & "  and d.itemcode = e.itemcode "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyGrp.frm :: Proc_010e0280 @ 0x010e0280]
select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty from ptl d  where d.bt = 'Only partywise report in summery'   and d.id_no = '" & ((0 And "Only partywise report in summery" = "Only partywise report in summery") And " = gVar_18935bc) & "'   and d.tran_type = 'select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e where d.bt = '${30}'   and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '${ctl_340.Text}'" = gVar_18935bc) & "'   and d.tran_type = '" = 30 & "';
-- VB6 Expression: "select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty " & "from ptl d  " & "where d.bt = '" & "Only partywise report in summery" & "' " & "  and d.id_no = '" & ((0 And "Only partywise report in summery" = "Only partywise report in summery") And "" = gVar_18935bc) & "' " & "  and d.tran_type = '" & "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" = 30 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTds_Chq.frm :: Proc_01134630 @ 0x01134630]
update tds set chq_no = '${ctl_304.Text}'    chq_amt = ${ctl_308.Text} where nat_of_pay = '${ctl_310.Value}'   and bank_code = '${ctl_310.Value}'   and challan_no = '${ctl_310.Value}'   and format(challan_date,'yyyymmdd') = '" & Format(0, "yyyymmdd") & "';
-- VB6 Expression: "update tds " & "set chq_no = '" & ctl_304.Text & "'" & "    chq_amt = " & ctl_308.Text & " " & "where nat_of_pay = '" & ctl_310.Value & "' " & "  and bank_code = '" & ctl_310.Value & "' " & "  and challan_no = '" & ctl_310.Value & "' " & "  and format(challan_date,'yyyymmdd') = '" & Format(0, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTds_Chq.frm :: Proc_01134ff0 @ 0x01134ff0]
select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt,chq_no,chq_amt from tds group by nat_of_pay,bank_code,challan_no,challan_date,chq_no,chq_amt;
-- VB6 Expression: "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt,chq_no,chq_amt " & "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_no,chq_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select * from company;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select distinct challan_no from tds;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select sum(tds_amt) as TDS_AMT from tds;
-- VB6 Expression: "select sum(tds_amt) as TDS_AMT " & "from tds "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt, chq_amt from tds group by nat_of_pay,bank_code,challan_no,challan_date,chq_amt;
-- VB6 Expression: "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt, chq_amt " & "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_amt"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select a.* from addr a, tds b where a.acc_code = b.acc_code;
-- VB6 Expression: "select a.* from addr a, tds b " & "where a.acc_code = b.acc_code"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select a.* from AccMst a, tds b where a.acc_code = b.acc_code;
-- VB6 Expression: "select a.* from AccMst a, tds b " & "where a.acc_code = b.acc_code"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
select nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date,sum(cr_amt) as cramt,sum(tds_amt) as tdsamt from tds group by nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date;
-- VB6 Expression: "select nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date,sum(cr_amt) as cramt,sum(tds_amt) as tdsamt " & "from tds " & "group by nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm :: Proc_01136890 @ 0x01136890]
[Recordset.Find] "acc_code = '${mRsCheck!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123e4a0 @ 0x0123e4a0]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123e4a0 @ 0x0123e4a0]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
select * from item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
${lvw_310}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: lvw_310 & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_0123f830 @ 0x0123f830]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_01244920 @ 0x01244920]
select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_01244920 @ 0x01244920]
select c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By c.name;
-- VB6 Expression: "select c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_012478b0 @ 0x012478b0]
select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_31c.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_318.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelItem.frm :: Proc_012478b0 @ 0x012478b0]
select c.name as nameI,sum(d.netamt) as netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By c.name;
-- VB6 Expression: "select c.name as nameI,sum(d.netamt) as netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_31c.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_318.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124ae40 @ 0x0124ae40]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124ae40 @ 0x0124ae40]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
select * from CatMast order by cat_desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
${gDefaultTranType} Register Printing${Me}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: gDefaultTranType & " Register Printing" & Me & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_0124bf40 @ 0x0124bf40]
gVar_18935bc;
-- VB6 Expression: gVar_18935bc

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_01250fa0 @ 0x01250fa0]
select g.cat_desc,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g where a.itemcode = g.catno   and c.catno = g.catno   and b.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by g.cat_desc,c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select g.cat_desc,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by g.cat_desc,c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_01250fa0 @ 0x01250fa0]
select g.cat_desc,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g where a.itemcode = g.catno   and c.catno = g.catno   and b.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By g.cat_desc,c.name;
-- VB6 Expression: "select g.cat_desc,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By g.cat_desc,c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_01250fa0 @ 0x01250fa0]
select g.cat_desc,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g where a.itemcode = g.catno   and c.catno = g.catno   and b.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By g.cat_desc;
-- VB6 Expression: "select g.cat_desc,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, catmast g " & "where a.itemcode = g.catno " & "  and c.catno = g.catno " & "  and b.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By g.cat_desc"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_01256bf0 @ 0x01256bf0]
select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelCat.frm :: Proc_01256bf0 @ 0x01256bf0]
select c.name as nameI,sum(d.netamt) as netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By c.name;
-- VB6 Expression: "select c.name as nameI,sum(d.netamt) as netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_30c.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125a2c0 @ 0x0125a2c0]
delete from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125a2c0 @ 0x0125a2c0]
select * from ldr1;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125a2c0 @ 0x0125a2c0]
delete from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125a2c0 @ 0x0125a2c0]
select * from ldr2;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
select * from Item order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
${gDefaultTranType} Register Printing${Me}  and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: gDefaultTranType & " Register Printing" & Me & "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0125b7e0 @ 0x0125b7e0]
gVar_18935bc;
-- VB6 Expression: gVar_18935bc

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01261180 @ 0x01261180]
select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and g.acc_code = f.acc_code   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by f.name,c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01261180 @ 0x01261180]
select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and g.acc_code = f.acc_code   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By f.name,c.name;
-- VB6 Expression: "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By f.name,c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01265cd0 @ 0x01265cd0]
select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' order by c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_314.Text, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01265cd0 @ 0x01265cd0]
select c.name as nameI,sum(d.netamt) as netamt from ldr2 a, ptl b, item c, pth d, trantype e, accmst f where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & "   and d.VchDate <= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & "   and d.bt = '${gVar_18935bc}' group By c.name;
-- VB6 Expression: "select c.name as nameI,sum(d.netamt) as netamt " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and d.VchDate >= cdate('" & Format(ctl_314.Value, "dd-MMM-yyyy") & " " & "  and d.VchDate <= cdate('" & Format(ctl_310.Value, "dd-MMM-yyyy") & " " & "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01269940 @ 0x01269940]
select * from priselist;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_01269940 @ 0x01269940]
select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,b.unit,f.acc_code from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = d.bt   and b.tran_type = d.tran_type   and b.vchno = d.vchno   and b.bt = e.bt   and b.tran_type = e.tran_type   and g.acc_code = f.acc_code   and d.acc_code = f.acc_code   and b.tran_type in (${gVar_18935b0})   and format(d.VchDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "'   and format(d.VchDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "'   and d.bt = '${gVar_18935bc}' order by f.name,c.name,d.vchdate,d.vchno;
-- VB6 Expression: "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,b.unit,f.acc_code " & "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & "  and format(d.VchDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & "  and format(d.VchDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0126b8b0 @ 0x0126b8b0]
select f.name,c.name as nameI,b.* from ldr2 a, priselist b, item c, accmst f, ldr1 g where a.itemcode = b.itemcode   and a.itemcode = c.itemcode   and b.bt = '${gVar_18935bc}'   and b.acc_code = f.acc_code   and g.acc_code = f.acc_code   and format(b.lstDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "'   and format(b.lstDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' order by f.name,c.name,b.lstdate;
-- VB6 Expression: "select f.name,c.name as nameI,b.* " & "from ldr2 a, priselist b, item c, accmst f, ldr1 g " & "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = '" & gVar_18935bc & "' " & "  and b.acc_code = f.acc_code " & "  and g.acc_code = f.acc_code " & "  and format(b.lstDate,'yyyymmdd') >= '" & Format(ctl_314.Text, "yyyymmdd") & "' " & "  and format(b.lstDate,'yyyymmdd') <= '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "order by f.name,c.name,b.lstdate"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelPartyItem.frm :: Proc_0126b8b0 @ 0x0126b8b0]
select * from addr where acc_code = '${ctl_314.Text}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & ctl_314.Text & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b0c80 @ 0x012b0c80]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b0c80 @ 0x012b0c80]
select * from addons order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b0c80 @ 0x012b0c80]
select * from taxcode order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
select * from pthl where bt = '" & IIf(0, "PU", "SL") & "'   and Tran_Type in (${mField_64})   and addons = 999 order by tran_type,vchno;
-- VB6 Expression: "select * from pthl " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and Tran_Type in (" & mField_64 & ") " & "  and addons = 999 " & "order by tran_type,vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
TRANSFORM sum(PTHL.Amount) AS [CSTAmount] SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo From PTHL,ADDONS where pthl.bt = '" & IIf(0, "PU", "SL") & "'   and pthl.Tran_Type in (${mField_64})   and pthl.addons in (${mField_6c})   and pthl.addons = addons.addons GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo PIVOT addons.name;
-- VB6 Expression: "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & "where pthl.bt = '" & IIf(0, "PU", "SL") & "' " & "  and pthl.Tran_Type in (" & mField_64 & ") " & "  and pthl.addons in (" & mField_6c & ") " & "  and pthl.addons = addons.addons " & "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt From PTH, ACCMST, TRANTYPE where PTH.bt = '" & IIf(0, "PU", "SL") & "'   and PTH.Acc_Code in (${gVar_18935b4})   and PTH.Acc_Code = ACCMST.Acc_Code   and PTH.Bt = TRANTYPE.Bt   and PTH.Tran_Type = TRANTYPE.Tran_Type   and PTH.Tran_Type in (${mField_64})   and PTH.TaxCode in (${mField_60})   and format(vchdate,'yyyymmdd') between '" & Format(vVar_1ac, "yyyymmdd") & "' and '" & Format(vVar_20c, "yyyymmdd") & "' GROUP BY PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt PIVOT PTH.TaxCode;
-- VB6 Expression: "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.Tran_Type in (" & mField_64 & ") " & "  and PTH.TaxCode in (" & mField_60 & ") " & "  and format(vchdate,'yyyymmdd') between '" & Format(vVar_1ac, "yyyymmdd") & "' and '" & Format(vVar_20c, "yyyymmdd") & "' " & "GROUP BY PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt " & "PIVOT PTH.TaxCode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt From PTH, ACCMST, TRANTYPE where PTH.Acc_Code in (${gVar_18935b4})   and ${mField_68}   and PTH.Acc_Code = ACCMST.Acc_Code   and PTH.Bt = TRANTYPE.Bt   and PTH.Tran_Type = TRANTYPE.Tran_Type   and PTH.TaxCode in (${mField_60})   and format(vchdate,'yyyymmdd') between '" & Format(Trim(mField_60), "yyyymmdd") & "' and '" & Format("TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt From PTH, ACCMST, TRANTYPE where PTH.bt = '" & IIf(0, "PU", "SL") & "'   and PTH.Acc_Code in (" & gVar_18935b4, "yyyymmdd") & "' GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt PIVOT PTH.TaxCode;
-- VB6 Expression: "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & mField_68 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.TaxCode in (" & mField_60 & ") " & "  and format(vchdate,'yyyymmdd') between '" & Format(Trim(mField_60), "yyyymmdd") & "' and '" & Format("TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt " & "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTH.Acc_Code in (" & gVar_18935b4, "yyyymmdd") & "' " & "GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt " & "PIVOT PTH.TaxCode"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
delete  from tmpcolreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
select * from tmpcolreg;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012b47d0 @ 0x012b47d0]
select acc_code from ptl where id_no = '${ctl_314}'   and bt = '" & IIf(0, "PU", "SL") & "';
-- VB6 Expression: "select acc_code from ptl " & "where id_no = '" & ctl_314 & "' " & "  and bt = '" & IIf(0, "PU", "SL") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012bb4b0 @ 0x012bb4b0]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012bb4b0 @ 0x012bb4b0]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012bb4b0 @ 0x012bb4b0]
Select * from trantype where bt = 'PU' or bt = 'CN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012bb4b0 @ 0x012bb4b0]
Purchasewhere bt = 'SL' or bt = 'DN' order by bt,name;
-- VB6 Expression: "Purchase" & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012bb4b0 @ 0x012bb4b0]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012be540 @ 0x012be540]
Select * from accmst where acc_code not in (select parent_code from accbom)   and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012be540 @ 0x012be540]
Select * from accmst where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmColRep1.frm :: Proc_012be540 @ 0x012be540]
Select * from accmst where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')  and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from Vatmonth where yyyymm = '" & Format(ctl_314.Text, "yyyymm") & "';
-- VB6 Expression: "select * from Vatmonth " & "where yyyymm = '" & Format(ctl_314.Text, "yyyymm") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from Vatmonth where yyyymm = '200604';
-- VB6 Expression: "select * from Vatmonth " & "where yyyymm = '200604'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
update vatmonth set field1 = 0,field2 = 0,field3 = 0 where yyyymm = '${mField_10c}'   and uflag = 0;
-- VB6 Expression: "update vatmonth set field1 = 0,field2 = 0,field3 = 0 " & "where yyyymm = '" & mField_10c & "' " & "  and uflag = 0"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select count(*) from vatmonth where yyyymm < '${mField_10c}';
-- VB6 Expression: "select count(*) from vatmonth " & "where yyyymm < '" & mField_10c & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(openexc) from item;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from vatmonth where srno = 55 and yyyymm in (select max(yyyymm) from vatmonth                  where yyyymm < '${mField_10c};
-- VB6 Expression: "select * from vatmonth " & "where srno = 55 and yyyymm in (select max(yyyymm) from vatmonth " & "                 where yyyymm < '" & mField_10c & " "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from Vatmonth where yyyymm = '${mField_10c}';
-- VB6 Expression: "select * from Vatmonth " & "where yyyymm = '" & mField_10c & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = 37;
-- VB6 Expression: [Recordset.Find] "srno = 37"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(a.netamt) from pth a,accmst b where a.acc_code = b.acc_code   and b.acc_type = '02'   and bt = 'CN'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select sum(a.netamt) from pth a,accmst b " & "where a.acc_code = b.acc_code " & "  and b.acc_type = '02' " & "  and bt = 'CN' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(a.netamt) from pth a,accmst b where a.acc_code = b.acc_code   and b.acc_type = '02'   and bt = 'DN'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select sum(a.netamt) from pth a,accmst b " & "where a.acc_code = b.acc_code " & "  and b.acc_type = '02' " & "  and bt = 'DN' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2) from vatmonth where yyyymm = '${mField_10c}'   and srno between 75 and 76;
-- VB6 Expression: "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 75 and 76"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'SL'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and taxcode = 'TF';
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'PU'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and taxcode = 'TF';
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'PU' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'SL'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and (taxcode = 'OGS' or taxcode = 'BT');
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'PU'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and (taxcode = 'OGS' or taxcode = 'BT');
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'PU' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'PU'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and (tax_inv_no is null or trim(tax_inv_no) = '');
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'PU' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (tax_inv_no is null or trim(tax_inv_no) = '')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2) from vatmonth where yyyymm = '${mField_10c}'   and srno between 3 and 9;
-- VB6 Expression: "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 3 and 9"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2) from vatmonth where yyyymm = '${mField_10c}'   and srno = 12;
-- VB6 Expression: "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno = 12 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(netamt) from pth where bt = 'SL'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select sum(netamt) from pth " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from pthl a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = yyyymmdd   and a.per = 1;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from ptll a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = yyyymmdd   and a.per = 1;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from pthl a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = yyyymmdd   and a.per = 4;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 4"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from ptll a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & "   and a.per = 4;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 4"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from pthl a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & "   and a.per = 12.5;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 12.5"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(b.netamt),sum(a.amount) from ptll a,pth b where a.bt = b.bt   and a.vchno = b.vchno   and a.tran_type = b.tran_type   and b.bt = 'SL'   and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & "   and a.per = 12.5;
-- VB6 Expression: "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 12.5"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select bt,tran_type,vchno,netamt from pth  where bt = 'SL'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select bt,tran_type,vchno,netamt " & "from pth  " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from pthl where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${mRsTemp!VchNo}'   and pthl.addons =    and (per = 1 or per = 4 or per = 12.5);
-- VB6 Expression: "select * from pthl " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and pthl.addons = " & " " & "  and (per = 1 or per = 4 or per = 12.5)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from ptll where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${mRsTemp!VchNo}'   and addons =    and (per = 1 or per = 4 or per = 12.5);
-- VB6 Expression: "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & " " & "  and (per = 1 or per = 4 or per = 12.5)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 15 and 18;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 15 and 18 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from pth where bt = 'SL'   and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and taxcode = 'OGS';
-- VB6 Expression: "select * from pth " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'OGS' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(amount) from pthl where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${mRsTemp!VchNo}'   and addons = ${mRsTemp!VchNo}   and per = 4;
-- VB6 Expression: "select sum(amount) from pthl " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(amount) from ptll where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${mRsTemp!VchNo}'   and addons = ${mRsTemp!VchNo}   and per = 4;
-- VB6 Expression: "select sum(amount) from ptll " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 19 and 21;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 19 and 21 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(a.netamt) from pth a,addr b where a.acc_code = b.acc_code   and a.bt = 'PU'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and b.tin_no is not null   and trim(b.tin_no) <> '';
-- VB6 Expression: "select sum(a.netamt) " & "from pth a,addr b " & "where a.acc_code = b.acc_code " & "  and a.bt = 'PU' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tin_no is not null " & "  and trim(b.tin_no) <> ''"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(pth.netamt) FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code where pth.acc_code = addr.acc_code   and pth.bt = 'PU'   and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and (addr.tin_no is null        or trim(addr.tin_no) = '');
-- VB6 Expression: "select sum(pth.netamt) " & "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & "where pth.acc_code = addr.acc_code " & "  and pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (addr.tin_no is null " & "       or trim(addr.tin_no) = '')"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 24 and 26;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 24 and 26 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(a.netamt),sum(c.amount) from pth a,addr b, pthl c where a.acc_code = b.acc_code   and a.bt = 'PU'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'   and b.tin_no is not null   and trim(b.tin_no) <> ''   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and c.addons = yyyymmdd   and c.per = 1;
-- VB6 Expression: "select sum(a.netamt),sum(c.amount) " & "from pth a,addr b, pthl c " & "where a.acc_code = b.acc_code " & "  and a.bt = 'PU' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tin_no is not null " & "  and trim(b.tin_no) <> '' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and c.addons = " & "yyyymmdd" & " " & "  and c.per = 1"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select pth.bt,pth.vchno,pth.tran_type,addr.tin_no,pth.netamt FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code where pth.acc_code = addr.acc_code   and pth.bt = 'PU'   and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select pth.bt,pth.vchno,pth.tran_type,addr.tin_no,pth.netamt " & "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & "where pth.acc_code = addr.acc_code " & "  and pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select per,amount from pthl where bt = '${mField_44!bt}'   and vchno = '${mField_44!VchNo}'   and tran_type = '${mField_44!tran_type}'   and addons =  UNION select per,amount from ptll where bt = '${mField_44!bt}'   and vchno = '${mField_44!VchNo}'   and tran_type = '${mField_44!tran_type}'   and addons = ${mField_44!tran_type};
-- VB6 Expression: "select per,amount from pthl " & "where bt = '" & mField_44!bt & "' " & "  and vchno = '" & mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and addons = " & " " & "UNION " & "select per,amount from ptll " & "where bt = '" & mField_44!bt & "' " & "  and vchno = '" & mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and addons = " & mField_44!tran_type & " "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select bt,tran_type,vchno,netamt  from PTH LEFT JOIN Addr ON (PTH.Acc_Code = Addr.Acc_code) where pth.bt = 'PU'   and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "';
-- VB6 Expression: "select bt,tran_type,vchno,netamt " & " " & "from PTH LEFT JOIN Addr ON (PTH.Acc_Code = Addr.Acc_code) " & "where pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select * from ptll where bt = '${mRsTemp!bt}'   and tran_type = '${mRsTemp!tran_type}'   and vchno = '${mRsTemp!VchNo}'   and addons = ${mRsTemp!VchNo}   and (per = 1 or per = 4 or per = 12.5);
-- VB6 Expression: "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & mRsTemp!VchNo & " " & "  and (per = 1 or per = 4 or per = 12.5)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 29 and 32;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 29 and 32 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(37)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(37)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno = 35;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno = 35 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(38)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(38)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 37 and 38;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 37 and 38 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(39)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(39)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(40)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(40)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(41)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(41)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(42)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(42)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(44)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(44)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 41 and 44;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 41 and 44 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(45)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(45)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(46)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(46)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = 19;
-- VB6 Expression: [Recordset.Find] "srno = 19"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(48)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(48)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(50)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(50)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = 46;
-- VB6 Expression: [Recordset.Find] "srno = 46"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(51)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(51)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(52)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(52)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(53)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(53)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(54)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(54)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(55)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(55)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(57)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(57)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(58)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(58)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(59)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(59)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 57 and 59;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 57 and 59 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(60)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(60)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(61)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(61)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(62)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(62)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(63)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(63)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(67)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(67)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(68)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(68)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(69)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(69)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(70)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(70)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 67 and 70;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 67 and 70 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(71)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(71)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(72)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(72)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(75)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(75)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(76)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(76)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 75 and 76;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 75 and 76 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(77)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(77)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(78)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(78)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(81)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(81)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(82)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(82)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(83)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(83)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(84)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(84)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
select sum(field1),sum(field2),sum(field3) from vatmonth where yyyymm = '${mField_10c}'   and srno between 81 and 84;
-- VB6 Expression: "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & mField_10c & "' " & "  and srno between 81 and 84 "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012bee90 @ 0x012bee90]
[Recordset.Find] "srno = ${CStr(85)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(85)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012e5820 @ 0x012e5820]
select * from addons where name = 'GVAT';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012e5820 @ 0x012e5820]
VBGlobal;
-- VB6 Expression: VBGlobal

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012e5c90 @ 0x012e5c90]
select * from company;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVat201.frm :: Proc_012e5ef0 @ 0x012e5ef0]
[Recordset.Find] "srno = ${CStr(-104)};
-- VB6 Expression: [Recordset.Find] "srno = " & CStr(-104)

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
select * from Vatmonth where yyyymm = '200604';
-- VB6 Expression: "select * from Vatmonth " & "where yyyymm = '200604'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and uflag = 1;
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and uflag = 1"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & ctl_300.Value}'   and srno in (41,42,44);
-- VB6 Expression: 0x68030009 & ctl_300.Value & "' " & "  and srno in (41,42,44)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (50);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (50)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (58,59);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (58,59)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (61,62,63);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (61,62,63)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (67,68,69,70);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (67,68,69,70)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (75,76);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (75,76)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
${0x68030009 & vVar_30.Value}'   and srno in (81,82,83,84);
-- VB6 Expression: 0x68030009 & vVar_30.Value & "' " & "  and srno in (81,82,83,84)"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
update vatmonth set field1 = 0,field2 = 0,field3 = 0,str1='',str2='';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
select srno,yyyymm,name as NAME,field1 as Rupees,field2,field3,str1,str2,uflag;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
select srno,yyyymm,name as NAME,field1,field2,field3,str1 as [VALUE],str2,uflag;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm :: Proc_012faa10 @ 0x012faa10]
select srno,yyyymm,name as NAME,field1 as Increase,field2 as Decrease,field3,str1,str2,uflag;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159d850 @ 0x0159d850]
Update MyReports set flag = 'N';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159d850 @ 0x0159d850]
gReportWhere;
-- VB6 Expression: gReportWhere

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Delete from TmpSelectionItem;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Delete from TmpSelectionCat;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Delete from TmpSelectionAgent;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Insert into TmpSelectionItem (ItemName) values('${dtp_340.Value}');
-- VB6 Expression: "Insert into TmpSelectionItem (ItemName) values('" & dtp_340.Value & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Insert into TmpSelectionCat (CatagoryName) values('${dtp_340.Value}');
-- VB6 Expression: "Insert into TmpSelectionCat (CatagoryName) values('" & dtp_340.Value & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Insert into TmpSelectionAgent (AgentName) values('${dtp_340.Value}');
-- VB6 Expression: "Insert into TmpSelectionAgent (AgentName) values('" & dtp_340.Value & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
delete from tmpprn1;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_0159dbd0 @ 0x0159dbd0]
Insert into tmpprn1(Tran_Type) values('" & Format(ctl_35c.Value, "O") & "');
-- VB6 Expression: "Insert into tmpprn1(Tran_Type) values('" & Format(ctl_35c.Value, "O") & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_015a0d70 @ 0x015a0d70]
Delete from TmpSelectionAcc;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_015a0d70 @ 0x015a0d70]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_015a0d70 @ 0x015a0d70]
Select * from trantype;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_015a0d70 @ 0x015a0d70]
where bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Proc_015a0d70 @ 0x015a0d70]
order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Chng_Query @ 0x015a4820]
Select * from MyReports where Type='R' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' and trim(rep2) = '-' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & "R" & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' and trim(rep2) = '-' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegSalePur.frm :: Chng_Query @ 0x015a4820]
Select * from MyReports where Type='R' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' AND TRIM(REP2) ='${Trim(dtp_344.Value)}' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & "R" & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' AND TRIM(REP2) ='" & Trim(dtp_344.Value) & "' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9510 @ 0x015a9510]
Update MyReports set flag = 'N';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9510 @ 0x015a9510]
gReportWhere;
-- VB6 Expression: gReportWhere

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9890 @ 0x015a9890]
Delete from TmpSelectionItem;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9890 @ 0x015a9890]
Delete from TmpSelectionCat;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9890 @ 0x015a9890]
Delete from TmpSelectionAgent;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9890 @ 0x015a9890]
delete from tmpprn1;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015a9890 @ 0x015a9890]
Insert into tmpprn1(Tran_Type) values('" & Format(ctl_360.Value, "O") & "');
-- VB6 Expression: "Insert into tmpprn1(Tran_Type) values('" & Format(ctl_360.Value, "O") & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015ac2a0 @ 0x015ac2a0]
Delete from TmpSelectionAcc;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015ac2a0 @ 0x015ac2a0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015ac2a0 @ 0x015ac2a0]
Select * from trantype;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015ac2a0 @ 0x015ac2a0]
where bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Proc_015ac2a0 @ 0x015ac2a0]
order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Chng_Query @ 0x015afb00]
Select * from MyReports where Type='JV' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' and trim(rep2) = '-' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & "JV" & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' and trim(rep2) = '-' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm :: Chng_Query @ 0x015afb00]
Select * from MyReports where Type='JV' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' AND TRIM(REP2) ='${Trim(dtp_344.Value)}' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & "JV" & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' AND TRIM(REP2) ='" & Trim(dtp_344.Value) & "' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b49b0 @ 0x015b49b0]
Update MyReports set flag = 'N';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b49b0 @ 0x015b49b0]
gReportWhere;
-- VB6 Expression: gReportWhere

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b4d30 @ 0x015b4d30]
Delete from TmpSelectionItem;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b4d30 @ 0x015b4d30]
Delete from TmpSelectionCat;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b4d30 @ 0x015b4d30]
Delete from TmpSelectionAgent;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b4d30 @ 0x015b4d30]
delete from tmpprn1;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b4d30 @ 0x015b4d30]
Insert into tmpprn1(Tran_Type) values('" & Format(ctl_35c.Value, "O") & "');
-- VB6 Expression: "Insert into tmpprn1(Tran_Type) values('" & Format(ctl_35c.Value, "O") & "')"

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b7930 @ 0x015b7930]
Delete from TmpSelectionAcc;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b7930 @ 0x015b7930]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b7930 @ 0x015b7930]
Select * from trantype;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b7930 @ 0x015b7930]
where bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Proc_015b7930 @ 0x015b7930]
order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Chng_Query @ 0x015bb2a0]
Select * from MyReports where Type='${gVar_18935bc}' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' and trim(rep2) = '-' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & gVar_18935bc & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' and trim(rep2) = '-' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm :: Chng_Query @ 0x015bb2a0]
Select * from MyReports where Type='${gVar_18935bc}' AND TRIM(REP1) ='${Trim(dtp_340.Value)}' AND TRIM(REP2) ='${Trim(dtp_344.Value)}' and trim(CheckPara) = '${gVar_1893230}';
-- VB6 Expression: "Select * from MyReports where Type='" & gVar_18935bc & "' AND TRIM(REP1) ='" & Trim(dtp_340.Value) & "' AND TRIM(REP2) ='" & Trim(dtp_344.Value) & "' and trim(CheckPara) = '" & gVar_1893230 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_0175e480 @ 0x0175e480]
[Recordset.Filter] "Cat_Desc =' and {INF.TaxCode} in ('${Left(Trim(ctl_354.Value}, "), Len(Trim(ctl_354.Value & ", "))) & "';
-- VB6 Expression: [Recordset.Filter] "Cat_Desc ='" & " and {INF.TaxCode} in ('" & Left(Trim(ctl_354.Value & ", "), Len(Trim(ctl_354.Value & ", "))) & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_0175e480 @ 0x0175e480]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * from accmst where grp_flag <> 'Y'   and (acc_type = '02' or acc_type = '52')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
and (acc_type = '01' or acc_type = '51')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * from accmst where grp_flag <> 'Y'   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * from accmst where grp_flag <> 'Y'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * from trantype order by bt,name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
${vVar_20 & vVar_1c & gVar_18935bc}' order by bt,name;
-- VB6 Expression: vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
Select * From CatMast order by Cat_Desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01760490 @ 0x01760490]
select * from taxcode order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01767490 @ 0x01767490]
select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "   and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & "   and a.bt = '${gVar_18935bc}'   and a.taxcode in (${mField_74}) order by b.name,a.vchdate,a.vchno;
-- VB6 Expression: "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & " " & "  and (format(a.VchDate,'yyyymmdd') <='" & Format(0, "yyyymmdd") & " " & "  and a.bt = '" & gVar_18935bc & "' " & "  and a.taxcode in (" & mField_74 & ") " & "order by b.name,a.vchdate,a.vchno"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01767490 @ 0x01767490]
select * from addr;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01767490 @ 0x01767490]
select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e, CatMast F where d.bt = '${ctl_340.Text}'   and d.id_no = 'select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "'   and d.tran_type = ''   and d.itemcode = e.itemcode   and e.catno = f.catno   and f.catno in (${mSql});
-- VB6 Expression: "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & "  and d.id_no = '" & "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd") & "' " & "  and d.tran_type = '" & "' " & "  and d.itemcode = e.itemcode " & "  and e.catno = f.catno " & "  and f.catno in (" & mSql & ")"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01767490 @ 0x01767490]
select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e where d.bt = '${30}'   and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '${ctl_340.Text}'" = gVar_18935bc) & "'   and d.tran_type = '" & IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e, CatMast F where d.bt = '${ctl_340.Text}'   and d.id_no = 'select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt,        b.name,c.shortname from inf a, accmst b, trantype c where a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type in (${gVar_18935b0})   and (${gVar_18935b8})   and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd"), ") & "'   and d.itemcode = e.itemcode;
-- VB6 Expression: "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" & IIf(0, "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e, CatMast F " & "where d.bt = '" & ctl_340.Text & "' " & "  and d.id_no = '" & "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & "       b.name,c.shortname " & "from inf a, accmst b, trantype c " & "where a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & "  and (" & gVar_18935b8 & ") " & "  and (format(a.VchDate,'yyyymmdd') >='" & Format(0, "yyyymmdd"), "") & "' " & "  and d.itemcode = e.itemcode "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmRegSelParty.frm :: Proc_01767490 @ 0x01767490]
select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty from ptl d  where d.bt = 'Only partywise report in summery'   and d.id_no = '" & ((0 And "Only partywise report in summery" = "Only partywise report in summery") And " = gVar_18935bc) & "'   and d.tran_type = 'select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI from ptl d, item e where d.bt = '${30}'   and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '${ctl_340.Text}'" = gVar_18935bc) & "'   and d.tran_type = '" = 30 & "';
-- VB6 Expression: "select sum(d.tran_nos) as Tran_nos,sum(d.tran_qty) AS tran_qty " & "from ptl d  " & "where d.bt = '" & "Only partywise report in summery" & "' " & "  and d.id_no = '" & ((0 And "Only partywise report in summery" = "Only partywise report in summery") And "" = gVar_18935bc) & "' " & "  and d.tran_type = '" & "select d.tran_nos,d.tran_qty,d.unit_rate,d.value as pvalue,e.name as nameI " & "from ptl d, item e " & "where d.bt = '" & 30 & "' " & "  and d.id_no = '" & ((0 And 30 = ctl_340.Text) And ctl_340.Text & 0x502c98 & "Acc_code = '" & ctl_340.Text & "'" = gVar_18935bc) & "' " & "  and d.tran_type = '" = 30 & "' "

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185b880 @ 0x0185b880]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185ba50 @ 0x0185ba50]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185bcf0 @ 0x0185bcf0]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185bec0 @ 0x0185bec0]
[Recordset.Find] "name = '${ctl_34c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_34c.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185c1f0 @ 0x0185c1f0]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185c3c0 @ 0x0185c3c0]
[Recordset.Find] "name = '${ctl_350.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_350.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185c790 @ 0x0185c790]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
select a.*,b.name as PNAME ,c.name as TNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
where a.bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
select a.*,b.name as PNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0185cd90 @ 0x0185cd90]
order by format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
select a.*,b.name as PNAME ,c.name as TNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
where a.bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
select a.*,b.name as PNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018659c0 @ 0x018659c0]
order by format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0186eb90 @ 0x0186eb90]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0186eb90 @ 0x0186eb90]
where bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0186eb90 @ 0x0186eb90]
select * from pthl;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0186eb90 @ 0x0186eb90]
select * from eff;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
select * from Addons;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
order by name;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
Select * from accmst;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
where grp_flag <> 'Y';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_018711d0 @ 0x018711d0]
select * from taxcode order by taxcode;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
select a.*,b.name as PNAME ,c.name as TNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
where a.bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
select a.*,b.name as PNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
order by format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_01872990 @ 0x01872990]
select c.*,b.cat_desc;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
[Recordset.Filter] gSql;
-- VB6 Expression: [Recordset.Filter] gSql

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
select a.*,b.name as PNAME ,c.name as TNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
where a.bt = ';

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
order by b.name,a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
select a.*,b.name as PNAME;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
order by format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm :: Proc_0187a100 @ 0x0187a100]
select c.*,b.cat_desc;
