-- =============================================================================
-- Accurate.Mdb — Working/Report Table Bulk Population (INSERT INTO ... SELECT & SELECT ... INTO)
-- Total Bulk Staging Queries: 29
-- =============================================================================

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm :: Process_Pro @ 0x0114fa30]
Select per, amount,name,exc_inc from ptll  left join Addons on ptll.Addons = Addons.Addons  where bt = '${pArg4}'   and tran_type = '${pArg1}'   and vchno = ''   and Line_no = Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( 'Please Enter To Date', '','  order by line;
-- VB6 Expression: "Select per, amount,name,exc_inc from ptll " & " left join Addons on ptll.Addons = Addons.Addons " & " where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "' " & "  and Line_no = " & "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "Please Enter To Date" & "', '" & "','" & "  order by line"

-- [Source: Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm :: Proc_0117f650 @ 0x0117f650]
Select * from EFF Where  bt = 'RE' and Vchno='' and Tran_Type='insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values ('${ctl_318.Value}','' and DbCr='C';
-- VB6 Expression: "Select * from EFF Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & ctl_318.Value & "','" & "' and DbCr='C' "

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

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
insert into tmpprn1_tmp select a.* from tmpprn1 a where frm_name = 'IMMLDR'   and bt = 'PU';
-- VB6 Expression: "insert into tmpprn1_tmp " & "select a.* from tmpprn1 a " & "where frm_name = 'IMMLDR' " & "  and bt = 'PU' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmImmLdrPrn.frm :: Proc_00789490 @ 0x00789490]
insert into tmpprn1 select frm_name,code1, code2, bt, vchno,tran_date,doc_no,doc_date, naration, op_bal, bal_1, bal_2, run_bal,tran_type, totnetwgt, totpcs, color_desc, name, comp_nm, day_cr, prod_1, prod_2, sr_no, bt_disp, bal_11, bal_22, accname, tax_inv_no, tax_inv_date from tmpprn1_tmp  where frm_name = 'IMMLDR';
-- VB6 Expression: "insert into tmpprn1 " & "select frm_name,code1, code2, bt, vchno,tran_date,doc_no,doc_date, naration, op_bal, bal_1, bal_2, run_bal,tran_type, totnetwgt, totpcs, color_desc, name, comp_nm, day_cr, prod_1, prod_2, sr_no, bt_disp, bal_11, bal_22, accname, tax_inv_no, tax_inv_date from tmpprn1_tmp  " & "where frm_name = 'IMMLDR' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum.frm :: Proc_00857730 @ 0x00857730]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00881b00 @ 0x00881b00]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_0088bad0 @ 0x0088bad0]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp or grp_flag = 'Y' "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTread_T.frm :: Proc_00891ac0 @ 0x00891ac0]
insert into tmpmst select * from accmst where acc_type = '06'    or acc_type = '07'    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' " & "   or acc_type = '07' " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrTred.frm :: Proc_008a93b0 @ 0x008a93b0]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp    or grp_flag = 'Y';
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp " & "   or grp_flag = 'Y'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc2b50 @ 0x00cc2b50]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr.frm :: Proc_00cc72c0 @ 0x00cc72c0]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmBls.frm :: Proc_00e45740 @ 0x00e45740]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01052f90 @ 0x01052f90]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01057910 @ 0x01057910]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlr_T.frm :: Proc_01060450 @ 0x01060450]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07' or grp_flag = 'Y'    or acc_code = final_grp;
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' or grp_flag = 'Y' " & "   or acc_code = final_grp "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01087020 @ 0x01087020]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_0108f670 @ 0x0108f670]
insert into tmpmst select * from accmst where acc_type = '06' or acc_type = '07'    or acc_code = final_grp;
-- VB6 Expression: "insert into tmpmst select * from accmst " & "where acc_type = '06' or acc_type = '07' " & "   or acc_code = final_grp "

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmPlrAndTread_T.frm :: Proc_01095510 @ 0x01095510]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmTbrSum_hlp.frm :: Proc_0119f6f0 @ 0x0119f6f0]
insert into tmpmst select * from accmst;

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOutUnion];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryUnAdj];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOpPay];
