-- =============================================================================
-- Reconstructed Relational Schema & Embedded DDL Statements
-- Databases: Accurate.Mdb, accmain.mdb, AccPass.Mdb, Accurate_Log.Mdb
-- Discovered Tables with Column Mappings: 124
-- =============================================================================

-- Reconstructed CREATE TABLE Definitions (Inferred from SELECT/INSERT/UPDATE & ADO Field Bindings)

CREATE TABLE [Acc_type] (
    [acc_type] VARCHAR(100)
);

CREATE TABLE [accbom] (
    [acc_code] VARCHAR(100),
    [acc_type] VARCHAR(100),
    [compon_code] VARCHAR(100),
    [grp_flag] VARCHAR(10),
    [parent_code] VARCHAR(100)
);

CREATE TABLE [accgrp] (
    [acc_type] VARCHAR(100),
    [agentcode] VARCHAR(100),
    [Grp_Code] VARCHAR(100),
    [Name] VARCHAR(100)
);

CREATE TABLE [accmst] (
    [ACC_CODE] VARCHAR(100),
    [acc_type] VARCHAR(100),
    [bls_code] VARCHAR(100),
    [cl_bal] DOUBLE,
    [cl_dbcr] VARCHAR(100),
    [compon_code] VARCHAR(100),
    [cr_amt] DOUBLE,
    [credit] VARCHAR(100),
    [db_amt] DOUBLE,
    [debit] VARCHAR(100),
    [final_grp] VARCHAR(100),
    [grp_code] VARCHAR(100),
    [grp_Flag] VARCHAR(10),
    [lvl] VARCHAR(100),
    [name] VARCHAR(100),
    [op_Bal] DOUBLE,
    [Op_dbcr] VARCHAR(10),
    [parent_code] VARCHAR(100),
    [Sys_flag] VARCHAR(10),
    [tran_type] VARCHAR(100)
);

CREATE TABLE [Addons] (
    [acc_code] VARCHAR(100),
    [acc_code_sl] VARCHAR(100),
    [addons] VARCHAR(100),
    [calc_on] VARCHAR(100),
    [def_sign] VARCHAR(100),
    [disp_sr] INTEGER,
    [FieldName] VARCHAR(100),
    [flag] VARCHAR(10),
    [Name] VARCHAR(100),
    [no_1] VARCHAR(100)
);

CREATE TABLE [Addons1] (
    [addons] VARCHAR(100),
    [Name] VARCHAR(100),
    [no_1] VARCHAR(100)
);

CREATE TABLE [addr] (
    [acc_code] VARCHAR(100),
    [address_1] VARCHAR(255),
    [address_2] VARCHAR(255),
    [address_3] VARCHAR(255),
    [City] VARCHAR(100),
    [cr_day] VARCHAR(100),
    [Pin] VARCHAR(100),
    [sst_no] VARCHAR(100),
    [State] VARCHAR(100)
);

CREATE TABLE [addr_ship] (
    [acc_code] VARCHAR(100)
);

CREATE TABLE [AgentMst] (
    [address_1] VARCHAR(255),
    [address_2] VARCHAR(255),
    [address_3] VARCHAR(255),
    [agentcode] VARCHAR(100),
    [City] VARCHAR(100),
    [comm_per] DOUBLE,
    [Email] VARCHAR(100),
    [Name] VARCHAR(100),
    [phone_1] VARCHAR(100),
    [phone_2] VARCHAR(100),
    [State] VARCHAR(100)
);

CREATE TABLE [bank] (
    [name] VARCHAR(100)
);

CREATE TABLE [billhist] (
    [ACC_CODE] VARCHAR(100),
    [adj_amt] DOUBLE,
    [bt] VARCHAR(10),
    [Check_Sys] VARCHAR(100),
    [id_no] VARCHAR(100),
    [jvamt] DOUBLE,
    [Print_flag] VARCHAR(10),
    [REFDATE] DATETIME,
    [REFNO] VARCHAR(100),
    [ShortName] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [uid] INTEGER,
    [VCHDATE] DATETIME,
    [VCHNO] VARCHAR(100)
);

CREATE TABLE [billhist1] (
    [acc_code] VARCHAR(100)
);

CREATE TABLE [billprnH] (
    [bt] VARCHAR(10),
    [name] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [blh] (
    [bill_amt] DOUBLE,
    [bill_date] DATETIME,
    [bill_no] VARCHAR(100),
    [blf_doc_no] VARCHAR(100),
    [challan_serial] VARCHAR(100),
    [db_doc_no] VARCHAR(100),
    [debit_amt] DOUBLE,
    [party_code] VARCHAR(100),
    [xflag] VARCHAR(100)
);

CREATE TABLE [bll] (
    [challan_serial] VARCHAR(100)
);

CREATE TABLE [catmast] (
    [bt] VARCHAR(10),
    [cat_desc] VARCHAR(255),
    [cat_type] VARCHAR(100),
    [CatNo] VARCHAR(100),
    [exc_chapter] VARCHAR(100),
    [mst_flag] VARCHAR(10),
    [Name] VARCHAR(100),
    [sys_flag] VARCHAR(10),
    [tran_type] VARCHAR(100)
);

CREATE TABLE [chh] (
    [agentcode] VARCHAR(100),
    [chno] VARCHAR(100),
    [line_no] INTEGER,
    [uid] INTEGER
);

CREATE TABLE [chl] (
    [chno] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [line_no] INTEGER,
    [status] VARCHAR(100),
    [tran_nos] DOUBLE,
    [tran_qty] DOUBLE,
    [uid] INTEGER
);

CREATE TABLE [ColorMst] (
    [Color_Desc] VARCHAR(255),
    [ColorNo] VARCHAR(100),
    [designdocno] VARCHAR(100),
    [designNo] VARCHAR(100),
    [RecMeter] VARCHAR(100),
    [SaleMeter] VARCHAR(100),
    [SRNO] VARCHAR(100),
    [Type] VARCHAR(100)
);

CREATE TABLE [comcredeb] (
    [acc_code] VARCHAR(100)
);

CREATE TABLE [company] (
    [bill2bill] VARCHAR(100),
    [common_master] VARCHAR(100),
    [comp_2adr1] VARCHAR(255),
    [comp_2adr2] VARCHAR(255),
    [comp_2adr3] VARCHAR(255),
    [comp_2city] VARCHAR(100),
    [comp_adr1] VARCHAR(255),
    [comp_adr2] VARCHAR(255),
    [comp_adr3] VARCHAR(255),
    [comp_city] VARCHAR(100),
    [comp_name] VARCHAR(100),
    [comp_Style] VARCHAR(100),
    [companyno] INTEGER,
    [cst_no] VARCHAR(100),
    [dir_name] VARCHAR(100),
    [ecc_no] VARCHAR(100),
    [exc_coll] VARCHAR(100),
    [exc_div] VARCHAR(100),
    [exc_range] VARCHAR(100),
    [fax_2no] VARCHAR(100),
    [fax_no] VARCHAR(100),
    [fin_year_from] VARCHAR(100),
    [fin_year_upto] VARCHAR(100),
    [gst_no] VARCHAR(100),
    [pan_no] VARCHAR(100),
    [phone_2no] VARCHAR(100),
    [phone_no] VARCHAR(100),
    [Pin] VARCHAR(100),
    [pla_no] VARCHAR(100),
    [Resp_designation] VARCHAR(100),
    [Resp_person] DOUBLE,
    [tin_no] VARCHAR(100),
    [Type] VARCHAR(100),
    [UNIT] VARCHAR(100)
);

CREATE TABLE [comploc] (
    [acc_code2] VARCHAR(100),
    [ACCMA] VARCHAR(100),
    [bt] VARCHAR(10),
    [CGST] VARCHAR(100),
    [cgst_amt] DOUBLE,
    [companyno] INTEGER,
    [firstdate] DATETIME,
    [Found] VARCHAR(100),
    [hsn_code] VARCHAR(100),
    [IGST] VARCHAR(100),
    [LAST_ACCESS] DATETIME,
    [lastdate] DATETIME,
    [line_no] INTEGER,
    [location] VARCHAR(100),
    [mst_flag] VARCHAR(10),
    [Name] VARCHAR(100),
    [NetAmt] DOUBLE,
    [pname] VARCHAR(100),
    [refdate] DATETIME,
    [SGST] VARCHAR(100),
    [sgst_amt] DOUBLE,
    [sst_no] VARCHAR(100),
    [Taxable_amt] DOUBLE,
    [taxcode] VARCHAR(100),
    [tran_qty] DOUBLE,
    [tran_type] VARCHAR(100),
    [unit_rate] DOUBLE,
    [vchno] VARCHAR(100)
);

CREATE TABLE [control] (
    [flag] VARCHAR(10),
    [No_1] VARCHAR(100),
    [no_2] VARCHAR(100),
    [Prog_name] VARCHAR(100),
    [Series] VARCHAR(100)
);

CREATE TABLE [CUTH] (
    [doc_date] DATETIME,
    [doc_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [mtrs] DOUBLE,
    [no_sets] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [cutl] (
    [doc_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [mtrs] DOUBLE,
    [pcs] DOUBLE,
    [Type] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [DesignDet] (
    [Colors] VARCHAR(100),
    [designdocno] VARCHAR(100),
    [designNo] VARCHAR(100),
    [Finish] VARCHAR(100),
    [finmtr] DOUBLE,
    [FoldMtr] DOUBLE,
    [LineNo] VARCHAR(100),
    [lotno] VARCHAR(100),
    [Meters] VARCHAR(100),
    [receiptno] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [DesignMst] (
    [Date] DATETIME,
    [designdocno] VARCHAR(100),
    [designNo] VARCHAR(100),
    [finmtr] DOUBLE,
    [FoldMtr] DOUBLE,
    [MillCode] VARCHAR(100),
    [Repeat] VARCHAR(100),
    [TotColors] DOUBLE,
    [totMtr] DOUBLE,
    [Type] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [DesignTaka] (
    [DesignDocNo] VARCHAR(100),
    [pcs] DOUBLE,
    [SaleMeter] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [Diagnosis] (
    [code] INTEGER
);

CREATE TABLE [eff] (
    [ACC_CODE] VARCHAR(100),
    [acc_code2] VARCHAR(100),
    [acc_type] VARCHAR(100),
    [addons] VARCHAR(100),
    [adj_amt] DOUBLE,
    [bt] VARCHAR(10),
    [Check_Sys] VARCHAR(100),
    [chno] VARCHAR(100),
    [code1] VARCHAR(100),
    [code2] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [doc_no] VARCHAR(100),
    [grp_flag] VARCHAR(10),
    [id_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [line_no] INTEGER,
    [naration] VARCHAR(255),
    [status] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [uid] INTEGER,
    [VCHDATE] DATETIME,
    [VCHNO] VARCHAR(100)
);

CREATE TABLE [effline] (
    [acc_code] VARCHAR(100),
    [Acc_Code1] VARCHAR(100),
    [bankdate] DATETIME,
    [bankname] VARCHAR(100),
    [bt] VARCHAR(10),
    [ChequeDate] DATETIME,
    [ChequeNo] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [id_no] VARCHAR(100),
    [ItemName] VARCHAR(100),
    [line_no] INTEGER,
    [naration] VARCHAR(255),
    [our_vchno] VARCHAR(100),
    [Rate] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100)
);

CREATE TABLE [Error_Log] (
    [Date_Time] DATETIME,
    [Error_Desc] VARCHAR(255),
    [Error_No] VARCHAR(100),
    [Form_Name] VARCHAR(100),
    [Procedure_Name] VARCHAR(100)
);

CREATE TABLE [ExcPla] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [bt1] VARCHAR(10),
    [close_flag] VARCHAR(10),
    [doc_no] VARCHAR(100),
    [id_no] VARCHAR(100),
    [id_no1] VARCHAR(100),
    [lr_date] DATETIME,
    [lr_no] VARCHAR(100),
    [Name] VARCHAR(100),
    [rec_qty] DOUBLE,
    [rem_1] VARCHAR(100),
    [rem_2] VARCHAR(100),
    [rem_3] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [TransportCode] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100)
);

CREATE TABLE [HelpNar] (
    [Description] VARCHAR(255),
    [Fkey] VARCHAR(100),
    [shortkey] VARCHAR(100)
);

CREATE TABLE [HelpToolTip] (
    [Description] VARCHAR(255),
    [TranType] VARCHAR(100)
);

CREATE TABLE [INF] (
    [AbsolutePage] VARCHAR(100),
    [ACC_CODE] VARCHAR(100),
    [addons] VARCHAR(100),
    [adj_amt] DOUBLE,
    [AgentCode] VARCHAR(100),
    [Bt] VARCHAR(10),
    [cform_date] DATETIME,
    [cform_no] VARCHAR(100),
    [City] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [entry_date] DATETIME,
    [id_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [mobile_no] VARCHAR(100),
    [Naration] VARCHAR(255),
    [REFDATE] DATETIME,
    [REFNO] VARCHAR(100),
    [State] VARCHAR(100),
    [TAXCODE] VARCHAR(100),
    [TRAN] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [TransportCode] VARCHAR(100),
    [uid] INTEGER,
    [USERID] VARCHAR(100),
    [VCHDATE] DATETIME,
    [VCHNO] VARCHAR(100)
);

CREATE TABLE [infrem] (
    [bt] VARCHAR(10),
    [goodamt] DOUBLE,
    [id_no] VARCHAR(100),
    [Name] VARCHAR(100),
    [no_2] VARCHAR(100),
    [remark] VARCHAR(100),
    [remcode] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [Type] VARCHAR(100),
    [uid] INTEGER,
    [uom] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [issuedet] (
    [bt] VARCHAR(10),
    [IssueDocNo] VARCHAR(100),
    [mtr] DOUBLE,
    [op_flag] VARCHAR(10),
    [srno] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [issuemst] (
    [bt] VARCHAR(10),
    [IssueDocNo] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [LotNo] VARCHAR(100),
    [millcode] VARCHAR(100),
    [op_flag] VARCHAR(10),
    [ReceiptFin] VARCHAR(100),
    [recmtr] DOUBLE,
    [RecPcs] DOUBLE,
    [suppcode] VARCHAR(100),
    [tran_type] VARCHAR(100)
);

CREATE TABLE [Item] (
    [acc_code] VARCHAR(100),
    [acc_code_sl] VARCHAR(100),
    [acc_code_sl_tc] VARCHAR(100),
    [acc_code_tc] VARCHAR(100),
    [barcode] VARCHAR(100),
    [bt] VARCHAR(10),
    [CatNo] VARCHAR(100),
    [cl_st] VARCHAR(100),
    [Description] VARCHAR(255),
    [hsn_code] VARCHAR(100),
    [item_type] VARCHAR(100),
    [itemCode] VARCHAR(100),
    [location] VARCHAR(100),
    [max_lev] VARCHAR(100),
    [min_lev] VARCHAR(100),
    [name] VARCHAR(100),
    [op_st] VARCHAR(100),
    [op_stock_value] DOUBLE,
    [OPENEXC] VARCHAR(100),
    [pcs] DOUBLE,
    [prate] DOUBLE,
    [QtyMtrClStock] DOUBLE,
    [QtyMtropStock] DOUBLE,
    [qtymtrpur] DOUBLE,
    [QtyMtrRec] DOUBLE,
    [qtymtrSold] DOUBLE,
    [QtyPcsClStock] DOUBLE,
    [QtyPcsopstock] DOUBLE,
    [qtypcspur] DOUBLE,
    [QtyPcsRec] DOUBLE,
    [qtypcssold] DOUBLE,
    [Rate] DOUBLE,
    [re_order] VARCHAR(100),
    [srate] DOUBLE,
    [Status] VARCHAR(100),
    [std_weight] VARCHAR(100),
    [TotRecMts] DOUBLE,
    [TotRecPcs] DOUBLE,
    [TotSaleMts] DOUBLE,
    [TotSalePcs] DOUBLE,
    [tran_type] VARCHAR(100),
    [unit_code] VARCHAR(100),
    [uom] VARCHAR(100),
    [vat_inc_exc] VARCHAR(100),
    [vat_inc_exc_sl] VARCHAR(100),
    [vat_per] DOUBLE,
    [vat_per_sl] DOUBLE
);

CREATE TABLE [itemtrn] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [bt1] VARCHAR(10),
    [doc_Date] DATETIME,
    [doc_no] VARCHAR(100),
    [id_no] VARCHAR(100),
    [id_no1] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [new_bal] DOUBLE,
    [new_vch_no] VARCHAR(100),
    [old_bal] DOUBLE,
    [pur_sal_rate] DOUBLE,
    [rec_qty] DOUBLE,
    [tran_date] DATETIME,
    [tran_qty] DOUBLE,
    [tran_qty1] DOUBLE,
    [tran_qty_nos] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100)
);

CREATE TABLE [jobissue] (
    [billno] VARCHAR(100),
    [FullyReceived] VARCHAR(100),
    [op_flag] VARCHAR(10),
    [party_cd] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [JobReceipt] (
    [billno] VARCHAR(100),
    [receiptno] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [jvxref] (
    [bt2] VARCHAR(10),
    [new_vch_no] VARCHAR(100),
    [new_vch_no1] VARCHAR(100),
    [new_vch_no2] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [vchno] VARCHAR(100),
    [vchno1] VARCHAR(100),
    [vchno2] VARCHAR(100)
);

CREATE TABLE [ldr1] (
    [Acc_Code] VARCHAR(100),
    [sr_no] INTEGER
);

CREATE TABLE [ldr2] (
    [acc_code] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [sr_no] INTEGER
);

CREATE TABLE [ldr3] (
    [acc_code_grp] VARCHAR(100)
);

CREATE TABLE [lrh] (
    [bt] VARCHAR(10),
    [close_flag] VARCHAR(10)
);

CREATE TABLE [MillMst] (
    [MillAdd1] VARCHAR(100),
    [MillAdd2] VARCHAR(100),
    [MillAdd3] VARCHAR(100),
    [MillCity] VARCHAR(100),
    [MillCode] VARCHAR(100),
    [MillCountry] VARCHAR(100),
    [MillEmail] VARCHAR(100),
    [MillFax] VARCHAR(100),
    [MillName] VARCHAR(100),
    [MillPhone1] VARCHAR(100),
    [MillPhone2] VARCHAR(100)
);

CREATE TABLE [mp3] (
    [bt] VARCHAR(10),
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [mp9] (
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100),
    [issuqty] DOUBLE,
    [itemcode] VARCHAR(100),
    [Name] VARCHAR(100),
    [req_qnty] VARCHAR(100),
    [Status] VARCHAR(100),
    [totqty] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100)
);

CREATE TABLE [MR] (
    [itemcode] VARCHAR(100),
    [req_qnty] VARCHAR(100),
    [rowitem] VARCHAR(100)
);

CREATE TABLE [mr_cost] (
    [amount] DOUBLE,
    [itemcode] VARCHAR(100)
);

CREATE TABLE [MyReports] (
    [flag] VARCHAR(10),
    [Type] VARCHAR(100)
);

CREATE TABLE [odh] (
    [cgst_amt] DOUBLE,
    [desp_date] DATETIME,
    [desp_no] VARCHAR(100),
    [discount_amt] DOUBLE,
    [grand_amt] DOUBLE,
    [igst_amt] DOUBLE,
    [net_amt] DOUBLE,
    [packing_amt] DOUBLE,
    [party_code] VARCHAR(100),
    [purge] VARCHAR(100),
    [sgst_amt] DOUBLE
);

CREATE TABLE [opbank] (
    [acc_code] VARCHAR(100),
    [acc_code2] VARCHAR(100),
    [bankdate] DATETIME,
    [bt] VARCHAR(10),
    [ChqDate] DATETIME,
    [ChqNo] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [issuedocno] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchdate] DATETIME,
    [VchNo] VARCHAR(100)
);

CREATE TABLE [opbill] (
    [acc_code] VARCHAR(100),
    [acc_code2] VARCHAR(100),
    [agentcode] VARCHAR(100),
    [amount] DOUBLE,
    [bt] VARCHAR(10),
    [dbcr] VARCHAR(10),
    [id_no] VARCHAR(100),
    [Naration] VARCHAR(255),
    [refdate] DATETIME,
    [refno] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchdate] DATETIME,
    [VchNo] VARCHAR(100)
);

CREATE TABLE [oppayhist] (
    [acc_code] VARCHAR(100),
    [adj_amt] DOUBLE,
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100),
    [Naration] VARCHAR(255),
    [refdate] DATETIME,
    [refno] VARCHAR(100),
    [ShortName] VARCHAR(100),
    [total_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchdate] DATETIME,
    [vchno] VARCHAR(100)
);

CREATE TABLE [pass] (
    [companyno] INTEGER,
    [full_name] VARCHAR(100),
    [location] VARCHAR(100),
    [user_init] VARCHAR(100),
    [user_name] VARCHAR(100),
    [user_pass] VARCHAR(100)
);

CREATE TABLE [passline] (
    [companyno] INTEGER,
    [f_add] VARCHAR(10),
    [f_delete] VARCHAR(100),
    [f_edit] VARCHAR(10),
    [f_enable] VARCHAR(100),
    [form_caption] VARCHAR(100),
    [location] VARCHAR(100),
    [user_name] VARCHAR(100),
    [user_pass] VARCHAR(100)
);

CREATE TABLE [payhist] (
    [Acc_code] VARCHAR(100),
    [adj_amt] DOUBLE,
    [bill_amt] DOUBLE,
    [bt] VARCHAR(10),
    [bt1] VARCHAR(10),
    [bt2] VARCHAR(10),
    [Check_Sys] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [Disc_amt] DOUBLE,
    [Found] VARCHAR(100),
    [id_no] VARCHAR(100),
    [line_no] INTEGER,
    [new_our_vchno] VARCHAR(100),
    [new_vchno] VARCHAR(100),
    [OUR_TRAN_TYPE] VARCHAR(100),
    [our_uid] VARCHAR(100),
    [Our_vchdate] DATETIME,
    [our_vchno] VARCHAR(100),
    [refdate] DATETIME,
    [refno] VARCHAR(100),
    [total_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type1] VARCHAR(100),
    [tran_type2] VARCHAR(100),
    [uid] INTEGER,
    [vchdate] DATETIME,
    [vchno] VARCHAR(100),
    [vchno1] VARCHAR(100),
    [vchno2] VARCHAR(100)
);

CREATE TABLE [por2] (
    [tran_type] VARCHAR(100)
);

CREATE TABLE [print] (
    [print_date] DATETIME,
    [prog_name] VARCHAR(100)
);

CREATE TABLE [priselist] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [itemcode] VARCHAR(100),
    [lstdate] DATETIME,
    [Rate] DOUBLE,
    [UNIT] VARCHAR(100)
);

CREATE TABLE [production] (
    [prod_doc_no] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [PTH] (
    [ACC_CODE] VARCHAR(100),
    [addamt] DOUBLE,
    [agentcode] VARCHAR(100),
    [bt] VARCHAR(10),
    [comm_paid] VARCHAR(100),
    [comm_paid_date] DATETIME,
    [cr_day] VARCHAR(100),
    [dbcr] VARCHAR(10),
    [goodAmt] DOUBLE,
    [id_no] VARCHAR(100),
    [issuefull] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [lessamt] DOUBLE,
    [line_no] INTEGER,
    [name] VARCHAR(100),
    [netamt] DOUBLE,
    [paymode] VARCHAR(100),
    [REFDATE] DATETIME,
    [REFNO] VARCHAR(100),
    [TAX_INV_NO] VARCHAR(100),
    [TAXCODE] VARCHAR(100),
    [tran_nos] DOUBLE,
    [tran_qty] DOUBLE,
    [tran_type] VARCHAR(100),
    [TransportCode] VARCHAR(100),
    [uid] INTEGER,
    [unit_rate] DOUBLE,
    [VCHDATE] DATETIME,
    [VCHNO] VARCHAR(100)
);

CREATE TABLE [PTH_PO] (
    [acc_Code] VARCHAR(100),
    [agentcode] VARCHAR(100),
    [bt] VARCHAR(10),
    [chno] VARCHAR(100),
    [id_no] VARCHAR(100),
    [line_no] INTEGER,
    [refno] VARCHAR(100),
    [TAX_INV_NO] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [PTHL] (
    [acc_code] VARCHAR(100),
    [addons] VARCHAR(100),
    [amount] DOUBLE,
    [ass_val] DOUBLE,
    [bt] VARCHAR(10),
    [calc_on] VARCHAR(100),
    [id_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [Name] VARCHAR(100),
    [naration] VARCHAR(255),
    [per] DOUBLE,
    [tran_type] VARCHAR(100),
    [Type] VARCHAR(100),
    [uid] INTEGER,
    [uom] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [PTHL1] (
    [addons] VARCHAR(100),
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [PTHL_PO] (
    [acc_code] VARCHAR(100),
    [addons] VARCHAR(100),
    [amount] DOUBLE,
    [ass_val] DOUBLE,
    [bt] VARCHAR(10),
    [calc_on] VARCHAR(100),
    [Name] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [Type] VARCHAR(100),
    [uom] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [PTL] (
    [acc_code] VARCHAR(100),
    [addons] VARCHAR(100),
    [agentcode] VARCHAR(100),
    [broker] VARCHAR(100),
    [bt] VARCHAR(10),
    [ch_line_no] VARCHAR(100),
    [chno] VARCHAR(100),
    [entry_rate] DOUBLE,
    [gross_qty] DOUBLE,
    [id_no] VARCHAR(100),
    [ID_NO1] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [ItemName] VARCHAR(100),
    [Line_No] INTEGER,
    [Name] VARCHAR(100),
    [Naration] VARCHAR(255),
    [net_value] DOUBLE,
    [OTHER_AMT] DOUBLE,
    [other_rate] DOUBLE,
    [pcs] DOUBLE,
    [pur_rate] DOUBLE,
    [rate_per] DOUBLE,
    [remark1] VARCHAR(100),
    [remark2] VARCHAR(100),
    [stock_flag] VARCHAR(10),
    [totPcs] DOUBLE,
    [tran_nos] DOUBLE,
    [tran_qty] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [UNIT] VARCHAR(100),
    [unit_rate] DOUBLE,
    [Value] DOUBLE,
    [VCHNO] VARCHAR(100)
);

CREATE TABLE [PTl_PO] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [bt1] VARCHAR(10),
    [ch_line_no] VARCHAR(100),
    [chno] VARCHAR(100),
    [entry_rate] DOUBLE,
    [gross_qty] DOUBLE,
    [id_no] VARCHAR(100),
    [id_no1] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [line_no] INTEGER,
    [Name] VARCHAR(100),
    [Naration] VARCHAR(255),
    [OTHER_AMT] DOUBLE,
    [other_rate] DOUBLE,
    [pcs] DOUBLE,
    [pur_rate] DOUBLE,
    [rate_per] DOUBLE,
    [Rec_Qty] DOUBLE,
    [remark1] VARCHAR(100),
    [remark2] VARCHAR(100),
    [tran_nos] DOUBLE,
    [tran_qty] DOUBLE,
    [tran_type] VARCHAR(100),
    [UNIT] VARCHAR(100),
    [unit_rate] DOUBLE,
    [Value] DOUBLE,
    [vchno] VARCHAR(100)
);

CREATE TABLE [PTLL] (
    [acc_code] VARCHAR(100),
    [addons] VARCHAR(100),
    [amount] DOUBLE,
    [bt] VARCHAR(10),
    [per] DOUBLE,
    [tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100)
);

CREATE TABLE [PTLL_PO] (
    [bt] VARCHAR(10)
);

CREATE TABLE [ptlr] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [Line_No] INTEGER,
    [mtrs] DOUBLE,
    [Name] VARCHAR(100),
    [pcs] DOUBLE,
    [tran_type] VARCHAR(100),
    [Type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [QueryAddonPthlPTH] (
    [bt] VARCHAR(10),
    [Text] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [recdet] (
    [ColorNo] VARCHAR(100),
    [GrsWgt] DOUBLE,
    [ItemCode] VARCHAR(100),
    [lotno] VARCHAR(100),
    [NetWgt] DOUBLE,
    [Pcs] DOUBLE,
    [qty] DOUBLE,
    [RecDocDate] DATETIME,
    [recdocno] VARCHAR(100),
    [Sal_GrsWgt] DOUBLE,
    [Sal_NetWgt] DOUBLE,
    [Sal_Pcs] DOUBLE,
    [Sal_TareWgt] DOUBLE,
    [SRNO] VARCHAR(100),
    [TareWgt] DOUBLE,
    [uid] INTEGER
);

CREATE TABLE [receiptdet] (
    [issuedocno] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [line_no] INTEGER,
    [receiptdocno] VARCHAR(100),
    [receiptfin] VARCHAR(100),
    [recfin] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [ReceiptMst] (
    [bt] VARCHAR(10),
    [Finish] VARCHAR(100),
    [receiptdocno] VARCHAR(100),
    [RecFin] VARCHAR(100),
    [suppcode] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [uid] INTEGER
);

CREATE TABLE [recmst] (
    [ColorNo] VARCHAR(100),
    [ItemCode] VARCHAR(100),
    [Pcs] DOUBLE,
    [RecDocDate] DATETIME,
    [recdocno] VARCHAR(100),
    [serialno] VARCHAR(100),
    [TotGrsWgt] DOUBLE,
    [TotNetWgt] DOUBLE,
    [totPcs] DOUBLE,
    [TotTareWgt] DOUBLE,
    [uid] INTEGER
);

CREATE TABLE [remmst] (
    [bt] VARCHAR(10),
    [remcode] VARCHAR(100),
    [ShortName] VARCHAR(100),
    [texttype] VARCHAR(100),
    [tran_type] VARCHAR(100)
);

CREATE TABLE [remmstp] (
    [bt] VARCHAR(10),
    [remcode] VARCHAR(100),
    [Status] VARCHAR(100),
    [tran_type] VARCHAR(100)
);

CREATE TABLE [Saldet] (
    [GrsWgt] DOUBLE,
    [lotno] VARCHAR(100),
    [NetWgt] DOUBLE,
    [qty] DOUBLE,
    [Rec_SrNo] VARCHAR(100),
    [RecDocDate] DATETIME,
    [recdocno] VARCHAR(100),
    [SalDocDate] DATETIME,
    [saldocno] VARCHAR(100),
    [SalNetWgt] DOUBLE,
    [SalPcs] DOUBLE,
    [SRNO] VARCHAR(100),
    [TareWgt] DOUBLE,
    [uid] INTEGER
);

CREATE TABLE [salmst] (
    [acc_code] VARCHAR(100),
    [ColorNo] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [LabAmt] DOUBLE,
    [narration] VARCHAR(100),
    [NetAmt] DOUBLE,
    [Rate] DOUBLE,
    [SalDocDate] DATETIME,
    [saldocno] VARCHAR(100),
    [serialno] VARCHAR(100),
    [TotGrsWgt] DOUBLE,
    [TotNetWgt] DOUBLE,
    [totPcs] DOUBLE,
    [TotTareWgt] DOUBLE,
    [uid] INTEGER
);

CREATE TABLE [sauda] (
    [agentcode] VARCHAR(100),
    [nooflot] INTEGER,
    [purlot] VARCHAR(100),
    [saudadocno] VARCHAR(100),
    [SaudaNo] VARCHAR(100),
    [suppcode] VARCHAR(100)
);

CREATE TABLE [saudatrn] (
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100)
);

CREATE TABLE [sizemst] (
    [idesc] VARCHAR(255),
    [isize] VARCHAR(100)
);

CREATE TABLE [sysinfo] (
    [code] INTEGER,
    [companyno] INTEGER,
    [firstdate] DATETIME,
    [lastdate] DATETIME,
    [location] VARCHAR(100),
    [remark1] VARCHAR(100),
    [Series] VARCHAR(100),
    [Value] DOUBLE
);

CREATE TABLE [sysmenu] (
    [form_caption] VARCHAR(100),
    [form_visable] VARCHAR(100)
);

CREATE TABLE [syssetupo] (
    [field_name] VARCHAR(100),
    [uid] INTEGER,
    [Value] DOUBLE
);

CREATE TABLE [t1] (
    [Name] VARCHAR(100),
    [srno] VARCHAR(100)
);

CREATE TABLE [takadet] (
    [bt] VARCHAR(10),
    [id_no] VARCHAR(100),
    [issuedocno] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [Line] VARCHAR(100),
    [line_no] INTEGER,
    [mtrs] DOUBLE,
    [Tran_type] VARCHAR(100),
    [uid] INTEGER,
    [vchno] VARCHAR(100),
    [Weight] VARCHAR(100),
    [Wgt_ver] DOUBLE
);

CREATE TABLE [TaxCode] (
    [bt] VARCHAR(10),
    [Name] VARCHAR(100),
    [taxcode] VARCHAR(100),
    [tname] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [vat_per] DOUBLE,
    [VchNo] VARCHAR(100)
);

CREATE TABLE [Taxmast] (
    [hsn_code] VARCHAR(100),
    [Name] VARCHAR(100),
    [tax_per] DOUBLE
);

CREATE TABLE [tds] (
    [Acc_Code] VARCHAR(100),
    [bank_code] VARCHAR(100),
    [challan_date] DATETIME,
    [challan_no] VARCHAR(100),
    [chq_amt] DOUBLE,
    [chq_no] VARCHAR(100),
    [cr_amt] DOUBLE,
    [cr_date] DATETIME,
    [Name] VARCHAR(100),
    [nat_of_pay] VARCHAR(100),
    [tds_amt] DOUBLE,
    [tds_no] VARCHAR(100),
    [tds_rate] DOUBLE
);

CREATE TABLE [TEMPCHALLAN1] (
    [Acc_Code] VARCHAR(100),
    [Acc_Code1] VARCHAR(100),
    [BT] VARCHAR(10),
    [ChequeNo] VARCHAR(100),
    [ID_NO] VARCHAR(100),
    [ItemName] VARCHAR(100),
    [naration] VARCHAR(255),
    [Rate] DOUBLE,
    [Tran_Type] VARCHAR(100),
    [VchDate] DATETIME,
    [VchNo] VARCHAR(100)
);

CREATE TABLE [TEMPCHALLAN3] (
    [ChlnDate] DATETIME,
    [ChlnNo] VARCHAR(100),
    [IssueDocDate] DATETIME,
    [IssueDocNo] VARCHAR(100),
    [Narr] VARCHAR(100),
    [Rate] DOUBLE,
    [totMtr] DOUBLE,
    [totPcs] DOUBLE
);

CREATE TABLE [TEMPCHALLAN4] (
    [IssueDocDate] DATETIME,
    [IssueDocNo] VARCHAR(100),
    [Mtr1] DOUBLE,
    [Mtr2] DOUBLE,
    [SrNo1] VARCHAR(100),
    [SrNo2] VARCHAR(100)
);

CREATE TABLE [tempfinal] (
    [CHLNDATE] DATETIME,
    [CHLNNO] VARCHAR(100),
    [DIFF] VARCHAR(100),
    [ISSUEDATE] DATETIME,
    [ISSUEQTYWGT] DOUBLE,
    [ITEMNAME] VARCHAR(100),
    [PARTYNAME] VARCHAR(100),
    [PRODUCEITEM] VARCHAR(100),
    [RECEIPTDATE] DATETIME,
    [RECEIPTNO] VARCHAR(100),
    [RECEIPTQTYMTR] DOUBLE,
    [RECEIPTQTYWGT] DOUBLE,
    [sr_no] INTEGER,
    [WASTAGE] VARCHAR(100)
);

CREATE TABLE [tmp_hsn] (
    [cgst_amt] DOUBLE,
    [hsn_no] VARCHAR(100),
    [igst_amt] DOUBLE,
    [sgst_amt] DOUBLE,
    [Taxable_amt] DOUBLE,
    [tot_amt] DOUBLE
);

CREATE TABLE [tmpbls] (
    [amount_1] DOUBLE,
    [amount_11] DOUBLE,
    [amount_2] DOUBLE,
    [amount_22] DOUBLE,
    [grp_name_1] VARCHAR(100),
    [grp_name_2] VARCHAR(100),
    [grp_no_1] INTEGER,
    [grp_no_2] INTEGER,
    [NAME_1] VARCHAR(100),
    [name_2] VARCHAR(100),
    [Type_1] VARCHAR(100),
    [Type_2] VARCHAR(100)
);

CREATE TABLE [tmpbrp] (
    [acc_code] VARCHAR(100),
    [acc_code1] VARCHAR(100),
    [bankdate] DATETIME,
    [BankName] VARCHAR(100),
    [bt] VARCHAR(10),
    [ChqDate] DATETIME,
    [ChqNo] VARCHAR(100),
    [grp_code] VARCHAR(100),
    [id_no] VARCHAR(100),
    [Line1] VARCHAR(100),
    [tran_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [VchNo] VARCHAR(100)
);

CREATE TABLE [tmpfifo] (
    [bill_amt] DOUBLE
);

CREATE TABLE [tmpfifoitem] (
    [itemcode] VARCHAR(100)
);

CREATE TABLE [tmpgraph] (
    [field_1] VARCHAR(100),
    [field_2] VARCHAR(100),
    [field_3] VARCHAR(100)
);

CREATE TABLE [tmpmst] (
    [cl_bal] DOUBLE,
    [cl_dbcr] VARCHAR(100),
    [compon_code] VARCHAR(100),
    [cr_amt] DOUBLE,
    [db_amt] DOUBLE,
    [grp_flag] VARCHAR(10),
    [Name] VARCHAR(100),
    [op_bal] DOUBLE
);

CREATE TABLE [tmpout] (
    [acc_code] VARCHAR(100),
    [bill_amt] DOUBLE,
    [bt] VARCHAR(10),
    [BT2] VARCHAR(10),
    [comp_nm] VARCHAR(100),
    [Found] VARCHAR(100),
    [grp_flag] VARCHAR(10),
    [id_no] VARCHAR(100),
    [Name] VARCHAR(100),
    [pnd_amt] DOUBLE,
    [tran_type] VARCHAR(100),
    [tran_type1] VARCHAR(100),
    [vchdate] DATETIME,
    [vchno] VARCHAR(100),
    [vchno1] VARCHAR(100)
);

CREATE TABLE [TmpOutstanding] (
    [Acc_Code] VARCHAR(100),
    [Adj_Amt] DOUBLE,
    [BT1] VARCHAR(10),
    [Pnd_Amt] DOUBLE,
    [yourorder] VARCHAR(100)
);

CREATE TABLE [tmpplr] (
    [credit] VARCHAR(100),
    [debit] VARCHAR(100),
    [grp_no] VARCHAR(100),
    [Name] VARCHAR(100),
    [tot_flag] DOUBLE
);

CREATE TABLE [tmpprn1] (
    [bal_11] DOUBLE,
    [bal_2] DOUBLE,
    [bt] VARCHAR(10),
    [code1] VARCHAR(100),
    [comp_nm] VARCHAR(100),
    [day_cr] VARCHAR(100),
    [frm_name] VARCHAR(100),
    [itemcode] VARCHAR(100),
    [name] VARCHAR(100),
    [op_bal] DOUBLE,
    [prod_1] VARCHAR(100),
    [prod_2] VARCHAR(100),
    [qtymtropstock] DOUBLE,
    [sr_no] INTEGER,
    [Tran_Type] VARCHAR(100)
);

CREATE TABLE [tmpprn1_tmp] (
    [accname] VARCHAR(100),
    [bal_1] DOUBLE,
    [bal_11] DOUBLE,
    [bal_2] DOUBLE,
    [bal_22] DOUBLE,
    [bt] VARCHAR(10),
    [bt_disp] VARCHAR(100),
    [code1] VARCHAR(100),
    [code2] VARCHAR(100),
    [color_desc] VARCHAR(255),
    [comp_nm] VARCHAR(100),
    [day_cr] VARCHAR(100),
    [doc_date] DATETIME,
    [doc_no] VARCHAR(100),
    [frm_name] VARCHAR(100),
    [name] VARCHAR(100),
    [naration] VARCHAR(255),
    [op_bal] DOUBLE,
    [prod_1] VARCHAR(100),
    [prod_2] VARCHAR(100),
    [run_bal] DOUBLE,
    [sr_no] INTEGER,
    [tax_inv_date] DATETIME,
    [tax_inv_no] VARCHAR(100),
    [totnetwgt] DOUBLE,
    [totpcs] DOUBLE,
    [tran_date] DATETIME,
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [TmpPurReg] (
    [uom] VARCHAR(100)
);

CREATE TABLE [TmpSelectionAcc] (
    [acc_code] VARCHAR(100)
);

CREATE TABLE [TmpSelectionAgent] (
    [AgentName] VARCHAR(100)
);

CREATE TABLE [TmpSelectionCat] (
    [CatagoryName] VARCHAR(100)
);

CREATE TABLE [TmpSelectionItem] (
    [ItemName] VARCHAR(100)
);

CREATE TABLE [TmpSelectionVchNo] (
    [BT] VARCHAR(10),
    [Tran_Type] VARCHAR(100),
    [VchNo] VARCHAR(100)
);

CREATE TABLE [tmptbr] (
    [cl_bal] DOUBLE,
    [op_bal] DOUBLE
);

CREATE TABLE [transport] (
    [address_1] VARCHAR(255),
    [address_2] VARCHAR(255),
    [address_3] VARCHAR(255),
    [City] VARCHAR(100),
    [ContectPerson] DOUBLE,
    [Email] VARCHAR(100),
    [Fax] VARCHAR(100),
    [mobile_no] VARCHAR(100),
    [Name] VARCHAR(100),
    [Phone_1] VARCHAR(100),
    [phone_2] VARCHAR(100),
    [Pin] VARCHAR(100),
    [State] VARCHAR(100),
    [transportcode] VARCHAR(100)
);

CREATE TABLE [TranType] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [dispacc] VARCHAR(100),
    [Name] VARCHAR(100),
    [no_1] VARCHAR(100),
    [paymod] VARCHAR(100),
    [print_sel] VARCHAR(100),
    [receiptdocno] VARCHAR(100),
    [report_name] VARCHAR(100),
    [ShortName] VARCHAR(100),
    [Tran_type] VARCHAR(100),
    [type_flag] VARCHAR(10)
);

CREATE TABLE [trantypeser] (
    [acc_code] VARCHAR(100),
    [bt] VARCHAR(10),
    [bt2] VARCHAR(10),
    [id_no] VARCHAR(100),
    [new_Our_vchno] VARCHAR(100),
    [new_vchno] VARCHAR(100),
    [no_1] VARCHAR(100),
    [our_tran_type] VARCHAR(100),
    [our_vchno] VARCHAR(100),
    [ser_val] DOUBLE,
    [tran_type] VARCHAR(100),
    [vchno] VARCHAR(100)
);

CREATE TABLE [uid] (
    [uid] INTEGER
);

CREATE TABLE [unitmst] (
    [Name] VARCHAR(100),
    [UNIT] VARCHAR(100)
);

CREATE TABLE [Vatmonth] (
    [bt] VARCHAR(10),
    [field1] VARCHAR(100),
    [field2] VARCHAR(100),
    [field3] VARCHAR(100),
    [Name] VARCHAR(100),
    [SRNO] VARCHAR(100),
    [str1] VARCHAR(100),
    [str2] VARCHAR(100),
    [tran_type] VARCHAR(100),
    [uflag] VARCHAR(100),
    [VchNo] VARCHAR(100),
    [yyyymm] VARCHAR(100)
);
