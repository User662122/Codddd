-- =============================================================================
-- Masters & System Administration Forms — SQL Queries
-- Account Master, Item Master, Tax/HSN Master, Addons, Setup, Year-End & Maintenance SQL
-- Total Reconstructed SQL Logic Entries: 1288
-- =============================================================================

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071d580 @ 0x0071d580]
[Recordset.Find] "name = '${ctl_310.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_310.Value & "'"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071deb0 @ 0x0071deb0]
select a.*,ucase(hsn_code) AS UNAME from Taxmast a order by hsn_code;

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071fd80 @ 0x0071fd80]
select * from TaxMast order by hsn_code,name;
-- VB6 Expression: "select * from TaxMast " & "order by hsn_code,name"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_00720e30 @ 0x00720e30]
select * from TaxMast where ucase(hsn_Code) = '${UCase(txt_hsn_code.Text)}';
-- VB6 Expression: "select * from TaxMast " & "where ucase(hsn_Code) = '" & UCase(txt_hsn_code.Text) & "'"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_00721650 @ 0x00721650]
select * from TaxMast where ucase(name) = '${UCase(txt_Name.Text)}'   and HSn_code <> '${mRs!hsn_code}';
-- VB6 Expression: "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and HSn_code <> '" & mRs!hsn_code & "'"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_00723220 @ 0x00723220]
select * from item where HSN_Code = '${txt_hsn_code.Text}';
-- VB6 Expression: "select * from item " & "where HSN_Code = '" & txt_hsn_code.Text & "'"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_00723b70 @ 0x00723b70]
select * from TaxMast where ucase(name) = '${UCase(txt_Name.Text)}'   and HSN_Code <> '${mRs!hsn_code}';
-- VB6 Expression: "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and HSN_Code <> '" & mRs!hsn_code & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007aee20 @ 0x007aee20]
[Recordset.Find] "name = '${dtp_310.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & dtp_310.Value & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007aee20 @ 0x007aee20]
select * from accgrp where acc_type = '${mField_60!acc_type}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & mField_60!acc_type & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007aee20 @ 0x007aee20]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b0030 @ 0x007b0030]
[Recordset.Find] "name = '${CrystalReport_408.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_408.Value & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b38d0 @ 0x007b38d0]
[Recordset.Find] "name = '${cbo_3e8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & cbo_3e8.Value & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b3ed0 @ 0x007b3ed0]
Select * from accmst where grp_flag = 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b3ed0 @ 0x007b3ed0]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b43a0 @ 0x007b43a0]
select * from accmst where name = '${CrystalReport_400.Value}';
-- VB6 Expression: "select * from accmst " & "where name = '" & CrystalReport_400.Value & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b43a0 @ 0x007b43a0]
select * from addons where acc_code = '${rs_40!acc_code}'    or acc_code_sl = '${rs_40!acc_code}';
-- VB6 Expression: "select * from addons " & "where acc_code = '" & rs_40!acc_code & "' " & "   or acc_code_sl = '" & rs_40!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b43a0 @ 0x007b43a0]
select * from item where acc_code = '${mRsTemp!acc_code}'    or acc_code_sl = '${mRsTemp!acc_code}';
-- VB6 Expression: "select * from item " & "where acc_code = '" & mRsTemp!acc_code & "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b43a0 @ 0x007b43a0]
Select Account Group;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b43a0 @ 0x007b43a0]
Please Select Group Of Account;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select * from control;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from AccMst where left(acc_code,2) = 'A0' order by acc_code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from AccMst order by name;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from addr order by acc_code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from Addr_ship order by acc_code;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from Acc_type Order By Acc_type;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from AccGrp Order By Name;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
Select * from accmst where grp_flag = 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c5ba0 @ 0x007c5ba0]
select * from accmst where ucase(name) = '${UCase(cbo_3d0)}'   and acc_code <> '${vVar_b0}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3d0) & "' " & "  and acc_code <> '" & vVar_b0 & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c5ba0 @ 0x007c5ba0]
${vVar_50}where upper(name) = '${UCase(cbo_3d0)}'   and acc_code <> '${vVar_b0}';
-- VB6 Expression: vVar_50 & "where upper(name) = '" & UCase(cbo_3d0) & "' " & "  and acc_code <> '" & vVar_b0 & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c7aa0 @ 0x007c7aa0]
select * from addr where acc_code = '';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c7aa0 @ 0x007c7aa0]
select * from addr_ship where acc_code = '';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c7aa0 @ 0x007c7aa0]
[Recordset.Find] "Acc_code = '${mField_c0}';
-- VB6 Expression: [Recordset.Find] "Acc_code = '" & mField_c0 & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
[Recordset.Find] "compon_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & vVar_44 & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
[Recordset.Find] "acc_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_44 & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
select * from addr where acc_code = '';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
mField_a0;
-- VB6 Expression: mField_a0

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
select * from addr_ship where acc_code = '';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
[Recordset.Find] "acc_type = '';
-- VB6 Expression: [Recordset.Find] "acc_type = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
select * from accgrp where acc_type = '' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
[Recordset.Find] "grp_code = '';
-- VB6 Expression: [Recordset.Find] "grp_code = '" & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Data_Assign @ 0x007d1a90]
[Recordset.Find] "AgentCode = " & CStr(Val("));
-- VB6 Expression: [Recordset.Find] "AgentCode = " & CStr(Val(""))

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dc800 @ 0x007dc800]
[Recordset.Find] "parent_code = '${mRsCheck!acc_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dd060 @ 0x007dd060]
select * from addons where acc_code = '${mRsCheck!acc_code}'    or acc_code_sl = '${mRsCheck!acc_code}';
-- VB6 Expression: "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & "' " & "   or acc_code_sl = '" & mRsCheck!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dd060 @ 0x007dd060]
mField_ac;
-- VB6 Expression: mField_ac

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dd060 @ 0x007dd060]
${[Recordset.Find] vVar_ec}';
-- VB6 Expression: [Recordset.Find] vVar_ec & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dd060 @ 0x007dd060]
You Can't Delete System Group;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007dd060 @ 0x007dd060]
select * from item;

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007ded60 @ 0x007ded60]
select * from accmst where ucase(name) = '${UCase(cbo_3d0)}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3d0) & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007ded60 @ 0x007ded60]
${vVar_58}where upper(name) = '${UCase(cbo_3d0)}';
-- VB6 Expression: vVar_58 & "where upper(name) = '" & UCase(cbo_3d0) & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007ded60 @ 0x007ded60]
${mRsCheck!acc_code}where upper(name) = '${UCase(cbo_3d0)}'   and acc_code <> '${mRsCheck!acc_code}';
-- VB6 Expression: mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_3d0) & "' " & "  and acc_code <> '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e2f00 @ 0x007e2f00]
[Recordset.Find] "cat_desc = '${txt_catno.Value}';
-- VB6 Expression: [Recordset.Find] "cat_desc = '" & txt_catno.Value & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e3ee0 @ 0x007e3ee0]
[Recordset.Find] "acc_code = '${txt_acc_code.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_acc_code.Value & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e4310 @ 0x007e4310]
[Recordset.Find] "acc_code = '${mshf_acc_code_sl.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_acc_code_sl.Value & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e48d0 @ 0x007e48d0]
[Recordset.Find] "unit = '${txt_unit_code.Value}';
-- VB6 Expression: [Recordset.Find] "unit = '" & txt_unit_code.Value & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from item order by name;
-- VB6 Expression: "select * from item " & "order by name"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from unitmst order by unit;

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from catmast order by cat_desc;

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e7190 @ 0x007e7190]
select * from accmst where grp_flag <> 'Y'  order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e8a30 @ 0x007e8a30]
select * from item where ucase(name) = '${UCase(cbo_Name)}'   and itemcode <> ${mRsAux!itemcode};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & "  and itemcode <> " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e95b0 @ 0x007e95b0]
select * from item where itemcode = ${CStr(Val(0))};
-- VB6 Expression: "select * from item where itemcode = " & CStr(Val(0))

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e95b0 @ 0x007e95b0]
select max(itemcode) from item;

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007e9f60 @ 0x007e9f60]
[Recordset.Find] "name = '${cbo_Name.Text}';
-- VB6 Expression: [Recordset.Find] "name = '" & cbo_Name.Text & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007eba10 @ 0x007eba10]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007eba10 @ 0x007eba10]
[Recordset.Find] "catno =;
-- VB6 Expression: [Recordset.Find] "catno = "

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f02d0 @ 0x007f02d0]
select * from itemtrn where itemcode = ${mRsAux!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f08b0 @ 0x007f08b0]
select * from itemtrn where itemcode = ${mRsAux!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f11e0 @ 0x007f11e0]
select * from item where ucase(name) = '${UCase(cbo_Name)}'    or itemcode = ${Val(mField_60)};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & "   or itemcode = " & Val(mField_60)

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f11e0 @ 0x007f11e0]
select * from item where ucase(name) = '${UCase(cbo_Name)}'   and itemcode <> ${mRsAux!itemcode};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & "  and itemcode <> " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from addons;

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no;
-- VB6 Expression: "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from eff where bt = '${vVar_a0}'   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_130}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_130 & "' "

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from inf where bt = '${vVar_a0}'   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from inf " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select sum(amount) from PTHL1 where bt = '${vVar_a0}'   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no';
-- VB6 Expression: "select sum(amount) from PTHL1 " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' "

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from pthl where bt = '${vVar_a0}'   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from pthl " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
delete from eff where bt = '${vVar_a0}'   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_130}';
-- VB6 Expression: "delete from eff " & "where bt = '" & vVar_a0 & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_130 & "' "

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
select * from ptl where bt = ''   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from ptl " & "where bt = '" & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmImmEdit.frm :: Proc_007f3e20 @ 0x007f3e20]
delete from eff where bt = ''   and id_no = 'select * from ptl where itemcode = ${vVar_a0}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_130}';
-- VB6 Expression: "delete from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from ptl " & "where itemcode = " & vVar_a0 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_130 & "' "

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fa0a0 @ 0x007fa0a0]
[Recordset.Find] "name = '${dtp_308.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & dtp_308.Value & "'"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fa540 @ 0x007fa540]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "' "

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fad00 @ 0x007fad00]
[Recordset.Find] "name = '${cbo_31c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & cbo_31c.Value & "'"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fb690 @ 0x007fb690]
select * from control;

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fb690 @ 0x007fb690]
select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code;

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fb690 @ 0x007fb690]
select a.*,ucase(name) AS UNAME from agentmst a order by agentcode;

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007ff0e0 @ 0x007ff0e0]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007ff0e0 @ 0x007ff0e0]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007ff0e0 @ 0x007ff0e0]
select * from AccGrp order by name;
-- VB6 Expression: "select * from AccGrp " & "order by name"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007ff0e0 @ 0x007ff0e0]
select * from Acc_type where acc_type <= '02' Order By Acc_type;
-- VB6 Expression: "select * from Acc_type " & "where acc_type <= '02' " & "Order By Acc_type"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_008008c0 @ 0x008008c0]
select * from AccGrp where ucase(name) = '${UCase(cbo_Name)}'   and Grp_Code <> '${mRsAux!grp_code}';
-- VB6 Expression: "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & "  and Grp_Code <> '" & mRsAux!grp_code & "' "

-- [Source: Forms/Masters/frmGrp.frm :: Proc_00801270 @ 0x00801270]
[Recordset.Find] "prog_name = '${pArg1}';
-- VB6 Expression: [Recordset.Find] "prog_name = '" & pArg1 & "'"

-- [Source: Forms/Masters/frmGrp.frm :: Data_Assign @ 0x00802310]
[Recordset.Find] "acc_type = '';
-- VB6 Expression: [Recordset.Find] "acc_type = '" & "'"

-- [Source: Forms/Masters/frmGrp.frm :: Data_Assign @ 0x00802310]
[Recordset.Find] "AgentCode = " & CStr(Val("));
-- VB6 Expression: [Recordset.Find] "AgentCode = " & CStr(Val(""))

-- [Source: Forms/Masters/frmGrp.frm :: Proc_00804350 @ 0x00804350]
select * from AccGrp where ucase(name) = '${UCase(cbo_Name)}'   and Grp_Code <> '${mRsAux!grp_code}';
-- VB6 Expression: "select * from AccGrp " & "where ucase(name) = '" & UCase(cbo_Name) & "' " & "  and Grp_Code <> '" & mRsAux!grp_code & "'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cced0 @ 0x008cced0]
[Recordset.Find] "cat_desc = '${cbo_324.Value}';
-- VB6 Expression: [Recordset.Find] "cat_desc = '" & cbo_324.Value & "'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
[Recordset.Find] "comp_name = '';
-- VB6 Expression: [Recordset.Find] "comp_name = '" & "'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
select * from control;

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo;

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
[Recordset.Find] "prog_name = 'CATCODE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'CATCODE'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d08f0 @ 0x008d08f0]
select * from control where prog_name = 'CATCODE';
-- VB6 Expression: "select * from control " & "where prog_name = 'CATCODE'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d08f0 @ 0x008d08f0]
select * from catmast order by catno;
-- VB6 Expression: "select * from catmast " & "order by catno"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d08f0 @ 0x008d08f0]
select * from catmast order by cat_desc;
-- VB6 Expression: "select * from catmast " & "order by cat_desc"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d2050 @ 0x008d2050]
select * from catmast where ucase(cat_desc) = '${UCase(cbo_318)}'   and catno <> ${mRs!catno};
-- VB6 Expression: "select * from catmast " & "where ucase(cat_desc) = '" & UCase(cbo_318) & "' " & "  and catno <> " & mRs!catno

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d4610 @ 0x008d4610]
select * from item where catno = " & CStr("select * from item where catno = ");
-- VB6 Expression: "select * from item " & "where catno = " & CStr("select * from item " & "where catno = ")

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d50f0 @ 0x008d50f0]
select * from catmast where ucase(cat_desc) = '${UCase(cbo_318)}'   and catno <> ${mRs!catno};
-- VB6 Expression: "select * from catmast " & "where ucase(cat_desc) = '" & UCase(cbo_318) & "' " & "  and catno <> " & mRs!catno

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f5160 @ 0x008f5160]
select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate from priselist a,accmst b, item c where a.acc_code = '${ctl_330.Value}'   and a.acc_code = b.acc_code   and a.itemcode = c.itemcode order by c.name;
-- VB6 Expression: "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f53f0 @ 0x008f53f0]
[Recordset.Find] "acc_code = '${ctl_330.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_330.Value & "'"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f5650 @ 0x008f5650]
[Recordset.Find] "name = '${ctl_31c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_31c.Value & "'"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f5980 @ 0x008f5980]
[Recordset.Find] "name = '${ctl_334.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_334.Value & "'"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f5980 @ 0x008f5980]
select * from priselist where bt = '" & IIf(0, "PU", "SL") & "'   and acc_code = '${ctl_330.Value}'   and itemcode = ${mSql!itemcode};
-- VB6 Expression: "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & mSql!itemcode

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f6560 @ 0x008f6560]
[Recordset.Find] "name = '${ctl_320.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_320.Value & "'"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f6a20 @ 0x008f6a20]
select * from priselist where BT = '" & IIf(0, "PU", "SL") & "'   and acc_code = '${ctl_31c.Value}';
-- VB6 Expression: "select * from priselist " & "where BT = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & ctl_31c.Value & "' "

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f6a20 @ 0x008f6a20]
select * from priselist where bt = '${rs_18!bt}'   and acc_code = '${ctl_320.Value}'   and itemcode = ${rs_18!itemcode};
-- VB6 Expression: "select * from priselist " & "where bt = '" & rs_18!bt & "' " & "  and acc_code = '" & ctl_320.Value & "' " & "  and itemcode = " & rs_18!itemcode

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f8290 @ 0x008f8290]
Select * from accmst where acc_type In ('" & IIf(0, "02','52", "01','51") & "   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type In ('" & IIf(0, "02','52", "01','51") & " " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f8290 @ 0x008f8290]
Select * from Item order by name;
-- VB6 Expression: "Select * from Item " & "order by name"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f8290 @ 0x008f8290]
Select * from unitmst order by name;
-- VB6 Expression: "Select * from unitmst " & "order by name"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f8290 @ 0x008f8290]
select * from priselist where bt = '" & IIf(0, "PU", "SL") & "' order by acc_code,itemcode;
-- VB6 Expression: "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by acc_code,itemcode"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008f9680 @ 0x008f9680]
select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate from priselist a,accmst b, item c where a.acc_code = '${ctl_330.Value}'   and a.acc_code = b.acc_code   and a.itemcode = c.itemcode order by c.name;
-- VB6 Expression: "select a.bt,a.acc_code,b.name,a.itemcode,c.name as INAME,a.unit,a.rate,a.lstdate " & "from priselist a,accmst b, item c " & "where a.acc_code = '" & ctl_330.Value & "' " & "  and a.acc_code = b.acc_code " & "  and a.itemcode = c.itemcode " & "order by c.name"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008fab00 @ 0x008fab00]
[Recordset.Find] "acc_code = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_24 & "'"

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008fab00 @ 0x008fab00]
[Recordset.Find] "itemcode = ${vVar_24};
-- VB6 Expression: [Recordset.Find] "itemcode = " & vVar_24

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008fc170 @ 0x008fc170]
select * from priselist where bt = '" & IIf(0, "PU", "SL") & "'   and acc_code = '${ctl_330.Value}'   and itemcode = ${mSql!itemcode};
-- VB6 Expression: "select * from priselist " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and acc_code = '" & ctl_330.Value & "' " & "  and itemcode = " & mSql!itemcode

-- [Source: Forms/Masters/frmPriceList.frm :: Proc_008fc170 @ 0x008fc170]
[Recordset.Filter] mSql!itemcode;
-- VB6 Expression: [Recordset.Filter] mSql!itemcode

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_008ff2a0 @ 0x008ff2a0]
[Recordset.Find] "name = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_008ff690 @ 0x008ff690]
select * from AccMst where grp_flag = 'Y' order by name;
-- VB6 Expression: "select * from AccMst " & "where grp_flag = 'Y' " & "order by name"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_008ff690 @ 0x008ff690]
select * from AccMst order by name;
-- VB6 Expression: "select * from AccMst " & "order by name"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_008fff20 @ 0x008fff20]
select * from AccMst order by name;

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_009008b0 @ 0x009008b0]
[Recordset.Find] "name = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "name = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00901860 @ 0x00901860]
[Recordset.Find] "acc_code = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00901e10 @ 0x00901e10]
select * from accbom where compon_code = '${vVar_50}';
-- VB6 Expression: "select * from accbom " & "where compon_code = '" & vVar_50 & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00901e10 @ 0x00901e10]
select * from accmst where acc_code = '${rsTemp!parent_code}';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & rsTemp!parent_code & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00902fb0 @ 0x00902fb0]
select * from accmst where name = '${CrystalReport1.Value}';
-- VB6 Expression: "select * from accmst " & "where name = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00902fb0 @ 0x00902fb0]
select * from eff where acc_code = '${CrystalReport1.Value}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00902fb0 @ 0x00902fb0]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmGrpChg.frm :: Proc_00902fb0 @ 0x00902fb0]
select * from accbom where parent_code = 'Op. Bal. Exist  Can't Make As Group'   and compon_code <> '${vVar_a8}';
-- VB6 Expression: "select * from accbom " & "where parent_code = '" & "Op. Bal. Exist  Can't Make As Group" & "' " & "  and compon_code <> '" & vVar_a8 & "'"

-- [Source: Forms/Masters/frmMill.frm :: Proc_00909f50 @ 0x00909f50]
select * from control;

-- [Source: Forms/Masters/frmMill.frm :: Proc_00909f50 @ 0x00909f50]
select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode;

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090c8b0 @ 0x0090c8b0]
select * from company order by companyno;
-- VB6 Expression: "select * from company " & "order by companyno"

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090c8b0 @ 0x0090c8b0]
select * from MillMst order by MillCode;

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090c8b0 @ 0x0090c8b0]
select * from Control;

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090d230 @ 0x0090d230]
select * from MillMst where MillName = '${Trim(cbo_millname)}'   and MillCode <> ${mRs!MillCode};
-- VB6 Expression: "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & "' " & "  and MillCode <> " & mRs!MillCode

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090f170 @ 0x0090f170]
[Recordset.Find] "Prog_Name = 'MillCode';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "MillCode" & "'"

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090f970 @ 0x0090f970]
select * from MillMst where MillCode = ${cbo_MillCode.Text};
-- VB6 Expression: "select * from MillMst where MillCode = " & cbo_MillCode.Text

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090f970 @ 0x0090f970]
select * from MillMst where MillName = '${cbo_millname.Text}';
-- VB6 Expression: "select * from MillMst where MillName = '" & cbo_millname.Text & "'"

-- [Source: Forms/Masters/frmMill.frm :: Proc_0090f970 @ 0x0090f970]
select * from MillMst where MillName = '${Trim(cbo_millname)}'   and MillCode <> ${mRs!MillCode};
-- VB6 Expression: "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & "' " & "  and MillCode <> " & mRs!MillCode

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00911730 @ 0x00911730]
[Recordset.Find] "Color_desc = '${cbo_30c.Value}';
-- VB6 Expression: [Recordset.Find] "Color_desc = '" & cbo_30c.Value & "'"

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00912340 @ 0x00912340]
select * from Control;

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00912340 @ 0x00912340]
select * from ColorMst order by ColorNo;

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00912c50 @ 0x00912c50]
select * from ColorMst where Color_desc = '${Trim(cbo_Color_desc)}'   and ColorNo <> ${mRs!ColorNo};
-- VB6 Expression: "select * from ColorMst " & "where Color_desc = '" & Trim(cbo_Color_desc) & "' " & "  and ColorNo <> " & mRs!ColorNo

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00913e50 @ 0x00913e50]
[Recordset.Find] "Prog_Name = 'ColorNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "ColorNo" & "'"

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00914890 @ 0x00914890]
select * from ColorMst where ColorNo = ${cbo_ColorNo.Text};
-- VB6 Expression: "select * from ColorMst where ColorNo = " & cbo_ColorNo.Text

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00914890 @ 0x00914890]
select * from ColorMst where Color_desc = '${cbo_Color_desc.Text}';
-- VB6 Expression: "select * from ColorMst where Color_desc = '" & cbo_Color_desc.Text & "'"

-- [Source: Forms/Masters/frmColorMst.frm :: Proc_00914890 @ 0x00914890]
select * from ColorMst where Color_desc = '${Trim(cbo_Color_desc)}'   and ColorNo <> ${mRs!ColorNo};
-- VB6 Expression: "select * from ColorMst " & "where Color_desc = '" & Trim(cbo_Color_desc) & "' " & "  and ColorNo <> " & mRs!ColorNo

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00943100 @ 0x00943100]
[Recordset.Find] "acc_code = '${txt_acc_code.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_acc_code.Value & "'"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00943610 @ 0x00943610]
[Recordset.Find] "acc_code = '${mshf_acc_code_sl.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_acc_code_sl.Value & "'"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00945490 @ 0x00945490]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00945490 @ 0x00945490]
select * from Addons order by name;
-- VB6 Expression: "select * from Addons " & "order by name"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00945490 @ 0x00945490]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00946110 @ 0x00946110]
select * from Addons where ucase(name) = '${UCase(txt_Name.Text)}';
-- VB6 Expression: "select * from Addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00946110 @ 0x00946110]
select * from addons where ucase(name) = '${UCase(txt_Name.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00947380 @ 0x00947380]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00948cd0 @ 0x00948cd0]
select * from eff where acc_code = '${mRsAux!acc_code}'    or acc_code = '${mRsAux!acc_code_sl}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' "

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_009493c0 @ 0x009493c0]
select * from eff where acc_code = '${mRsAux!acc_code}'    or acc_code = '${mRsAux!acc_code_sl}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' "

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00949da0 @ 0x00949da0]
[Recordset.Find] "acc_code = '${mshf_acc_code_sl.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_acc_code_sl.Value & "'"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_00949da0 @ 0x00949da0]
select * from addons where ucase(name) = '${UCase(txt_Name.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no;
-- VB6 Expression: "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select * from eff where bt = '${vVar_98}'   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_128}'   and naration = '${vVar_98}';
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_128 & "' " & "  and naration = '" & vVar_98 & "' "

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select * from inf where bt = '${vVar_98}'   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from inf " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select sum(amount) from PTHL1 where bt = '${vVar_98}'   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no';
-- VB6 Expression: "select sum(amount) from PTHL1 " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' "

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select * from ptl where bt = '${vVar_98}'   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from ptl " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
delete from eff where bt = '${vVar_98}'   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_128}';
-- VB6 Expression: "delete from eff " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_128 & "' "

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
select * from pthl where bt = ''   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no' order by bt,id_no;
-- VB6 Expression: "select * from pthl " & "where bt = '" & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "order by bt,id_no"

-- [Source: Forms/Masters/frmAddonEdit.frm :: Proc_0094b620 @ 0x0094b620]
delete from eff where bt = ''   and id_no = 'select * from pthl where addons = ${vVar_98}   and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') order by bt,id_no'   and acc_code = '${vVar_128}';
-- VB6 Expression: "delete from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_128 & "' "

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a3ead0 @ 0x00a3ead0]
[Recordset.Find] "name = '${dtp_31c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & dtp_31c.Value & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a3ead0 @ 0x00a3ead0]
select * from accgrp where acc_type = '${mField_4c!acc_type}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & mField_4c!acc_type & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a3ead0 @ 0x00a3ead0]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a3faa0 @ 0x00a3faa0]
[Recordset.Find] "name = '${CrystalReport_3f8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3f8.Value & "' "

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select * from control;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from AccMst order by Acc_code;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from Acc_type Order By Acc_type;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from item;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from addons;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select * from AccGrp Order By Name;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select acc_code from eff;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst where  grp_flag <> 'Y';
-- VB6 Expression: "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) " & "from accmst " & "where  grp_flag <> 'Y'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end)),       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & "from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4da40 @ 0x00a4da40]
[Recordset.Find] "name = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "name = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4f4f0 @ 0x00a4f4f0]
[Recordset.Find] "acc_code = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a50410 @ 0x00a50410]
select Name from accmst where ucase(name) like '%${UCase(cbo_314)}%';
-- VB6 Expression: "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_314) & "%'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a50a80 @ 0x00a50a80]
select * from accmst where ucase(name) = '${UCase(cbo_314)}'   and acc_code <> '${vVar_94}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_314) & "' " & "  and acc_code <> '" & vVar_94 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a50a80 @ 0x00a50a80]
${vVar_34}where upper(name) = '${UCase(cbo_314)}'   and acc_code <> '${vVar_94}';
-- VB6 Expression: vVar_34 & "where upper(name) = '" & UCase(cbo_314) & "' " & "  and acc_code <> '" & vVar_94 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a52e30 @ 0x00a52e30]
select * from addr where acc_code = '';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a52e30 @ 0x00a52e30]
select * from addr_ship where acc_code = '';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
select * from addr where acc_code = '${vVar_40}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & vVar_40 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
mField_90;
-- VB6 Expression: mField_90

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
select * from addr_ship where acc_code = '${vVar_40}';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & vVar_40 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
[Recordset.Find] "acc_type = '${prg_3c0}';
-- VB6 Expression: [Recordset.Find] "acc_type = '" & prg_3c0 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
select * from accgrp where acc_type = '${prg_3c0}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & prg_3c0 & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
[Recordset.Find] "grp_code = '${prg_3c0}';
-- VB6 Expression: [Recordset.Find] "grp_code = '" & prg_3c0 & "' "

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster.frm :: Data_Assign @ 0x00a5a660]
[Recordset.Find] "AgentCode = ${CStr(Val(prg_3c0))};
-- VB6 Expression: [Recordset.Find] "AgentCode = " & CStr(Val(prg_3c0))

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a649a0 @ 0x00a649a0]
[Recordset.Find] "acc_code_sl = '${mRsCheck!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code_sl = '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a68c80 @ 0x00a68c80]
select * from eff where acc_code = '${mField_a8}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & mField_a8 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a68c80 @ 0x00a68c80]
You Can't Delete System Group;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
select * from accmst where ucase(name) = '${UCase(cbo_314)}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_314) & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
${vVar_7c}where upper(name) = '${UCase(cbo_314)}';
-- VB6 Expression: vVar_7c & "where upper(name) = '" & UCase(cbo_314) & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
[Recordset.Find] "parent_code = '${mField_9c}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & mField_9c & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
[Recordset.Find] "compon_code = '${mField_a8}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_a8 & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
[Recordset.Find] "acc_code = '${rs_48!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & rs_48!compon_code & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
${mRsCheck!acc_code}where upper(name) = '${UCase(cbo_314)}'   and acc_code <> '${mRsCheck!acc_code}';
-- VB6 Expression: mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_314) & "' " & "  and acc_code <> '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a6b1b0 @ 0x00a6b1b0]
select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end)),       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & "from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a71ef0 @ 0x00a71ef0]
[Recordset.Find] "name = '${dtp_Name.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & dtp_Name.Value & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a71ef0 @ 0x00a71ef0]
select * from accgrp where acc_type = '${mSql!acc_type}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & mSql!acc_type & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a71ef0 @ 0x00a71ef0]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a72ec0 @ 0x00a72ec0]
[Recordset.Find] "name = '${CrystalReport_3ec.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3ec.Value & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a734c0 @ 0x00a734c0]
[Recordset.Find] "name = '${cbo_3d8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & cbo_3d8.Value & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73ac0 @ 0x00a73ac0]
Select * from accmst where grp_flag = 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73ac0 @ 0x00a73ac0]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73f90 @ 0x00a73f90]
select * from accmst where name = '${ctl_3e0.Value}';
-- VB6 Expression: "select * from accmst " & "where name = '" & ctl_3e0.Value & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73f90 @ 0x00a73f90]
select * from addons where acc_code = '${mRsTemp!acc_code}'    or acc_code_sl = '${mRsTemp!acc_code}';
-- VB6 Expression: "select * from addons " & "where acc_code = '" & mRsTemp!acc_code & "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73f90 @ 0x00a73f90]
select * from item where acc_code = '${mRsTemp!acc_code}'    or acc_code_sl = '${mRsTemp!acc_code}';
-- VB6 Expression: "select * from item " & "where acc_code = '" & mRsTemp!acc_code & "' " & "   or acc_code_sl = '" & mRsTemp!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73f90 @ 0x00a73f90]
Select Account Group;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a73f90 @ 0x00a73f90]
Please Select Group Of Account;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select * from control;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select * from AccMst order by name;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select * from Acc_type Order By Acc_type;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select * from AccGrp Order By Name;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
Select * from accmst where grp_flag = 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag = 'Y' " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a83850 @ 0x00a83850]
select * from accmst where ucase(name) = '${UCase(cbo_3c0)}'   and acc_code <> '${vVar_a8}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3c0) & "' " & "  and acc_code <> '" & vVar_a8 & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a83850 @ 0x00a83850]
${vVar_48}where upper(name) = '${UCase(cbo_3c0)}'   and acc_code <> '${vVar_a8}';
-- VB6 Expression: vVar_48 & "where upper(name) = '" & UCase(cbo_3c0) & "' " & "  and acc_code <> '" & vVar_a8 & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a85640 @ 0x00a85640]
select * from addr where acc_code = '';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a85640 @ 0x00a85640]
select * from addr_ship where acc_code = '';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
[Recordset.Find] "compon_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & vVar_44 & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
[Recordset.Find] "acc_code = '${vVar_44}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_44 & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
select * from addr where acc_code = '';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
mField_88;
-- VB6 Expression: mField_88

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
select * from addr_ship where acc_code = '';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
[Recordset.Find] "acc_type = '';
-- VB6 Expression: [Recordset.Find] "acc_type = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
select * from accgrp where acc_type = '' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & "' " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
[Recordset.Find] "grp_code = '';
-- VB6 Expression: [Recordset.Find] "grp_code = '" & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMaster1.frm :: Data_Assign @ 0x00a8c400]
[Recordset.Find] "AgentCode = " & CStr(Val("));
-- VB6 Expression: [Recordset.Find] "AgentCode = " & CStr(Val(""))

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a96ff0 @ 0x00a96ff0]
[Recordset.Find] "parent_code = '${mRsCheck!acc_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a976e0 @ 0x00a976e0]
select * from addons where acc_code = '${mRsCheck!acc_code}'    or acc_code_sl = '${mRsCheck!acc_code}';
-- VB6 Expression: "select * from addons " & "where acc_code = '" & mRsCheck!acc_code & "' " & "   or acc_code_sl = '" & mRsCheck!acc_code & "' "

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a976e0 @ 0x00a976e0]
mField_94;
-- VB6 Expression: mField_94

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a976e0 @ 0x00a976e0]
${[Recordset.Find] vVar_e0}';
-- VB6 Expression: [Recordset.Find] vVar_e0 & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a976e0 @ 0x00a976e0]
You Can't Delete System Group;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a976e0 @ 0x00a976e0]
select * from item;

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a99240 @ 0x00a99240]
select * from accmst where ucase(name) = '${UCase(cbo_3c0)}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_3c0) & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a99240 @ 0x00a99240]
${vVar_44}where upper(name) = '${UCase(cbo_3c0)}';
-- VB6 Expression: vVar_44 & "where upper(name) = '" & UCase(cbo_3c0) & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a99240 @ 0x00a99240]
${mRsCheck!acc_code}where upper(name) = '${UCase(cbo_3c0)}'   and acc_code <> '${mRsCheck!acc_code}';
-- VB6 Expression: mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_3c0) & "' " & "  and acc_code <> '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmDesignTaka.frm :: Proc_00b4efb0 @ 0x00b4efb0]
Select * from ColorMst;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b500f0 @ 0x00b500f0]
SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.ProcessRate, ReceiptMst.Amt, ReceiptMst.Finish FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode WHERE ReceiptMst.SuppCode = '${txt_MillCode.Value}' And ReceiptMst.RecFin = 'N';
-- VB6 Expression: "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.ProcessRate, ReceiptMst.Amt, ReceiptMst.Finish " & "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & "WHERE ReceiptMst.SuppCode = '" & txt_MillCode.Value & "' And ReceiptMst.RecFin = 'N'"

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from control;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from DesignMst order by DesignDocNo;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from DesignDet order by DesignDocNo;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from DesignTaka order by DesignDocNo;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by Acc_Code;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b530a0 @ 0x00b530a0]
select * from ReceiptMst where Finish = 'N' order by ReceiptDocNo;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b538d0 @ 0x00b538d0]
Select * from ReceiptMst Where ReceiptDocNo = '${txt_uid.Text}';
-- VB6 Expression: "Select * from ReceiptMst Where ReceiptDocNo = '" & txt_uid.Text & "'"

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b538d0 @ 0x00b538d0]
select * from DesignDet order by DesignDocNo,LineNo;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b55310 @ 0x00b55310]
Select * from DesignDet where DesignDocNo =;

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b55df0 @ 0x00b55df0]
[Recordset.Find] "Prog_Name = 'DesignNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "DesignNo" & "'"

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b567c0 @ 0x00b567c0]
select * from DesignMst where DesignDocNo = ${cbo_designdocno.Text};
-- VB6 Expression: "select * from DesignMst where DesignDocNo = " & cbo_designdocno.Text

-- [Source: Forms/Masters/frmDesign.frm :: Proc_00b567c0 @ 0x00b567c0]
[Recordset.Find] "Prog_Name = 'DesignNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "DesignNo" & "'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2720 @ 0x00bb2720]
[Recordset.Find] "Name = '${cbo_344.Value}';
-- VB6 Expression: [Recordset.Find] "Name = '" & cbo_344.Value & "'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
select * from control;

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
select a.*,ucase(name) AS UNAME from Transport a order by Transportcode;

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
[Recordset.Find] "uname = '${UCase(mRs!Name)}';
-- VB6 Expression: [Recordset.Find] "uname = '" & UCase(mRs!Name) & "'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
[Recordset.Find] "prog_name = 'TRANSPORT';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TRANSPORT'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb6300 @ 0x00bb6300]
select * from Control;

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb6300 @ 0x00bb6300]
select * from Transport order by TransportCode;

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb7510 @ 0x00bb7510]
select * from Transport where Name = '${Trim(cbo_32c)}'   and TransportCode <> ${mRs!TransportCode};
-- VB6 Expression: "select * from Transport " & "where Name = '" & Trim(cbo_32c) & "' " & "  and TransportCode <> " & mRs!TransportCode

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb7f60 @ 0x00bb7f60]
Insert into Transport(TransportCode,Name,address_1,address_2,address_3,City,State,Phone_1,Phone_2,Fax,Email,ContectPerson) Values('${cbo_prog_name.Text}','${cbo_32c.Text}','${cbo_328.Text}','${cbo_324.Text}','${cbo_320.Text}','${cbo_31c.Text}','${cbo_318.Text}','${cbo_314.Text}','${cbo_310.Text}','${cbo_334.Text}','${cbo_30c.Text}','${cbo_308.Text}');
-- VB6 Expression: "Insert into Transport(TransportCode,Name,address_1," & "address_2,address_3,City,State," & "Phone_1,Phone_2,Fax,Email,ContectPerson)" & " Values('" & cbo_prog_name.Text & "','" & cbo_32c.Text & "'," & "'" & cbo_328.Text & "','" & cbo_324.Text & "'," & "'" & cbo_320.Text & "','" & cbo_31c.Text & "'," & "'" & cbo_318.Text & "','" & cbo_314.Text & "'," & "'" & cbo_310.Text & "','" & cbo_334.Text & "'," & "'" & cbo_30c.Text & "','" & cbo_308.Text & "')"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb9aa0 @ 0x00bb9aa0]
[Recordset.Find] "Prog_Name = 'TRANSPORT';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "TRANSPORT" & "'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bba2d0 @ 0x00bba2d0]
select id_no from pth where TransportCode = ${mRs!TransportCode};
-- VB6 Expression: "select id_no from pth " & "where TransportCode = " & mRs!TransportCode

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bba8f0 @ 0x00bba8f0]
Update Transport set Name ='${cbo_32c.Text}'address_1 ='${cbo_328.Text}'address_2 ='${cbo_324.Text}'address_3 ='${cbo_320.Text}'City ='${cbo_31c.Text}'State ='${cbo_318.Text}'Phone_1 ='${cbo_314.Text}'Phone_2 ='${cbo_310.Text}'Fax ='${cbo_334.Text}'Fax ='${cbo_30c.Text}'ContectPerson ='${cbo_308.Text}' Where TransportCode = '${cbo_prog_name.Text}';
-- VB6 Expression: "Update Transport set Name ='" & cbo_32c.Text & "'" & "address_1 ='" & cbo_328.Text & "'" & "address_2 ='" & cbo_324.Text & "'" & "address_3 ='" & cbo_320.Text & "'" & "City ='" & cbo_31c.Text & "'" & "State ='" & cbo_318.Text & "'" & "Phone_1 ='" & cbo_314.Text & "'" & "Phone_2 ='" & cbo_310.Text & "'" & "Fax ='" & cbo_334.Text & "'" & "Fax ='" & cbo_30c.Text & "'" & "ContectPerson ='" & cbo_308.Text & "' " & "Where TransportCode = '" & cbo_prog_name.Text & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c94040 @ 0x00c94040]
[Recordset.Find] "name = '${ctl_310.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_310.Value & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c94970 @ 0x00c94970]
select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit;

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c96840 @ 0x00c96840]
select * from unitmst order by name;
-- VB6 Expression: "select * from unitmst " & "order by name"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c979d0 @ 0x00c979d0]
select * from unitmst where ucase(unit) = '${UCase(txt_UNIT.Text)}';
-- VB6 Expression: "select * from unitmst " & "where ucase(unit) = '" & UCase(txt_UNIT.Text) & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c981c0 @ 0x00c981c0]
select * from unitmst where ucase(name) = '${UCase(txt_Name.Text)}'   and unit <> '${mRs!UNIT}';
-- VB6 Expression: "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and unit <> '" & mRs!UNIT & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c99c40 @ 0x00c99c40]
select * from item where unit_code = '${txt_UNIT.Text}';
-- VB6 Expression: "select * from item " & "where unit_code = '" & txt_UNIT.Text & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c9a770 @ 0x00c9a770]
select * from unitmst where ucase(name) = '${UCase(txt_Name.Text)}'   and Unit <> '${mRs!UNIT}';
-- VB6 Expression: "select * from unitmst " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and Unit <> '" & mRs!UNIT & "'"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d62bc0 @ 0x00d62bc0]
select * from AccMst order by Acc_code;
-- VB6 Expression: "select * from AccMst " & "order by Acc_code"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d62bc0 @ 0x00d62bc0]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d62e00 @ 0x00d62e00]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & "A000000000" & "'"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d62e00 @ 0x00d62e00]
[Recordset.Find] "acc_code = '${vVar_8c}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & vVar_8c & "'"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d62e00 @ 0x00d62e00]
[Recordset.Find] "parent_code = '${vVar_8c}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & vVar_8c & "'"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d642c0 @ 0x00d642c0]
delete from tmpmst;

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d642c0 @ 0x00d642c0]
select * from AccMst where LVL <= ${CStr(Me)} order by Acc_code;
-- VB6 Expression: "select * from AccMst " & "where LVL <= " & CStr(Me) & " " & "order by Acc_code"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d642c0 @ 0x00d642c0]
select * from tmpMst order by Acc_code;
-- VB6 Expression: "select * from tmpMst " & "order by Acc_code"

-- [Source: Forms/Masters/frmALU.frm :: Proc_00d642c0 @ 0x00d642c0]
select a.* from AccBom a, accmst b where a.compon_code = b.acc_code   and b.LVL <= ${CStr(Me)} order by Parent_code,compon_code;
-- VB6 Expression: "select a.* from AccBom a, accmst b " & "where a.compon_code = b.acc_code " & "  and b.LVL <= " & CStr(Me) & " " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from company where companyno = " & CStr("select * from company where companyno = ");
-- VB6 Expression: "select * from company " & "where companyno = " & CStr("select * from company " & "where companyno = ")

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from issuemst where ReceiptFin <> 'Y';
-- VB6 Expression: "select * from issuemst " & "where ReceiptFin <> 'Y' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from issuemst;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from accmst order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from billhist where bt = 'PU'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from billhist " & "where bt = 'PU' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from opbill where bt = 'PU'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from opbill " & "where bt = 'PU' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from billhist where adj_amt < tran_amt   and BT = 'PU';
-- VB6 Expression: "select * from billhist " & "where adj_amt < tran_amt " & "  and BT = 'PU'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from opbill;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from oppayhist where (bt = 'PA' or bt = 'DN')   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from oppayhist " & "where (bt = 'PA' or bt = 'DN') " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from inf where tran_amt > adj_amt   and (bt = 'PA' or bt = 'DN');
-- VB6 Expression: "select * from inf " & "where tran_amt > adj_amt " & "  and (bt = 'PA' or bt = 'DN') "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from oppayhist where bt = 'RE'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from oppayhist " & "where bt = 'RE' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from inf where tran_amt > adj_amt and bt = 'RE';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from oppayhist where total_amt > adj_amt and bt = 'RE';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from billhist where bt = 'JV'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from billhist " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from opbill where bt = 'JV'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from opbill " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
delete from oppayhist where bt = 'JV'   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from oppayhist " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from billhist where adj_amt < tran_amt   and BT = 'JV';
-- VB6 Expression: "select * from billhist " & "where adj_amt < tran_amt " & "  and BT = 'JV'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from payhist where total_amt > adj_amt   and bt = 'JV';
-- VB6 Expression: "select * from payhist " & "where total_amt > adj_amt " & "  and bt = 'JV'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from oppayhist;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from inf where bt = 'JV';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from PAYHIST where bt = 'JV';
-- VB6 Expression: "select * from PAYHIST " & "where bt = 'JV'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from BILLHIST where bt = 'JV';
-- VB6 Expression: "select * from BILLHIST " & "where bt = 'JV'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select eff.*,accm.Acc_Type from EFF as eff,accmst as accm where eff.bt = 'JV' and eff.acc_code = accm.acc_code;
-- VB6 Expression: "select eff.*,accm.Acc_Type from EFF as eff,accmst as accm " & "where eff.bt = 'JV' and eff.acc_code = accm.acc_code"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from INF where bt = 'JV';
-- VB6 Expression: "select * from INF " & "where bt = 'JV'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from billhist where adj_amt > 0 and tran_amt - adj_amt > 0   and bt <> 'PU' order by acc_code;
-- VB6 Expression: "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & "  and bt <> 'PU' " & "order by acc_code"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from billhist where adj_amt > 0 and tran_amt - adj_amt > 0   and bt <> 'SL' order by acc_code;
-- VB6 Expression: "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & "  and bt <> 'SL' " & "order by acc_code"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update inf set adj_amt = 0;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update billhist set adj_amt = 0;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update oppayhist set adj_amt = 0;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from payhist;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from effline where bankdate is null;
-- VB6 Expression: "select * from effline " & "where bankdate is null"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from opbank;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from addr;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from eff;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select sum(adj_amt) from payhist;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select sum(adj_amt) from;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
payhist where bt = ';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
where bt2 = ';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update  oppayhist set adj_amt = adj_amt +;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update  inf set adj_amt = adj_amt +;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
update  billhist set adj_amt = adj_amt +;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select acc_code2,tran_amt,dbcr from eff;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d84050 @ 0x00d84050]
select * from accmst order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d84050 @ 0x00d84050]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d84050 @ 0x00d84050]
select * from item;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
update accmst set op_bal = 0;
-- VB6 Expression: "update accmst " & "set op_bal = 0"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accmst order by lvl,acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accmst order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from control where prog_name = 'ACCMST';
-- VB6 Expression: "select * from control " & "where prog_name = 'ACCMST'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accbom where compon_code = '';
-- VB6 Expression: "select * from accbom " & "where compon_code = '" & "' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accmst where acc_code = '';
-- VB6 Expression: "select * from accmst " & "where acc_code = '" & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accmst where name = '';
-- VB6 Expression: "select * from accmst " & "where name = '" & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d870e0 @ 0x00d870e0]
select * from item;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from accmst order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
DELETE FROM tmpout;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from ldr1;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select a.*,b.name,b.acc_code from accbom a,accmst b where a.compon_code = b.acc_code   and b.grp_flag <> 'Y'   and (b.acc_type = '02' or b.acc_type = '52') where a.compon_code = b.acc_code   and b.grp_flag <> 'Y'   and (b.acc_type = '01' or b.acc_type = '51')   and b.sys_flag <> 'Y' order by b.name,parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name,b.acc_code " & "from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select a.*,b.name from billhist a, accmst b, ldr1 c, trantype d where a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and a.bt = d.bt   and a.tran_type = d.tran_type   and (d.bt = 'PU' or d.bt = 'CN' or d.bt = 'JV')   and adj_amt < tran_amt order by a.vchdate,a.vchno,a.bt,a.tran_type;
-- VB6 Expression: "select a.*,b.name " & "from billhist a, accmst b, ldr1 c, trantype d " & "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and (d.bt = 'PU' or d.bt = 'CN' or d.bt = 'JV') " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,a.bt,a.tran_type"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
${vVar_4c & vVar_48}where a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and a.bt = d.bt   and a.tran_type = d.tran_type   and (d.bt = 'SL' or d.bt = 'DN' or d.bt = 'JV')   and adj_amt < tran_amt order by a.vchdate,a.vchno,a.bt,a.tran_type;
-- VB6 Expression: vVar_4c & vVar_48 & "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & "  and (d.bt = 'SL' or d.bt = 'DN' or d.bt = 'JV') " & "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,a.bt,a.tran_type"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from tmpout order by acc_code,vchdate,vchno;
-- VB6 Expression: "select * from tmpout " & "order by acc_code,vchdate,vchno"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select sum(adj_amt + disc_amt) as AMT  from payhist where vchno = ''   and bt2 = '${vVar_ec}'   and tran_type = '${vVar_12c}';
-- VB6 Expression: "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & vVar_ec & "' " & "  and tran_type = '" & vVar_12c & "' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from payhist where vchno = ''   and bt2 = '${vVar_ec}'   and tran_type = '${vVar_12c}' order by our_vchno;
-- VB6 Expression: "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & vVar_ec & "' " & "  and tran_type = '" & vVar_12c & "' " & "order by our_vchno"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
${vVar_9c}'   and total_amt - adj_amt > 0;
-- VB6 Expression: vVar_9c & "' " & "  and total_amt - adj_amt > 0 "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
${vVar_9c}';
-- VB6 Expression: vVar_9c & "' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
vVar_18c;
-- VB6 Expression: vVar_18c

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
delete from billhist where acc_code = ''   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from billhist " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
delete from opbill where acc_code = ''   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from opbill " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
delete from oppayhist where acc_code = ''   and left(VchNo,2) = 'O-';
-- VB6 Expression: "delete from oppayhist " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select bt,tran_type,trim(mid(vchno,3,8)) as vchno,count(*) from tmpout where (grp_flag = 1 or grp_flag = 4) group by bt,tran_type,trim(mid(vchno,3,8)) having count(*) > 1;
-- VB6 Expression: "select bt,tran_type,trim(mid(vchno,3,8)) as vchno,count(*) " & "from tmpout " & "where (grp_flag = 1 or grp_flag = 4) " & "group by bt,tran_type,trim(mid(vchno,3,8)) " & "having count(*) > 1 "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select *  from tmpout where bt = '' and tran_type = 'Data Not Found In NEW : ${(-1 * ((-1 * 0) - 0))}' and trim(mid(vchno,3,8)) = '${Trim(0)}';
-- VB6 Expression: "select *  " & "from tmpout " & "where bt = '" & "' and tran_type = '" & "Data Not Found In NEW : " & (-1 * ((-1 * 0) - 0)) & "' and trim(mid(vchno,3,8)) = '" & Trim(0) & "' "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from billhist where left(VchNo,2) = 'O-';
-- VB6 Expression: "select * from billhist " & "where left(VchNo,2) = 'O-'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from opbill where left(VchNo,2) = 'O-';
-- VB6 Expression: "select * from opbill " & "where left(VchNo,2) = 'O-'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from tmpout where grp_flag = 1;
-- VB6 Expression: "select * from tmpout " & "where grp_flag = 1"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from oppayhist where left(VchNo,2) = 'O-';
-- VB6 Expression: "select * from oppayhist " & "where left(VchNo,2) = 'O-'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from payhist where left(VchNo,2) = 'O-';
-- VB6 Expression: "select * from payhist " & "where left(VchNo,2) = 'O-'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from tmpout where (grp_flag = 2);
-- VB6 Expression: "select * from tmpout " & "where (grp_flag = 2) "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from oppayhist where BT = ''   and id_no = 'O-${Right(0, 8)}';
-- VB6 Expression: "select * from oppayhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from payhist where BT = ''   and id_no = 'O-${Right(0, 8)}'   and BT2 = 'select *  from tmpout where bt = '' and tran_type = 'Data Not Found In NEW : ${(-1 * ((-1 * 0) - 0))}' and trim(mid(vchno,3,8)) = '${Trim(0)}' '   and vchno = '${Right(0, 8)}'   and tran_type = '${vVar_1dc}';
-- VB6 Expression: "select * from payhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "' " & "  and BT2 = '" & "select *  " & "from tmpout " & "where bt = '" & "' and tran_type = '" & "Data Not Found In NEW : " & (-1 * ((-1 * 0) - 0)) & "' and trim(mid(vchno,3,8)) = '" & Trim(0) & "' " & "' " & "  and vchno = '" & Right(0, 8) & "' " & "  and tran_type = '" & vVar_1dc & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from tmpout where bt = ''   and vchno = ''   and tran_type = 'select * from payhist where BT = ''   and id_no = 'O-${Right(0, 8)}'   and BT2 = '';
-- VB6 Expression: "select * from tmpout " & "where bt = '" & "' " & "  and vchno = '" & "' " & "  and tran_type = '" & "select * from payhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "' " & "  and BT2 = '" & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from tmpout where (grp_flag = 4);
-- VB6 Expression: "select * from tmpout " & "where (grp_flag = 4) "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
delete from ldr1;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from eff;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
where (bt = 'PA' or bt = 'DN' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00'));

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
where (bt = 'RE' or bt = 'CN' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00'));

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
order by vchdate,vchno,bt,tran_type;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select sum(adj_amt);

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
where our_vchno = ';

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d8b9a0 @ 0x00d8b9a0]
select * from effline;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da1a00 @ 0x00da1a00]
select * from priselist order by acc_code,itemcode,bt;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da1a00 @ 0x00da1a00]
select * from priselist order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da1a00 @ 0x00da1a00]
select * from priselist where acc_code = '${rs_18!acc_code}'   and bt = '${rs_18!bt}'   and itemcode = ${rs_18!itemcode};
-- VB6 Expression: "select * from priselist " & "where acc_code = '" & rs_18!acc_code & "' " & "  and bt = '" & rs_18!bt & "' " & "  and itemcode = " & rs_18!itemcode & " "

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da1a00 @ 0x00da1a00]
rs_18;
-- VB6 Expression: rs_18

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da30a0 @ 0x00da30a0]
select * from accmst order by lvl,acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da30a0 @ 0x00da30a0]
select * from accmst order by acc_code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da30a0 @ 0x00da30a0]
[Recordset.Find] "name = '${rs_18!Name}';
-- VB6 Expression: [Recordset.Find] "name = '" & rs_18!Name & "'"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00da30a0 @ 0x00da30a0]
select * from accbom where compon_code = '${rs_18!acc_code}';
-- VB6 Expression: "select * from accbom " & "where compon_code = '" & rs_18!acc_code & "'"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e27990 @ 0x00e27990]
[Recordset.Find] "name = '${ctl_310.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_310.Value & "'"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e28400 @ 0x00e28400]
select * from control;

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e28400 @ 0x00e28400]
select a.*,ucase(name) AS UNAME from Addons1 a order by addons;

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e28400 @ 0x00e28400]
[Recordset.Find] "uname = '${UCase(mRsAux!Name)}';
-- VB6 Expression: [Recordset.Find] "uname = '" & UCase(mRsAux!Name) & "'"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2ac10 @ 0x00e2ac10]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2ac10 @ 0x00e2ac10]
select * from Addons1 order by name;
-- VB6 Expression: "select * from Addons1 " & "order by name"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2bf50 @ 0x00e2bf50]
select * from Addons1 where ucase(name) = '${UCase(txt_Name.Text)}';
-- VB6 Expression: "select * from Addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2bf50 @ 0x00e2bf50]
select * from addons1 where ucase(name) = '${UCase(txt_Name.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2dca0 @ 0x00e2dca0]
select * from PTHL1 where addons = ${mRsAux!addons};
-- VB6 Expression: "select * from PTHL1 " & "where addons = " & mRsAux!addons & " "

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2e610 @ 0x00e2e610]
select * from addons1 where ucase(name) = '${UCase(txt_Name.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons1 " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef5a70 @ 0x00ef5a70]
[Recordset.Find] "name = '${ctl_340.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_340.Value & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef6400 @ 0x00ef6400]
[Recordset.Find] "acc_code = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef6a60 @ 0x00ef6a60]
[Recordset.Find] "acc_code = '${CrystalReport_34c.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_34c.Value & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef70c0 @ 0x00ef70c0]
select * from control;

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef70c0 @ 0x00ef70c0]
select a.*,ucase(name) AS UNAME from AddOns a order by AddOns;

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef70c0 @ 0x00ef70c0]
select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code;

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efc490 @ 0x00efc490]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efc490 @ 0x00efc490]
select * from Addons order by name;
-- VB6 Expression: "select * from Addons " & "order by name"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efc490 @ 0x00efc490]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efe7b0 @ 0x00efe7b0]
select * from Addons where ucase(name) = '${UCase(ctl_350.Text)}';
-- VB6 Expression: "select * from Addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efe7b0 @ 0x00efe7b0]
select * from addons where ucase(name) = '${UCase(ctl_350.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmAddon.frm :: Data_Assign @ 0x00f007e0]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00f02de0 @ 0x00f02de0]
select * from eff where acc_code = '${mRsAux!acc_code}'    or acc_code = '${mRsAux!acc_code_sl}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' "

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00f03380 @ 0x00f03380]
select * from eff where acc_code = '${ctl_350.Text}'    or acc_code = '${0!acc_code_sl}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & ctl_350.Text & "' " & "   or acc_code = '" & 0!acc_code_sl & "' "

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00f03ed0 @ 0x00f03ed0]
[Recordset.Find] "acc_code = '${CrystalReport1.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport1.Value & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00f03ed0 @ 0x00f03ed0]
[Recordset.Find] "acc_code = '${CrystalReport_34c.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & CrystalReport_34c.Value & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00f03ed0 @ 0x00f03ed0]
select * from addons where ucase(name) = '${UCase(ctl_350.Text)}'   and addons <> ${mRsAux!addons};
-- VB6 Expression: "select * from addons " & "where ucase(name) = '" & UCase(ctl_350.Text) & "' " & "  and addons <> " & mRsAux!addons

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f05cd0 @ 0x00f05cd0]
[Recordset.Find] "cat_desc = '${mshf_catno.Value}';
-- VB6 Expression: [Recordset.Find] "cat_desc = '" & mshf_catno.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f06320 @ 0x00f06320]
[Recordset.Find] "name = '${ctl_35c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_35c.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f06730 @ 0x00f06730]
[Recordset.Find] "hsn_code = '${txt_hsn_code.Value}';
-- VB6 Expression: [Recordset.Find] "hsn_code = '" & txt_hsn_code.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f07030 @ 0x00f07030]
[Recordset.Find] "acc_code = '${txt_acc_code.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & txt_acc_code.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f07490 @ 0x00f07490]
[Recordset.Find] "acc_code = '${mshf_acc_code_sl.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_acc_code_sl.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f07a80 @ 0x00f07a80]
[Recordset.Find] "unit = '${txt_unit_code.Value}';
-- VB6 Expression: [Recordset.Find] "unit = '" & txt_unit_code.Value & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
select * from control;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
select a.*,ucase(name) AS UNAME from item a order by itemcode;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
[Recordset.Filter] "prog_name = 'BARCODE';
-- VB6 Expression: [Recordset.Filter] "prog_name = 'BARCODE'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
update item set status = 1 where status is null;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from item order by name;
-- VB6 Expression: "select * from item " & "order by name"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from unitmst order by unit;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from taxmast order by hsn_code;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from catmast order by cat_desc;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select * from accmst where grp_flag <> 'Y'  order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y'  " & "order by name"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f12f80 @ 0x00f12f80]
select * from item where ucase(name) = '${UCase(txt_Name.Text)}'   and itemcode <> ${mRsAux!itemcode};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and itemcode <> " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f13a90 @ 0x00f13a90]
select * from item where itemcode = ${CStr(Val(0))};
-- VB6 Expression: "select * from item where itemcode = " & CStr(Val(0))

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f13a90 @ 0x00f13a90]
select max(itemcode) from item;

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f14470 @ 0x00f14470]
[Recordset.Find] "name = '${txt_Name.Text}';
-- VB6 Expression: [Recordset.Find] "name = '" & txt_Name.Text & "'"

-- [Source: Forms/Masters/frmImm.frm :: Data_Assign @ 0x00f16680]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Masters/frmImm.frm :: Data_Assign @ 0x00f16680]
[Recordset.Find] "catno =;
-- VB6 Expression: [Recordset.Find] "catno = "

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f1c010 @ 0x00f1c010]
select * from itemtrn where itemcode = ${mRsAux!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f1c460 @ 0x00f1c460]
select * from itemtrn where itemcode = ${mRsAux!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & mRsAux!itemcode

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f1ce20 @ 0x00f1ce20]
select * from item where ucase(name) = '${UCase(txt_Name.Text)}'    or itemcode = ${Val(mField_84)};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "   or itemcode = " & Val(mField_84)

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f1ce20 @ 0x00f1ce20]
select * from item where ucase(name) = '${UCase(vVar_30.Value)}'   and itemcode <> ${mRsAux!itemcode};
-- VB6 Expression: "select * from item " & "where ucase(name) = '" & UCase(vVar_30.Value) & "' " & "  and itemcode <> " & mRsAux!itemcode

-- [Source: Forms/Masters/frmSpm.frm :: Proc_0102c8c0 @ 0x0102c8c0]
MsgBox "Are You Sure To Delete Selected File ", 36, "Confirmation;
-- VB6 Expression: MsgBox "Are You Sure To Delete Selected File ", 36, "Confirmation"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010e9920 @ 0x010e9920]
[Recordset.Find] "name = '${dtp_Name.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & dtp_Name.Value & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010e9920 @ 0x010e9920]
select * from accgrp where acc_type = '${mField_64!acc_type}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & mField_64!acc_type & "' " & "order by name"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010e9920 @ 0x010e9920]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ea7c0 @ 0x010ea7c0]
[Recordset.Find] "name = '${CrystalReport_40c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_40c.Value & "' "

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select * from control;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select a.*,ucase(name) AS UNAME from AgentMst a order by AgentCode;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select a.*,ucase(name) AS UNAME from AccGrp a order by Grp_Code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010f7fb0 @ 0x010f7fb0]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010f7fb0 @ 0x010f7fb0]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010f7fb0 @ 0x010f7fb0]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
mField_b0;
-- VB6 Expression: mField_b0

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from AccMst order by acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from addr order by acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from Addr_ship order by acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from AccMst order by Acc_code;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
Select a.*, B.* from accmst a, accbom b  Where a.Acc_Code = b.Compon_Code  order by Acc_code;
-- VB6 Expression: "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  order by Acc_code "

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
Select a.*, B.* from accmst a, accbom b  Where a.Acc_Code = b.Compon_Code    and a.grp_flag = 'Y' order by Acc_code;
-- VB6 Expression: "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  " & "  and a.grp_flag = 'Y' " & "order by Acc_code "

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
Select a.*, B.* from accmst a, accbom b  Where a.Acc_Code = b.Compon_Code    and a.grp_flag <> 'Y' order by Acc_code;
-- VB6 Expression: "Select a.*, B.* from accmst a, accbom b " & " Where a.Acc_Code = b.Compon_Code  " & "  and a.grp_flag <> 'Y' " & "order by Acc_code "

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from AccBom order by Parent_code,compon_code;
-- VB6 Expression: "select * from AccBom " & "order by Parent_code,compon_code"

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from Acc_type Order By Acc_type;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from AccGrp Order By Name;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from item;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select * from addons;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select acc_code from eff;

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end)),       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & "from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01105530 @ 0x01105530]
[Recordset.Find] "name = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "name = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01106c40 @ 0x01106c40]
[Recordset.Find] "acc_code = '${Trim(0)}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & Trim(0) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_011075c0 @ 0x011075c0]
select Name from accmst where ucase(name) like '%${UCase(cbo_acc_code)}%';
-- VB6 Expression: "select Name from accmst " & "where ucase(name) like '%" & UCase(cbo_acc_code) & "%'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01107c30 @ 0x01107c30]
select * from accmst where ucase(name) = '${UCase(cbo_acc_code)}'   and acc_code <> '${vVar_a8}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_acc_code) & "' " & "  and acc_code <> '" & vVar_a8 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01107c30 @ 0x01107c30]
${vVar_48}where upper(name) = '${UCase(cbo_acc_code)}'   and acc_code <> '${vVar_a8}';
-- VB6 Expression: vVar_48 & "where upper(name) = '" & UCase(cbo_acc_code) & "' " & "  and acc_code <> '" & vVar_a8 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01109d50 @ 0x01109d50]
select * from addr where acc_code = '${(-1 * 0)}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & (-1 * 0) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01109d50 @ 0x01109d50]
select * from addr_ship where acc_code = '${(-1 * 0)}';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & (-1 * 0) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01109d50 @ 0x01109d50]
[Recordset.Find] "Acc_code = '${mField_f0}';
-- VB6 Expression: [Recordset.Find] "Acc_code = '" & mField_f0 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
select * from addr where acc_code = '${vVar_40}';
-- VB6 Expression: "select * from addr " & "where acc_code = '" & vVar_40 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
mField_b0;
-- VB6 Expression: mField_b0

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
select * from addr_ship where acc_code = '${vVar_40}';
-- VB6 Expression: "select * from addr_ship " & "where acc_code = '" & vVar_40 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
[Recordset.Find] "acc_type = '${prg_3e4}';
-- VB6 Expression: [Recordset.Find] "acc_type = '" & prg_3e4 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
select * from accgrp where acc_type = '${prg_3e4}' order by name;
-- VB6 Expression: "select * from accgrp " & "where acc_type = '" & prg_3e4 & "' " & "order by name"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
[Recordset.Find] "grp_code = '${prg_3e4}';
-- VB6 Expression: [Recordset.Find] "grp_code = '" & prg_3e4 & "' "

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
select * from AgentMst order by name;
-- VB6 Expression: "select * from AgentMst " & "order by name"

-- [Source: Forms/Masters/frmMasterCom.frm :: Data_Assign @ 0x01113fe0]
[Recordset.Find] "AgentCode = ${CStr(Val(prg_3e4))};
-- VB6 Expression: [Recordset.Find] "AgentCode = " & CStr(Val(prg_3e4))

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_0111e630 @ 0x0111e630]
[Recordset.Find] "acc_code_sl = '${mRsCheck!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code_sl = '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_0111e630 @ 0x0111e630]
Please First Select Group;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_011228f0 @ 0x011228f0]
select * from eff where acc_code = '${mField_c8}';
-- VB6 Expression: "select * from eff " & "where acc_code = '" & mField_c8 & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_011228f0 @ 0x011228f0]
You Can't Delete System Group;

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
select * from accmst where ucase(name) = '${UCase(cbo_acc_code)}';
-- VB6 Expression: "select * from accmst " & "where ucase(name) = '" & UCase(cbo_acc_code) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
${vVar_74}where upper(name) = '${UCase(cbo_acc_code)}';
-- VB6 Expression: vVar_74 & "where upper(name) = '" & UCase(cbo_acc_code) & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
[Recordset.Find] "parent_code = '${mField_bc}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & mField_bc & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
[Recordset.Find] "name = '${cbo_acc_code.Text}';
-- VB6 Expression: [Recordset.Find] "name = '" & cbo_acc_code.Text & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
${mRsCheck!acc_code}where upper(name) = '${UCase(cbo_acc_code)}'   and acc_code <> '${mRsCheck!acc_code}';
-- VB6 Expression: mRsCheck!acc_code & "where upper(name) = '" & UCase(cbo_acc_code) & "' " & "  and acc_code <> '" & mRsCheck!acc_code & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select sum(iif(op_dbcr = 'D',op_bal,0)),sum(iif(op_dbcr = 'C',op_bal,0)) from accmst " & "where grp_flag <> 'Y'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_01124b70 @ 0x01124b70]
select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end)),       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) from accmst where grp_flag <> 'Y';
-- VB6 Expression: "select debit = sum(convert(float, case op_dbcr when 'D' then op_bal else 0 end))," & "       credit = sum(convert(float, case op_dbcr when 'C' then op_bal else 0 end)) " & "from accmst " & "where grp_flag <> 'Y' "

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
select * from accbom a, accmst b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
where acc_code = compon_code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
select * from accbom;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
where compon_code = ';

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ce20 @ 0x0112ce20]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ed90 @ 0x0112ed90]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_0112ed90 @ 0x0112ed90]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_011309c0 @ 0x011309c0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_011309c0 @ 0x011309c0]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_011309c0 @ 0x011309c0]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_011309c0 @ 0x011309c0]
order by Acc_code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_01131430 @ 0x01131430]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_01131430 @ 0x01131430]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_01132e20 @ 0x01132e20]
Select a.*, B.* from accmst a, accbom b;

-- [Source: Forms/Masters/FrmMstInqNew.frm :: Proc_01132e20 @ 0x01132e20]
Where a.Acc_Code = b.Compon_Code;

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113acc0 @ 0x0113acc0]
[Recordset.Find] "Name = '${cbo_348.Value}';
-- VB6 Expression: [Recordset.Find] "Name = '" & cbo_348.Value & "'"

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113b2d0 @ 0x0113b2d0]
select * from control;

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113b2d0 @ 0x0113b2d0]
select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode;

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113e640 @ 0x0113e640]
select * from Control;

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113e640 @ 0x0113e640]
select * from AgentMst order by AgentCode;

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113f7e0 @ 0x0113f7e0]
select * from AgentMst where Name = '${Trim(cbo_Name)}'   and AgentCode <> ${mRs!agentcode};
-- VB6 Expression: "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & "' " & "  and AgentCode <> " & mRs!agentcode

-- [Source: Forms/Masters/frmAgent.frm :: Proc_01142040 @ 0x01142040]
[Recordset.Find] "Prog_Name = 'AgentCode';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "AgentCode" & "'"

-- [Source: Forms/Masters/frmAgent.frm :: Proc_011425a0 @ 0x011425a0]
select id_no from pth where agentcode = ${mRs!agentcode};
-- VB6 Expression: "select id_no from pth " & "where agentcode = " & mRs!agentcode

-- [Source: Forms/Masters/frmAgent.frm :: Proc_01142d20 @ 0x01142d20]
select * from AgentMst where AgentCode = ${cbo_agentcode.Text};
-- VB6 Expression: "select * from AgentMst where AgentCode = " & cbo_agentcode.Text

-- [Source: Forms/Masters/frmAgent.frm :: Proc_01142d20 @ 0x01142d20]
select * from AgentMst where Name = '${cbo_Name.Text}';
-- VB6 Expression: "select * from AgentMst where Name = '" & cbo_Name.Text & "'"

-- [Source: Forms/Masters/frmAgent.frm :: Proc_01142d20 @ 0x01142d20]
select * from AgentMst where Name = '${Trim(cbo_Name)}'   and AgentCode <> ${mRs!agentcode};
-- VB6 Expression: "select * from AgentMst " & "where Name = '" & Trim(cbo_Name) & "' " & "  and AgentCode <> " & mRs!agentcode

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select * from control;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from agentmst a order by agentcode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from Transport a order by Transportcode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(taxcode) AS UNAME from TaxCode a order by taxcode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from Addons1 a order by addons;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from accmst a order by acc_code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select * from accbom order by compon_code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select * from addr order by Acc_Code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select * from addr_ship order by Acc_Code;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from AddOns a order by AddOns;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select a.*,ucase(name) AS UNAME from item a order by itemcode;

-- [Source: Forms/Masters/frmMstTrn.frm :: Proc_0115e230 @ 0x0115e230]
select * from control order by prog_name;

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a4f50 @ 0x012a4f50]
[Recordset.Find] "iSize = '${ctl_31c.Value}';
-- VB6 Expression: [Recordset.Find] "iSize = '" & ctl_31c.Value & "'"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a5880 @ 0x012a5880]
[Recordset.Find] "comp_name = '';
-- VB6 Expression: [Recordset.Find] "comp_name = '" & "'"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a5880 @ 0x012a5880]
select a.*,ucase(isize) AS UNAME from sizemst a order by sizemst;

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a5880 @ 0x012a5880]
[Recordset.Find] "UNAME = '${UCase(mRsTemp!isize)}';
-- VB6 Expression: [Recordset.Find] "UNAME = '" & UCase(mRsTemp!isize) & "'"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a7650 @ 0x012a7650]
select * from sizemst order by isize,idesc;
-- VB6 Expression: "select * from sizemst " & "order by isize,idesc"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a87e0 @ 0x012a87e0]
select * from sizemst where UCASE(isize) = '${UCase(txt_isize.Text)}' and  ucase(idesc) = '${UCase(txt_idesc.Text)}';
-- VB6 Expression: "select * from sizemst " & "where UCASE(isize) = '" & UCase(txt_isize.Text) & "' and  ucase(idesc) = '" & UCase(txt_idesc.Text) & "'"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012aa380 @ 0x012aa380]
select * from ptl where remark1 = '${txt_isize.Text}'   and remark2 = '${txt_idesc.Text}';
-- VB6 Expression: "select * from ptl " & "where remark1 = '" & txt_isize.Text & "' " & "  and remark2 = '" & txt_idesc.Text & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320570 @ 0x01320570]
[Recordset.Find] "name = '${ctl_31c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_31c.Value & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320ea0 @ 0x01320ea0]
[Recordset.Find] "comp_name = '';
-- VB6 Expression: [Recordset.Find] "comp_name = '" & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320ea0 @ 0x01320ea0]
select a.*,ucase(taxcode) AS UNAME from TaxCode a order by taxcode;

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320ea0 @ 0x01320ea0]
[Recordset.Find] "UNAME = '${UCase(mRsTemp!taxcode)}';
-- VB6 Expression: [Recordset.Find] "UNAME = '" & UCase(mRsTemp!taxcode) & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01322c70 @ 0x01322c70]
select * from TaxCode order by name;
-- VB6 Expression: "select * from TaxCode " & "order by name"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01323e00 @ 0x01323e00]
select * from TaxCode where ucase(TaxCode) = '${UCase(txt_taxcode.Text)}';
-- VB6 Expression: "select * from TaxCode " & "where ucase(TaxCode) = '" & UCase(txt_taxcode.Text) & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01324620 @ 0x01324620]
select * from TaxCode where ucase(name) = '${UCase(txt_Name.Text)}'   and TaxCode <> '${mRs!taxcode}';
-- VB6 Expression: "select * from TaxCode " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and TaxCode <> '" & mRs!taxcode & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01325f30 @ 0x01325f30]
select * from inf where TaxCode = '${txt_taxcode.Text}';
-- VB6 Expression: "select * from inf " & "where TaxCode = '" & txt_taxcode.Text & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_013269c0 @ 0x013269c0]
select * from TaxCode where ucase(name) = '${UCase(txt_Name.Text)}'   and TaxCode <> '${mRs!taxcode}';
-- VB6 Expression: "select * from TaxCode " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and TaxCode <> '" & mRs!taxcode & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01361200 @ 0x01361200]
Please Select Party Name;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from addr;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from statecodemst;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from control;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
[Recordset.Find] "prog_name = 'VAT${mField_30c}';
-- VB6 Expression: [Recordset.Find] "prog_name = 'VAT" & mField_30c & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from addons order by disp_sr,name;
-- VB6 Expression: "select * from addons " & "order by disp_sr,name"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from taxcode order by name;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
0;
-- VB6 Expression: 0

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01362d50 @ 0x01362d50]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01368130 @ 0x01368130]
[Recordset.Find] "prog_name = 'VAT${mField_30c}';
-- VB6 Expression: [Recordset.Find] "prog_name = 'VAT" & mField_30c & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01368a80 @ 0x01368a80]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01368a80 @ 0x01368a80]
Select * from trantype order by bt,name;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01368a80 @ 0x01368a80]
Select * from trantype where bt = 'DN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0136ba80 @ 0x0136ba80]
Select * from accmst where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04')   and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0136c1e0 @ 0x0136c1e0]
select a.*,b.name,c.name as TNAME from QuerAddonPthlPTHCrossTab a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name,c.name as TNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0136c1e0 @ 0x0136c1e0]
select a.*,b.name from ptl a, item b where a.bt = '${lvw_320!acc_code}'   and a.tran_type = '${rs_dc!Name}'   and a.vchno = 'yyyymmdd'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & lvw_320!acc_code & "' " & "  and a.tran_type = '" & rs_dc!Name & "' " & "  and a.vchno = '" & "yyyymmdd" & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0136c1e0 @ 0x0136c1e0]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX')   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name = 'CST' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
[Recordset.Filter] "bt = '${rs_140!bt}' and vchno = '${rs_140!VchNo}' and tran_type = '${rs_140!tran_type}' and (name = 'ADDVAT' or name = 'ADDTAX');
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & "tran_type = '" & rs_140!tran_type & "' and " & "(name = 'ADDVAT' or name = 'ADDTAX')"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
[Recordset.Filter] "bt = '${rs_140!bt}' and vchno = '${rs_140!VchNo}' and tran_type = '${rs_140!tran_type}' and name <> 'ADDVAT' and name <> 'ADDTAX';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & "tran_type = '" & rs_140!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
[Recordset.Filter] "bt = '${rs_140!bt}' and vchno = '${rs_140!VchNo}' and tran_type = '${rs_140!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_140!bt & "' and " & "vchno = '" & rs_140!VchNo & "' and " & "tran_type = '" & rs_140!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
select a.*,b.name from ptl a, item b where a.bt = '${rs_140!bt}'   and a.tran_type = '${rs_140!tran_type}'   and a.vchno = '${rs_140!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_140!bt & "' " & "  and a.tran_type = '" & rs_140!tran_type & "' " & "  and a.vchno = '" & rs_140!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01373020 @ 0x01373020]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
select * from taxcode;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME from PTH a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80});
-- VB6 Expression: "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
${Trim(mField_80)} " & Format(ctl_350.Value, "yyyymmdd") & " select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME from PTH a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and ' ';
-- VB6 Expression: Trim(mField_80) & " " & Format(ctl_350.Value, "yyyymmdd") & " " & "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & "'" & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
Date      BILL-NO   Party Name                     ${Trim(mField_80)} " & Format(ctl_350.Value, "yyyymmdd") & " select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME from PTH a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and ' '    NET AMT;
-- VB6 Expression: "Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & Format(ctl_350.Value, "yyyymmdd") & " " & "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & "'" & " " & "   NET AMT"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
UCase("Date      BILL-NO   Party Name                     ${Trim(mField_80)} " & Format(ctl_350.Value, "yyyymmdd") & " select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME from PTH a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and ' '    NET AMT");
-- VB6 Expression: UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & Format(ctl_350.Value, "yyyymmdd") & " " & "select distinct a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME,c.name as TNAME " & "from PTH a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Value, "yyyymmdd") & "' and '" & " " & "'" & " " & "   NET AMT")

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
select a.*,b.name from ptl a, item b where a.bt = '${rs_188!bt}'   and a.tran_type = '${rs_188!tran_type}'   and a.vchno = '${rs_188!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_188!bt & "' " & "  and a.tran_type = '" & rs_188!tran_type & "' " & "  and a.vchno = '" & rs_188!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0137bcd0 @ 0x0137bcd0]
select distinct c.name as TNAME,a.vchno,a.vchdate,a.bt,a.tran_type,a.acc_code,a.refno,a.refdate,a.tax_inv_no,a.tax_inv_date,a.taxcode,a.netamt,b.name as PNAME;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
[Recordset.Find] "taxcode = '${rs_174!taxcode}';
-- VB6 Expression: [Recordset.Find] "taxcode = '" & rs_174!taxcode & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
[Recordset.Filter] "bt = '${rs_174!bt}' and vchno = '${rs_174!VchNo}' and tran_type = '${rs_174!tran_type}' and (name = 'ADDVAT');
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & "tran_type = '" & rs_174!tran_type & "' and " & "(name = 'ADDVAT')"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
[Recordset.Filter] "bt = '${rs_174!bt}' and vchno = '${rs_174!VchNo}' and tran_type = '${rs_174!tran_type}' and name = 'GVAT';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & "tran_type = '" & rs_174!tran_type & "' and " & "name = 'GVAT'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
[Recordset.Filter] "bt = '${rs_174!bt}' and vchno = '${rs_174!VchNo}' and tran_type = '${rs_174!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_174!bt & "' and " & "vchno = '" & rs_174!VchNo & "' and " & "tran_type = '" & rs_174!tran_type & "' "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
select a.*,b.name from ptl a, item b where a.bt = '${rs_174!bt}'   and a.tran_type = '${rs_174!tran_type}'   and a.vchno = '${rs_174!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_174!bt & "' " & "  and a.tran_type = '" & rs_174!tran_type & "' " & "  and a.vchno = '" & rs_174!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_01388490 @ 0x01388490]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0)   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0) " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
[Recordset.Filter] "bt = '${rs_128!bt}' and vchno = '${rs_128!VchNo}' and tran_type = '${rs_128!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_128!bt & "' and " & "vchno = '" & rs_128!VchNo & "' and " & "tran_type = '" & rs_128!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
[Recordset.Find] "acc_code = '${rs_128!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & rs_128!acc_code & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
select a.*,b.name from ptl a, item b where a.bt = '${rs_128!bt}'   and a.tran_type = '${rs_128!tran_type}'   and a.vchno = '${rs_128!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_128!bt & "' " & "  and a.tran_type = '" & rs_128!tran_type & "' " & "  and a.vchno = '" & rs_128!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013928c0 @ 0x013928c0]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX')   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX') " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' ';
-- VB6 Expression: Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
Date      BILL-NO   Party Name                     ${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' '    NET AMT;
-- VB6 Expression: "Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "   NET AMT"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
UCase("Date      BILL-NO   Party Name                     ${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' '    NET AMT");
-- VB6 Expression: UCase("Date      BILL-NO   Party Name                     " & Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "   NET AMT")

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
[Recordset.Find] "taxcode = '${rs_250!taxcode}';
-- VB6 Expression: [Recordset.Find] "taxcode = '" & rs_250!taxcode & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
[Recordset.Filter] "bt = '${rs_250!bt}' and vchno = '${rs_250!VchNo}' and tran_type = '${rs_250!tran_type}' and name = 'ADDVAT';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & "tran_type = '" & rs_250!tran_type & "' and " & "name = 'ADDVAT'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
[Recordset.Filter] "bt = '${rs_250!bt}' and vchno = '${rs_250!VchNo}' and tran_type = '${rs_250!tran_type}' and name <> 'ADDVAT' and name <> 'ADDTAX';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & "tran_type = '" & rs_250!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
[Recordset.Filter] "bt = '${rs_250!bt}' and vchno = '${rs_250!VchNo}' and tran_type = '${rs_250!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_250!bt & "' and " & "vchno = '" & rs_250!VchNo & "' and " & "tran_type = '" & rs_250!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
[Recordset.Find] "acc_code = '${rs_250!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & rs_250!acc_code & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
select a.*,b.name from ptl a, item b where a.bt = '${rs_250!bt}'   and a.tran_type = '${rs_250!tran_type}'   and a.vchno = '${rs_250!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_250!bt & "' " & "  and a.tran_type = '" & rs_250!tran_type & "' " & "  and a.vchno = '" & rs_250!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_0139b230 @ 0x0139b230]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name = 'ADDVAT' or a.name = 'ADDTAX' or a.name = 'CST')  " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
[Recordset.Find] "taxcode = '${rs_190!taxcode}';
-- VB6 Expression: [Recordset.Find] "taxcode = '" & rs_190!taxcode & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
[Recordset.Filter] "bt = '${rs_190!bt}' and vchno = '${rs_190!VchNo}' and tran_type = '${rs_190!tran_type}' and (name = 'ADDVAT');
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'ADDVAT')"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
[Recordset.Filter] "bt = '${rs_190!bt}' and vchno = '${rs_190!VchNo}' and tran_type = '${rs_190!tran_type}' and (name = 'CST');
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & "tran_type = '" & rs_190!tran_type & "' and " & "(name = 'CST')"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
[Recordset.Filter] "bt = '${rs_190!bt}' and vchno = '${rs_190!VchNo}' and tran_type = '${rs_190!tran_type}' and name = 'GVAT';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & "tran_type = '" & rs_190!tran_type & "' and " & "name = 'GVAT'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
[Recordset.Filter] "bt = '${rs_190!bt}' and vchno = '${rs_190!VchNo}' and tran_type = '${rs_190!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_190!bt & "' and " & "vchno = '" & rs_190!VchNo & "' and " & "tran_type = '" & rs_190!tran_type & "' "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
select a.*,b.name from ptl a, item b where a.bt = '${rs_190!bt}'   and a.tran_type = '${rs_190!tran_type}'   and a.vchno = '${rs_190!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_190!bt & "' " & "  and a.tran_type = '" & rs_190!tran_type & "' " & "  and a.vchno = '" & rs_190!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013aa600 @ 0x013aa600]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
select a.*,b.name as PNAME from QueryAddonPthlPTH a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST')   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QueryAddonPthlPTH a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and (a.name = 'GVAT' or a.name is null or trim(a.name) = '' or a.addons_addons = 0 or a.name = 'ADDVAT' or a.name = 'ADDTAX'  or a.name = 'CST' or a.name = 'SGST' or a.name = 'CGST' or a.name = 'IGST') " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' ' ' 00.00;
-- VB6 Expression: Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "'" & " " & "00.00" & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
Date     BILL-NO Party Name                ${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' ' ' 00.00    NET AMT;
-- VB6 Expression: "Date     BILL-NO Party Name                " & Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "'" & " " & "00.00" & " " & "   NET AMT"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
UCase("Date     BILL-NO Party Name                ${Trim(mField_80)} " & Format(ctl_350.Text, "yyyymmdd") & " select c.*,b.cat_desc from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and ' ' ' 00.00    NET AMT");
-- VB6 Expression: UCase("Date     BILL-NO Party Name                " & Trim(mField_80) & " " & Format(ctl_350.Text, "yyyymmdd") & " " & "select c.*,b.cat_desc " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & " " & "'" & " " & "'" & " " & "00.00" & " " & "   NET AMT")

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Find] "taxcode = '${rs_280!taxcode}';
-- VB6 Expression: [Recordset.Find] "taxcode = '" & rs_280!taxcode & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Filter] "bt = '${rs_280!bt}' and vchno = '${rs_280!VchNo}' and tran_type = '${rs_280!tran_type}' and name = 'ADDVAT';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & rs_280!tran_type & "' and " & "name = 'ADDVAT'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Filter] "bt = '${rs_280!bt}' and vchno = '${rs_280!VchNo}' and tran_type = '${rs_280!tran_type}' and name <> 'ADDVAT' and name <> 'ADDTAX' and name <> 'CST';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & rs_280!tran_type & "' and " & "name <> 'ADDVAT' and name <> 'ADDTAX' and name <> 'CST'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Filter] "bt = '${rs_280!bt}' and vchno = '${rs_280!VchNo}' and tran_type = '${rs_280!tran_type}' and (name = 'CST');
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & rs_280!tran_type & "' and " & "(name = 'CST')"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Filter] "bt = '${rs_280!bt}' and vchno = '${rs_280!VchNo}' and tran_type = '${rs_280!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_280!bt & "' and " & "vchno = '" & rs_280!VchNo & "' and " & "tran_type = '" & rs_280!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
[Recordset.Find] "acc_code = '${rs_280!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & rs_280!acc_code & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
select a.*,b.name from ptl a, item b where a.bt = '${rs_280!bt}'   and a.tran_type = '${rs_280!tran_type}'   and a.vchno = '${rs_280!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_280!bt & "' " & "  and a.tran_type = '" & rs_280!tran_type & "' " & "  and a.vchno = '" & rs_280!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013b5d90 @ 0x013b5d90]
order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
delete from tmpcolreg;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select * from tmpcolreg;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
delete from tmp_hsn;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab_Per a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name,b.hsn_code from ptl a, item b where a.bt = '${ctl_360.WindowTitle}'   and a.tran_type = 'state_code = '${Left(ctl_360.WindowTitle, 2)}''   and a.vchno = 'bt = '${ctl_360}' and vchno = '" & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & "' and tran_type = ''   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where a.bt = '" & ctl_360.WindowTitle & "' " & "  and a.tran_type = '" & "state_code = '" & Left(ctl_360.WindowTitle, 2) & "'" & "' " & "  and a.vchno = '" & "bt = '" & ctl_360 & "' and " & "vchno = '" & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & "' and " & "tran_type = '" & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select * from tmp_hsn where hsn_no = '${ctl_360.WindowTitle}';
-- VB6 Expression: "select * from tmp_hsn " & "where hsn_no = '" & ctl_360.WindowTitle & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select a.*,b.name from ptl a, item b where a.bt = '${ctl_360.WindowTitle}'   and a.tran_type = '${(Val(ctl_360.WindowTitle) + ((Val(ctl_360.WindowTitle) + (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle)) * (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle)))}'   and a.vchno = 'bt = '${ctl_360}' and vchno = '" & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & "' and tran_type = ''   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & ctl_360.WindowTitle & "' " & "  and a.tran_type = '" & (Val(ctl_360.WindowTitle) + ((Val(ctl_360.WindowTitle) + (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle)) * (0x52bacc = ctl_360.WindowTitle * ctl_360.WindowTitle))) & "' " & "  and a.vchno = '" & "bt = '" & ctl_360 & "' and " & "vchno = '" & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & " " & UCase("          TYPE                                     TAXABLE.AMT SGST %   SGST AMT CGST %   CGST AMT IGST %   IGST AMT   BILL Amt") & "' and " & "tran_type = '" & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
select * from tmp_hsn order by hsn_no;
-- VB6 Expression: "select * from tmp_hsn " & "order by hsn_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013caf50 @ 0x013caf50]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
delete from tmp_hsn;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab a, accmst b where a.bt = '${mField_30c}'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code  order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab_Per a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab_Per a, accmst b where a.bt = '${mField_30c}'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code  order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno "

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
[Recordset.Filter] "bt = '${rs_154!bt}' and vchno = '${rs_154!VchNo}' and tran_type = '${rs_154!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_154!bt & "' and " & "vchno = '" & rs_154!VchNo & "' and " & "tran_type = '" & rs_154!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013e2990 @ 0x013e2990]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
delete from tmp_hsn;

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select * from company where common_master = True order by companyno;
-- VB6 Expression: "select * from company " & "where common_master = True " & "order by companyno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select a.*,b.name as PNAME ,c.name as TNAME from pth a, accmst b,trantype c where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.taxcode in (${mField_80}) order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME ,c.name as TNAME " & "from pth a, accmst b,trantype c " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.refdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.taxcode in (" & mField_80 & ") " & "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select a.*,b.name as PNAME from QuerAddonPthlPTHCrossTab_Per a, accmst b where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.acc_code = b.acc_code    and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select a.*,b.name as PNAME " & "from QuerAddonPthlPTHCrossTab_Per a, accmst b " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.acc_code = b.acc_code " & " " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select c.*,b.cat_desc  from pth a, catmast b, ptl c, item d where a.bt = '${mField_30c}'   and a.Tran_Type in (${mField_84}) and a.acc_code in (${gVar_18935b4})   and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.vchno = c.vchno   and d.itemcode = c.itemcode    and b.catno = d.catno   and a.taxcode in (${mField_80}) order by format(a.vchdate,'yyyymmdd'),a.vchno;
-- VB6 Expression: "select c.*,b.cat_desc  " & "from pth a, catmast b, ptl c, item d " & "where a.bt = '" & mField_30c & "' " & "  and a.Tran_Type in (" & mField_84 & ") and a.acc_code in (" & gVar_18935b4 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_350.Text, "yyyymmdd") & "' and '" & Format(ctl_34c.Text, "yyyymmdd") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.vchno = c.vchno " & "  and d.itemcode = c.itemcode  " & "  and b.catno = d.catno " & "  and a.taxcode in (" & mField_80 & ") " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
[Recordset.Filter] "bt = '${rs_1b4!bt}' and vchno = '${rs_1b4!VchNo}' and tran_type = '${rs_1b4!tran_type}';
-- VB6 Expression: [Recordset.Filter] "bt = '" & rs_1b4!bt & "' and " & "vchno = '" & rs_1b4!VchNo & "' and " & "tran_type = '" & rs_1b4!tran_type & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select a.*,b.name,b.hsn_code from ptl a, item b where a.bt = '${rs_1b4!bt}'   and a.tran_type = '${rs_1b4!tran_type}'   and a.vchno = '${rs_1b4!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & "' " & "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select * from tmp_hsn where hsn_no = '${rs_1b4!hsn_code}';
-- VB6 Expression: "select * from tmp_hsn " & "where hsn_no = '" & rs_1b4!hsn_code & "'"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select a.*,b.name from ptl a, item b where a.bt = '${rs_1b4!bt}'   and a.tran_type = '${rs_1b4!tran_type}'   and a.vchno = '${rs_1b4!VchNo}'   and a.itemcode = b.itemcode order by a.line_no;
-- VB6 Expression: "select a.*,b.name " & "from ptl a, item b " & "where a.bt = '" & rs_1b4!bt & "' " & "  and a.tran_type = '" & rs_1b4!tran_type & "' " & "  and a.vchno = '" & rs_1b4!VchNo & "' " & "  and a.itemcode = b.itemcode " & "order by a.line_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select * from tmp_hsn order by hsn_no;
-- VB6 Expression: "select * from tmp_hsn " & "order by hsn_no"

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.vchno;

-- [Source: Forms/Masters/FrmCateItm.frm :: Proc_013ff170 @ 0x013ff170]
select  Cat_Desc from catmast order by Cat_Desc;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update inf set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update billhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update oppayhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
select * from payhist;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update  oppayhist set adj_amt = adj_amt +  where bt = '${vVar_9c}'   and tran_type = '${vVar_dc}'   and vchno = '${vVar_11c}';
-- VB6 Expression: "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' "

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update  inf set adj_amt = adj_amt +  where bt = '${vVar_9c}'   and tran_type = '${vVar_dc}'   and vchno = '${vVar_11c}';
-- VB6 Expression: "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' "

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00735400 @ 0x00735400]
update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '${vVar_9c}' '   and tran_type = 'update  inf set adj_amt = adj_amt +  where bt = '${vVar_9c}'   and tran_type = '${vVar_dc}' '   and vchno = 'update  inf set adj_amt = adj_amt +  where bt = '${vVar_9c}'   and tran_type = '${vVar_dc}'   and vchno = '${vVar_11c}' ';
-- VB6 Expression: "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & "  and tran_type = '" & vVar_dc & "' " & "' " & "  and vchno = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' " & "' "

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00736860 @ 0x00736860]
select * from inf where (bt = 'JV' or bt = 'CB')   and (acc_code is null OR LEN(TRIM(acc_code))  = 0);
-- VB6 Expression: "select * from inf " & "where (bt = 'JV' or bt = 'CB') " & "  and (acc_code is null OR LEN(TRIM(acc_code))  = 0) "

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00736860 @ 0x00736860]
select * from eff where bt = '${rs_24!bt}'   and tran_type = '${rs_24!tran_type}'   and vchno = '${rs_24!VchNo}' Order by tran_amt;
-- VB6 Expression: "select * from eff " & "where bt = '" & rs_24!bt & "' " & "  and tran_type = '" & rs_24!tran_type & "' " & "  and vchno = '" & rs_24!VchNo & "' " & "Order by tran_amt"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00736860 @ 0x00736860]
rs_24;
-- VB6 Expression: rs_24

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00737270 @ 0x00737270]
select * from payhist where left(our_vchno,2) = 'O-';
-- VB6 Expression: "select * from payhist " & "where left(our_vchno,2) = 'O-'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00737270 @ 0x00737270]
select * from oppayhist where bt = '${vVar_40}'   and vchno = '${vVar_90}'   and tran_type = '${vVar_d0}';
-- VB6 Expression: "select * from oppayhist " & "where bt = '" & vVar_40 & "' " & "  and vchno = '" & vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from item;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from control;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from inf where bt = 'PU'   and id_no < '9000000000' order by vchdate,bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and id_no < '9000000000' " & "order by vchdate,bt,tran_type,vchno"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from eff where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from PTH where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from PTL where bt = 'PU' order by id_no,vchno,line_no;
-- VB6 Expression: "Select * from PTL " & "where bt = 'PU' " & "order by id_no,vchno,line_no"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from trantype where bt = 'PU'   and tran_type = '${Trim(0)}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(0) & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from receiptmst order by receiptdocdate,receiptdocno;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from receiptdet where receiptdocno = '" & Format((0 + 1), "0000000000") & "' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & Format((0 + 1), "0000000000") & "' " & "order by line_no"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from IssueMst where issuedocno = " & Format((0 + 1), "0000000000");
-- VB6 Expression: "select * from IssueMst " & "where issuedocno = " & Format((0 + 1), "0000000000")

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from itemtrn where bt = '" & Format((0 + 1), "0000000000") & "'   and tran_type = '${vVar_bc}'   and doc_no = '${vVar_fc}'   and ItemCode = ${vVar_13c};
-- VB6 Expression: "select * from itemtrn " & "where bt = '" & Format((0 + 1), "0000000000") & "' " & "  and tran_type = '" & vVar_bc & "' " & "  and doc_no = '" & vVar_fc & "' " & "  and ItemCode = " & vVar_13c

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from billhist where bt = 'PU'   and tran_type = '${Trim(0)}'   and vchno = '${rs_38}';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & Trim(0) & "' " & "  and vchno = '" & rs_38 & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
select * from billhist where bt = 'PU'   and tran_type = '98'   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from inf where bt = 'PU'   and vchno = ''   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and vchno = '" & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00738800 @ 0x00738800]
Select * from ExcPla where bt = 'PU'   and vchno = ''   and tran_type = '98'   and tran_type2 = '${Trim(0)}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & Trim(0) & "' " & "order by bt,vchno"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
select * from itemtrn;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
select * from issuemst where issuedocno = ${CStr(Val(vVar_5c))}   and itemcode = RC" = vVar_5c & "   and format(issuedocdate,'yyyymmdd') = '" & Format(0, "yyyymmdd") & "';
-- VB6 Expression: "select * from issuemst " & "where issuedocno = " & CStr(Val(vVar_5c)) & " " & "  and itemcode = " & "RC" = vVar_5c & " " & "  and format(issuedocdate,'yyyymmdd') = '" & Format(0, "yyyymmdd") & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
select * from receiptdet;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
where receiptdocno = ';

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
Select * from PTL;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00743740 @ 0x00743740]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00745aa0 @ 0x00745aa0]
select * from t1;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00745f10 @ 0x00745f10]
select * from t1 where srno = '" & Format(50000, "0000000000") & "';
-- VB6 Expression: "select * from t1 where srno = '" & Format(50000, "0000000000") & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00745f10 @ 0x00745f10]
Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00745f10 @ 0x00745f10]
select a.*,b.* from t1 a, t2 b where a.srno = b.srno order by a.srno;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_007468f0 @ 0x007468f0]
select * from eff where bt = 'JV'   and id_no not in (select id_no from inf                     where bt = 'JV') order by id_no;
-- VB6 Expression: "select * from eff " & "where bt = 'JV' " & "  and id_no not in (select id_no from inf " & "                    where bt = 'JV') " & "order by id_no"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_007468f0 @ 0x007468f0]
0;
-- VB6 Expression: 0

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_007468f0 @ 0x007468f0]
select * from inf where bt = 'JV' order by id_no;
-- VB6 Expression: "select * from inf " & "where bt = 'JV' " & "order by id_no"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_007468f0 @ 0x007468f0]
select dbcr,sum(tran_amt) from eff where id_no = '${vVar_40}'   and bt = 'JV' group by dbcr;
-- VB6 Expression: "select dbcr,sum(tran_amt) from eff " & "where id_no = '" & vVar_40 & "' " & "  and bt = 'JV' " & "group by dbcr"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00747e00 @ 0x00747e00]
select * from accbom Order by compon_code,parent_code;
-- VB6 Expression: "select * from accbom " & "Order by compon_code,parent_code"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00747e00 @ 0x00747e00]
select * from accmst;

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00747e00 @ 0x00747e00]
[Recordset.Find] "acc_code = '${cbo_320.Text}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & cbo_320.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00747e00 @ 0x00747e00]
[Recordset.Find] "acc_code = '${cbo_320!parent_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & cbo_320!parent_code & "'"

-- [Source: Forms/System_Admin_And_Company/frmTest.frm :: Proc_00747e00 @ 0x00747e00]
[Recordset.Find] "compon_code = 'No Group Found';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & "No Group Found" & "'"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update accmst set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D';
-- VB6 Expression: "update accmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update accmst set op_bal = 0,grp_flag = 'Y' where acc_code in (select parent_code from accbom);
-- VB6 Expression: "update accmst " & "set op_bal = 0,grp_flag = 'Y' " & "where acc_code in (select parent_code from accbom) "

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update accmst set grp_flag = 'N' where acc_code not in (select parent_code from accbom);
-- VB6 Expression: "update accmst " & "set grp_flag = 'N' " & "where acc_code not in (select parent_code from accbom) "

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select * from eff order by acc_code;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
Select * from accmst order by acc_code;
-- VB6 Expression: "Select * from accmst " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
delete from billhist;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select * from opbill;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select * from billhist;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select * from inf where bt IN  ('PU','SL','DN','CN') order by bt,id_no;
-- VB6 Expression: "select * from inf " & "where bt IN  ('PU','SL','DN','CN') " & "order by bt,id_no"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select a.*,c.refno,c.refdate from eff a, accmst b, inf c where a.bt = 'JV'   and a.acc_code = b.acc_code   and (b.acc_type = '01' or b.acc_type = '51')   and a.Dbcr = 'D'   and a.bt = c.bt   and a.vchno = c.vchno   and a.tran_type = c.tran_type;
-- VB6 Expression: "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & "where a.bt = 'JV' " & "  and a.acc_code = b.acc_code " & "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and a.Dbcr = 'D' " & "  and a.bt = c.bt " & "  and a.vchno = c.vchno " & "  and a.tran_type = c.tran_type"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select a.*,c.refno,c.refdate from eff a, accmst b, inf c where a.bt = 'JV'   and a.acc_code = b.acc_code   and (b.acc_type = '02' or b.acc_type = '52')   and a.Dbcr = 'C'   and a.bt = c.bt   and a.vchno = c.vchno   and a.tran_type = c.tran_type;
-- VB6 Expression: "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & "where a.bt = 'JV' " & "  and a.acc_code = b.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and a.Dbcr = 'C' " & "  and a.bt = c.bt " & "  and a.vchno = c.vchno " & "  and a.tran_type = c.tran_type"

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update inf set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update billhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update oppayhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
select * from payhist;

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update  oppayhist set adj_amt = adj_amt +  where bt = '" & (0 <> " And "Y" <> vVar_bc) & "'   and tran_type = '${vVar_11c}'   and vchno = '${vVar_15c}';
-- VB6 Expression: "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & "' " & "  and tran_type = '" & vVar_11c & "' " & "  and vchno = '" & vVar_15c & "' "

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update  inf set adj_amt = adj_amt +  where bt = '" & (0 <> " And "Y" <> vVar_bc) & "'   and tran_type = '${vVar_11c}'   and vchno = '${vVar_15c}';
-- VB6 Expression: "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & "' " & "  and tran_type = '" & vVar_11c & "' " & "  and vchno = '" & vVar_15c & "' "

-- [Source: Forms/System_Admin_And_Company/frmUpdation.frm :: Proc_00896820 @ 0x00896820]
update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & (0 <> " And "Y" <> vVar_bc) & "' '   and tran_type = 'update  inf set adj_amt = adj_amt +  where bt = '" & (0 <> " And "Y" <> vVar_bc) & "'   and tran_type = '${vVar_11c}' '   and vchno = 'update  inf set adj_amt = adj_amt +  where bt = '" & (0 <> " And "Y" <> vVar_bc) & "'   and tran_type = '${vVar_11c}'   and vchno = '${vVar_15c}' ';
-- VB6 Expression: "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & "' " & "  and tran_type = '" & vVar_11c & "' " & "' " & "  and vchno = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & "' " & "  and tran_type = '" & vVar_11c & "' " & "  and vchno = '" & vVar_15c & "' " & "' "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b12a0 @ 0x008b12a0]
select * from company order by comp_name;
-- VB6 Expression: "select * from company " & "order by comp_name"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b3f90 @ 0x008b3f90]
delete from company;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b3f90 @ 0x008b3f90]
select * from company order by comp_name;
-- VB6 Expression: "select * from company " & "order by comp_name"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from company order by companyno;
-- VB6 Expression: "select * from company " & "order by companyno"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
delete from company;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from company order by comp_name;
-- VB6 Expression: "select * from company " & "order by comp_name"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from control where prog_name = 'COMPSET-UP';
-- VB6 Expression: "select * from control " & "where prog_name = 'COMPSET-UP' "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from control where prog_name = 'ADDONS';
-- VB6 Expression: "select * from control " & "where prog_name = 'ADDONS' "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
delete from addons;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from addons;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from control where prog_name = 'USER-SER';
-- VB6 Expression: "select * from control " & "where prog_name = 'USER-SER' "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
${[Recordset.Find] vVar_50 & vVar_50}';
-- VB6 Expression: [Recordset.Find] vVar_50 & vVar_50 & "'"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
[Recordset.Find] "firstdate =;
-- VB6 Expression: [Recordset.Find] "firstdate = "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
[Recordset.Find] "user_name = '${cbo_comp_name_3cc.Text}';
-- VB6 Expression: [Recordset.Find] "user_name = '" & cbo_comp_name_3cc.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
select * from control;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
[Recordset.Filter] "prog_name = 'DEF_PRINT';
-- VB6 Expression: [Recordset.Filter] "prog_name = 'DEF_PRINT'"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
[Recordset.Filter] "prog_name = 'ASK_PRINT';
-- VB6 Expression: [Recordset.Filter] "prog_name = 'ASK_PRINT'"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
Please Select Correct Company Name;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
[Recordset.Find] "code = 99;
-- VB6 Expression: [Recordset.Find] "code = 99"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
[Recordset.Find] "code = 97;
-- VB6 Expression: [Recordset.Find] "code = 97"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
[Recordset.Find] "code = 98;
-- VB6 Expression: [Recordset.Find] "code = 98"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
[Recordset.Find] "code = 81;
-- VB6 Expression: [Recordset.Find] "code = 81"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
[Recordset.Find] "code = 82;
-- VB6 Expression: [Recordset.Find] "code = 82"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
select * from company order by comp_name;
-- VB6 Expression: "select * from company " & "order by comp_name"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
select * from company order by LASTACCESS DESC ,comp_name;
-- VB6 Expression: "select * from company " & "order by LASTACCESS DESC ,comp_name"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008cb560 @ 0x008cb560]
select * from company where comp_name = '${cbo_comp_name.Text}'   and dir_name <> '${ctl_464.Value}';
-- VB6 Expression: "select * from company " & "where comp_name = '" & cbo_comp_name.Text & "' " & "  and dir_name <> '" & ctl_464.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00958fa0 @ 0x00958fa0]
[Recordset.Find] "acc_code = '${ctl_378.Value}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_378.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00959a40 @ 0x00959a40]
select * from remmstp where bt = '${ctl_374.Value}'   and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'';
-- VB6 Expression: "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'" & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00959a40 @ 0x00959a40]
select * from remmstp where bt = 'select * from remmstp where bt = '${ctl_374.Value}'   and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'' '   and tran_type = '';
-- VB6 Expression: "select * from remmstp " & "where bt = '" & "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'" & "' " & "' " & "  and tran_type = '" & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00966d70 @ 0x00966d70]
[Recordset.Find] "remcode = '${ctl_384.Value}';
-- VB6 Expression: [Recordset.Find] "remcode = '" & ctl_384.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969130 @ 0x00969130]
select * from control order by prog_name;

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969130 @ 0x00969130]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969130 @ 0x00969130]
select * from addons order by disp_sr;

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969130 @ 0x00969130]
select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969b70 @ 0x00969b70]
select * from eff where bt = '${ctl_374.Value}'   and tran_type = '${ctl_374.Value}';
-- VB6 Expression: "select * from eff " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & ctl_374.Value & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969b70 @ 0x00969b70]
delete * from remmst where bt = '${vVar_a4}'   and tran_type = '${vVar_e4}';
-- VB6 Expression: "delete * from remmst " & "where bt = '" & vVar_a4 & "' " & "  and tran_type = '" & vVar_e4 & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969b70 @ 0x00969b70]
delete * from remmstp where bt = '${vVar_a4}'   and tran_type = '${ctl_374}';
-- VB6 Expression: "delete * from remmstp " & "where bt = '" & vVar_a4 & "' " & "  and tran_type = '" & ctl_374 & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00969b70 @ 0x00969b70]
select * from infrem where bt = '${ctl_384.Value}'   and remcode = '${ctl_384.Value}';
-- VB6 Expression: "select * from infrem " & "where bt = '" & ctl_384.Value & "' " & "  and remcode = '" & ctl_384.Value & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00970780 @ 0x00970780]
select * from trantype where bt = '' order by Name;
-- VB6 Expression: "select * from trantype " & "where bt = '" & "' " & "order by Name"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00970780 @ 0x00970780]
[Recordset.Find] "acc_code = '${mRs!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mRs!acc_code & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_009733f0 @ 0x009733f0]
select * from trantype where bt <> '${txt_330.Text}'   and shortname = '${cbo_318.Text}';
-- VB6 Expression: "select * from trantype " & "where bt <> '" & txt_330.Text & "' " & "  and shortname = '" & cbo_318.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00973ca0 @ 0x00973ca0]
select * from remmst where bt = ''   and tran_type = '${txt_texttype.Text}' order by ShortName;
-- VB6 Expression: "select * from remmst " & "where bt = '" & "' " & "  and tran_type = '" & txt_texttype.Text & "' " & "order by ShortName"

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00973ca0 @ 0x00973ca0]
select * from remmstp where bt = ''   and tran_type = '${txt_texttype.Text}';
-- VB6 Expression: "select * from remmstp " & "where bt = '" & "' " & "  and tran_type = '" & txt_texttype.Text & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysSetup.frm :: Proc_00973ca0 @ 0x00973ca0]
select * from trantype where bt = ''   and tran_type = '${txt_texttype.Text}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & "' " & "  and tran_type = '" & txt_texttype.Text & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update trantype set print_sel = '';

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update trantype set print_sel = 'R' where bt = '${ctl_310.Value}'   and tran_type = '${ctl_310.Value}';
-- VB6 Expression: "update trantype " & "set print_sel = 'R' " & "where bt = '" & ctl_310.Value & "' " & "  and tran_type = '" & ctl_310.Value & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update itemtrn set new_vch_no  = doc_no;

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update payhist set new_vchno = vchno ,     new_our_vchno = our_vchno;
-- VB6 Expression: "update payhist " & "set new_vchno = vchno , " & "    new_our_vchno = our_vchno "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update jvxref set new_vch_no = vchno ,     new_vch_no1 = vchno1,     new_vch_no2 = vchno2;
-- VB6 Expression: "update jvxref " & "set new_vch_no = vchno , " & "    new_vch_no1 = vchno1, " & "    new_vch_no2 = vchno2"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
select * from control where prog_name = 'USER-SER';
-- VB6 Expression: "select * from control " & "where prog_name = 'USER-SER' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update trantype set no_1 = 0;

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
delete from trantypeser;

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
select a.* from inf a, trantype b where a.tran_type <> '98'   and a.bt = b.bt   and a.tran_type = b.tran_type   and b.print_sel = 'R' order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.id_no;
-- VB6 Expression: "select a.* from inf a, trantype b " & "where a.tran_type <> '98' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and b.print_sel = 'R' " & "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.id_no"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
select * from trantype where bt = '${mRs!bt}'   and tran_type = '${mRs!tran_type}';
-- VB6 Expression: "select * from trantype " & "where bt = '" & mRs!bt & "' " & "  and tran_type = '" & mRs!tran_type & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
select * from trantypeser where bt = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!bt & "'   and tran_type = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!tran_type & "'   and ser_val = '" & Format(mRs!vchdate, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!bt & "' " & "  and tran_type = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!tran_type & "' " & "  and ser_val = '" & Format(mRs!vchdate, "yyyymm") & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
select * from trantypeser where bt = '${rsTemp!bt}'   and tran_type = '${rsTemp!tran_type}'   and ser_val = '" & Format(mRs!vchdate, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & rsTemp!bt & "' " & "  and tran_type = '" & rsTemp!tran_type & "' " & "  and ser_val = '" & Format(mRs!vchdate, "yymmdd") & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}'   and vchno = '${mRs!vchdate}';
-- VB6 Expression: "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "' " & "  and vchno = '" & mRs!vchdate & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = 'update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}';
-- VB6 Expression: "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update payhist set new_Our_vchno = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = 'update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}''        id_no = '' where bt = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = ''   and our_tran_type = '${mRs!vchdate}'   and our_vchno = 'select * from trantypeser where bt = '${rsTemp!bt}'   and tran_type = '${rsTemp!tran_type}'   and ser_val = '" & Format(mRs!vchdate, "yymmdd") & "'';
-- VB6 Expression: "update payhist set new_Our_vchno = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "'" & "        id_no = '" & "' " & "where bt = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and our_tran_type = '" & mRs!vchdate & "' " & "  and our_vchno = '" & "select * from trantypeser " & "where bt = '" & rsTemp!bt & "' " & "  and tran_type = '" & rsTemp!tran_type & "' " & "  and ser_val = '" & Format(mRs!vchdate, "yymmdd") & "'" & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update itemtrn set new_vch_no = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = 'update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}'' where bt = ''   and tran_type = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = ''   and doc_no = '${mRs!vchdate}';
-- VB6 Expression: "update itemtrn set new_vch_no = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "' " & "where bt = '" & "' " & "  and tran_type = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and doc_no = '" & mRs!vchdate & "'"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update jvxref set new_vch_no = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = 'update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}''    new_vch_no1 = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt1 = ''   and vchno1 = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = ''   and tran_type1 = '${mRs!vchdate}';
-- VB6 Expression: "update jvxref " & "set new_vch_no = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "'" & "    new_vch_no1 = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt1 = '" & "' " & "  and vchno1 = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and tran_type1 = '" & mRs!vchdate & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update jvxref set new_vch_no2 = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = 'update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' where bt2 = '${rsTemp!no_1}'   and tran_type = '${rsTemp!ser_val}'' where bt2 = ''   and vchno2 = 'update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' where bt2 = ''   and tran_type = '98'   and vchno = ''   and tran_type2 = '${mRs!vchdate}';
-- VB6 Expression: "update jvxref " & "set new_vch_no2 = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "' " & "where bt2 = '" & "' " & "  and vchno2 = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and tran_type2 = '" & mRs!vchdate & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update itemtrn set doc_no = new_vch_no;

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update payhist set vchno = new_vchno, our_vchno = new_our_vchno;

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a04160 @ 0x00a04160]
update jvxref set vchno = new_vch_no,     vchno1 = new_vch_no1,     vchno2 = new_vch_no2;
-- VB6 Expression: "update jvxref " & "set vchno = new_vch_no, " & "    vchno1 = new_vch_no1, " & "    vchno2 = new_vch_no2"

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a09c90 @ 0x00a09c90]
update ${pArg1} set vchno = '${mField_48}' where bt = '${mRs!bt}'   and id_no = '${mRs!id_no}';
-- VB6 Expression: "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & "  and id_no = '" & mRs!id_no & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a09c90 @ 0x00a09c90]
update ${pArg1} set vchno = '${mField_48}' where bt = '${mRs!bt}'   and id_no = '9${Mid(mRs!id_no, 2, 9)}';
-- VB6 Expression: "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & "  and id_no = '9" & Mid(mRs!id_no, 2, 9) & "' "

-- [Source: Forms/System_Admin_And_Company/frmRenumber.frm :: Proc_00a0a450 @ 0x00a0a450]
Select * from trantype order by bt,name;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from company where companyno = " & CStr("select * from company where companyno = ");
-- VB6 Expression: "select * from company " & "where companyno = " & CStr("select * from company " & "where companyno = ")

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from issuemst where ReceiptFin <> 'Y';
-- VB6 Expression: "select * from issuemst " & "where ReceiptFin <> 'Y' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from issuemst;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from billhist where adj_amt > 0 and tran_amt - adj_amt > 0 order by acc_code;
-- VB6 Expression: "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from payhist where bt = ''   and our_vchno = '${Right(0, 8)}'   and our_tran_type = '" & Format(txt_lastdate.Text, "yyyymmdd") & "'   and acc_code = '" & Format(0, "yyyymmdd") <= Format(txt_lastdate.Text, "yyyymmdd") & "';
-- VB6 Expression: "select * from payhist " & "where bt = '" & "' " & "  and our_vchno = '" & Right(0, 8) & "' " & "  and our_tran_type = '" & Format(txt_lastdate.Text, "yyyymmdd") & "' " & "  and acc_code = '" & Format(0, "yyyymmdd") <= Format(txt_lastdate.Text, "yyyymmdd") & "' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from billhist where bt = ''   and vchno = '${Right(0, 7)}'   and tran_type = '" & Format(txt_lastdate.Text, "yyyymmdd") & "';
-- VB6 Expression: "select * from billhist " & "where bt = '" & "' " & "  and vchno = '" & Right(0, 7) & "' " & "  and tran_type = '" & Format(txt_lastdate.Text, "yyyymmdd") & "' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from recdet where sal_netWgt < netWgt;
-- VB6 Expression: "select * from recdet " & "where sal_netWgt < netWgt"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from recmst;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
where bt2 = ';

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from oppayhist;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a17270 @ 0x00a17270]
delete from company;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a17270 @ 0x00a17270]
select * from company order by comp_name;
-- VB6 Expression: "select * from company " & "order by comp_name"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from accmst order by acc_code;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from accbom order by compon_code;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from item;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from trantype;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update inf set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update billhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update oppayhist set adj_amt = 0;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from payhist;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update  oppayhist set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}'   and vchno = '${vVar_124}'   and acc_code = '${vVar_164}';
-- VB6 Expression: "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' " & "  and acc_code = '" & vVar_164 & "' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}'   and vchno = '${vVar_124}';
-- VB6 Expression: "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "' '   and tran_type = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}' '   and vchno = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}'   and vchno = '${vVar_124}' ';
-- VB6 Expression: "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "' " & "  and vchno = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "  and vchno = '" & vVar_124 & "' " & "' "

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from billhist where adj_amt < tran_amt;
-- VB6 Expression: "select * from billhist " & "where adj_amt < tran_amt"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from opbill;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from inf where tran_amt > adj_amt and (bt = 'RE' or bt = 'PA');

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from oppayhist;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from eff where bt = '${ctl_320.Value}'   and tran_type = 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = ''   and vchno = 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "' '   and tran_type = ''   and acc_code <> 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "' '   and tran_type = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}' '   and vchno = '';
-- VB6 Expression: "select * from eff " & "where bt = '" & ctl_320.Value & "' " & "  and tran_type = '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "' " & "  and vchno = '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "' " & "  and tran_type = '" & "' " & "  and acc_code <> '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select sum(adj_amt) from payhist where bt = '${ctl_320.Value}'   and our_tran_type = 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = ''   and our_vchno = 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "' '   and tran_type = ''   and acc_code = 'update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + ") & " where bt = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "' '   and tran_type = 'update  inf set adj_amt = adj_amt +  where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '${ctl_320.Value}'") & "'   and tran_type = '${vVar_e4}' '   and vchno = '';
-- VB6 Expression: "select sum(adj_amt) from " & "payhist where bt = '" & ctl_320.Value & "' " & "  and our_tran_type = '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "' " & "  and our_vchno = '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "' " & "  and tran_type = '" & "' " & "  and acc_code = '" & "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & ("A000000001" = ctl_320.Value Or "A000000002" = "acc_code = '" & ctl_320.Value & "'") & "' " & "  and tran_type = '" & vVar_e4 & "' " & "' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from item order by itemcode;
-- VB6 Expression: "select * from item " & "order by itemcode"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from Addons order by addons;
-- VB6 Expression: "select * from Addons " & "order by addons"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
select * from accmst where op_bal = 0   and cr_amt = 0   and db_amt = 0   and cl_bal = 0   and sys_flag <> 'Y' order by acc_code;
-- VB6 Expression: "select * from accmst " & "where op_bal = 0 " & "  and cr_amt = 0 " & "  and db_amt = 0 " & "  and cl_bal = 0 " & "  and sys_flag <> 'Y' " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from addr where acc_code = '${ctl_320.Value}';
-- VB6 Expression: "delete from addr " & "where acc_code = '" & ctl_320.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from accbom where compon_code = '';
-- VB6 Expression: "delete from accbom " & "where compon_code = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from unitmst;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from control;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from syssetupO;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from Acc_Type;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from CatMast;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from Colormst;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from MillMst;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from MR;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from Nar_Help;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from TDS_SECTION;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a1a930 @ 0x00a1a930]
delete from trantype;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a27fb0 @ 0x00a27fb0]
select * from ${pArg1};
-- VB6 Expression: "select * from " & pArg1

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2b0e0 @ 0x00a2b0e0]
select * from company order by companyno;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2b0e0 @ 0x00a2b0e0]
where code = 2;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2b0e0 @ 0x00a2b0e0]
where companyno =;

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b81ed0 @ 0x00b81ed0]
[Recordset.Find] "form_caption = '${mRsTemp!form_caption}';
-- VB6 Expression: [Recordset.Find] "form_caption = '" & mRsTemp!form_caption & "'"

-- [Source: Forms/System_Admin_And_Company/frmEFFUpdate.frm :: Proc_00b85570 @ 0x00b85570]
select * from eff;

-- [Source: Forms/System_Admin_And_Company/frmEFFUpdate.frm :: Proc_00b85570 @ 0x00b85570]
where (bt = 'RE' and dbcr = 'C');

-- [Source: Forms/System_Admin_And_Company/frmEFFUpdate.frm :: Proc_00b85570 @ 0x00b85570]
order by bt,id_no,acc_code;

-- [Source: Forms/System_Admin_And_Company/frmEFFUpdate.frm :: Proc_00b85570 @ 0x00b85570]
select * from effline;

-- [Source: Forms/System_Admin_And_Company/frmEFFUpdate.frm :: Proc_00b85570 @ 0x00b85570]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update addons set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update addons " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update addons set acc_code_sl = '${txt_310.Text}' where acc_code_sl = '${txt_30c.Text}';
-- VB6 Expression: "update addons " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update billhist set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update billhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update billhist1 set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update billhist1 " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update eff set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update eff " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update eff set acc_code2 = '${txt_310.Text}' where acc_code2 = '${txt_30c.Text}';
-- VB6 Expression: "update eff " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update effline set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update effline " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update inf set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update inf " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update item set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update item " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update item set acc_code_sl = '${txt_310.Text}' where acc_code_sl = '${txt_30c.Text}';
-- VB6 Expression: "update item " & "set acc_code_sl = '" & txt_310.Text & "' " & "where acc_code_sl = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update itemtrn set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update itemtrn " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update issuemst set millcode = '${txt_310.Text}' where millcode = '${txt_30c.Text}';
-- VB6 Expression: "update issuemst " & "set millcode = '" & txt_310.Text & "' " & "where millcode = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update issuemst set suppcode = '${txt_310.Text}' where suppcode = '${txt_30c.Text}';
-- VB6 Expression: "update issuemst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update jobissue set party_cd = '${txt_310.Text}' where party_cd = '${txt_30c.Text}';
-- VB6 Expression: "update jobissue " & "set party_cd = '" & txt_310.Text & "' " & "where party_cd = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update opbank set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update opbank " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update opbank set acc_code2 = '${txt_310.Text}' where acc_code2 = '${txt_30c.Text}';
-- VB6 Expression: "update opbank " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update opbill set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update opbill " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update opbill set acc_code2 = '${txt_310.Text}' where acc_code2 = '${txt_30c.Text}';
-- VB6 Expression: "update opbill " & "set acc_code2 = '" & txt_310.Text & "' " & "where acc_code2 = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update oppayhist set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update oppayhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update payhist set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update payhist " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update pth set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update pth " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update pthl set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update pthl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update ptl set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update ptl " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update ptll set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update ptll " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update ptlr set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update ptlr " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update receiptmst set suppcode = '${txt_310.Text}' where suppcode = '${txt_30c.Text}';
-- VB6 Expression: "update receiptmst " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update salmst set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update salmst " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update sauda set suppcode = '${txt_310.Text}' where suppcode = '${txt_30c.Text}';
-- VB6 Expression: "update sauda " & "set suppcode = '" & txt_310.Text & "' " & "where suppcode = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
update tds set acc_code = '${txt_310.Text}' where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "update tds " & "set acc_code = '" & txt_310.Text & "' " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
SELECT * FROM accmst where acc_code = '${txt_30c.Text}';
-- VB6 Expression: "SELECT * FROM accmst " & "where acc_code = '" & txt_30c.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd0ef0 @ 0x00cd0ef0]
SELECT * FROM accmst where acc_code = '${txt_310.Text}';
-- VB6 Expression: "SELECT * FROM accmst " & "where acc_code = '" & txt_310.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd5340 @ 0x00cd5340]
select a.*,b.name from accbom a,accmst b where a.compon_code = b.acc_code order by parent_code,compon_code;
-- VB6 Expression: "select a.*,b.name from accbom a,accmst b " & "where a.compon_code = b.acc_code " & "order by parent_code,compon_code"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd5340 @ 0x00cd5340]
select * from accmst order by name;

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd5540 @ 0x00cd5540]
[Recordset.Find] "parent_code = 'A000000000';
-- VB6 Expression: [Recordset.Find] "parent_code = 'A000000000'"

-- [Source: Forms/System_Admin_And_Company/frmMarge.frm :: Proc_00cd5540 @ 0x00cd5540]
[Recordset.Find] "parent_code = '${ctl_320!compon_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & ctl_320!compon_code & "'"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd6bb0 @ 0x00cd6bb0]
select * from inf where bt = 'PU' order by id_no;

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd6fb0 @ 0x00cd6fb0]
select * from ${pArg1} where bt = '${vVar_44}'   and id_no = '${vVar_94}'   and vchno <> '${vVar_d4}';
-- VB6 Expression: "select * from " & pArg1 & " " & "where bt = '" & vVar_44 & "' " & "  and id_no = '" & vVar_94 & "' " & "  and vchno <> '" & vVar_d4 & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd7890 @ 0x00cd7890]
select * from eff where dbcr = 'C'   and bt = 'JV'   and tran_type = '00';
-- VB6 Expression: "select * from eff " & "where dbcr = 'C' " & "  and bt = 'JV' " & "  and tran_type = '00'"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd7890 @ 0x00cd7890]
select * from JvXRef order by bt2,vchno2,tran_type2;
-- VB6 Expression: "select * from JvXRef " & "order by bt2,vchno2,tran_type2"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd7890 @ 0x00cd7890]
select * from payhist where disc_amt > 0 order by bt,our_vchno,our_tran_type;
-- VB6 Expression: "select * from payhist " & "where disc_amt > 0 " & "order by bt,our_vchno,our_tran_type"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from billhist where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf);
-- VB6 Expression: "select * from billhist " & "where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf)"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from billhist where (bt+tran_type+vchno) in (select bt+tran_type+vchno from billhist  MINUS  select bt+tran_type+vchno from inf);
-- VB6 Expression: "select * from billhist " & "where (bt+tran_type+vchno) in " & "(select bt+tran_type+vchno from billhist " & " MINUS " & " select bt+tran_type+vchno from inf)"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from billhist order by bt,tran_type,vchno;

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select count(*) from  inf where bt = '${vVar_70}'   and tran_type = 'Bt = ${vVar_70}  TRAN = ${vVar_a0} VCHNO = '   and vchno = '${vVar_100}';
-- VB6 Expression: "select count(*) from  inf " & "where bt = '" & vVar_70 & "' " & "  and tran_type = '" & "Bt = " & vVar_70 & "  TRAN = " & vVar_a0 & " VCHNO = " & "' " & "  and vchno = '" & vVar_100 & "' "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from payhist where (bt2+tran_type+vchno) not in (select (bt+tran_type+vchno) from eff);
-- VB6 Expression: "select * from payhist " & "where (bt2+tran_type+vchno) not in (select (bt+tran_type+vchno) from eff)"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.bt,a.tran_type,a.vchno,a.id_no,b.name,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT from eff a, trantype b where a.bt = b.bt   and a.tran_type = b.tran_type group by a.bt,a.tran_type,a.vchno,a.id_no,b.name having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'D',0,tran_amt));
-- VB6 Expression: "select a.bt,a.tran_type,a.vchno,a.id_no,b.name,sum(iif(a.dbcr = 'D',a.tran_amt,0)) AS DBAMT,sum(iif(a.dbcr = 'D',0,a.tran_amt)) AS CRAMT " & "from eff a, trantype b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "group by a.bt,a.tran_type,a.vchno,a.id_no,b.name " & "having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'D',0,tran_amt))"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.bt,a.tran_type,a.vchno,a.id_no,sum(tran_amt) as billamt,sum(b.adj_amt) AS ADJAMT,sum(b.disc_amt) AS DISCAMT from billhist a, payhist b where a.bt = b.bt2   and a.tran_type = b.tran_type   and a.vchno = b.vchno group by a.bt,a.tran_type,a.vchno,a.id_no having sum(tran_amt) < sum(b.adj_amt+b.disc_amt);
-- VB6 Expression: "select a.bt,a.tran_type,a.vchno,a.id_no,sum(tran_amt) as billamt,sum(b.adj_amt) AS ADJAMT,sum(b.disc_amt) AS DISCAMT " & "from billhist a, payhist b " & "where a.bt = b.bt2 " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "group by a.bt,a.tran_type,a.vchno,a.id_no " & "having sum(tran_amt) < sum(b.adj_amt+b.disc_amt)"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.bt,a.tran_type,a.vchno,count(*) AS NOS from billhist a group by a.bt,a.tran_type,a.vchno having count(*) > 1;
-- VB6 Expression: "select a.bt,a.tran_type,a.vchno,count(*) AS NOS " & "from billhist a " & "group by a.bt,a.tran_type,a.vchno " & "having count(*) > 1 "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.acc_code,b.name,b.op_bal,sum(amount) AS BILLAMT from opbill a, accmst b where a.acc_code = b.acc_code group by a.acc_code,b.name,b.op_bal having b.op_bal <> sum(amount);
-- VB6 Expression: "select a.acc_code,b.name,b.op_bal,sum(amount) AS BILLAMT " & "from opbill a, accmst b " & "where a.acc_code = b.acc_code " & "group by a.acc_code,b.name,b.op_bal " & "having b.op_bal <> sum(amount) "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select compon_code  from  accbom where compon_code not in (select acc_code from accmst);
-- VB6 Expression: "select compon_code  " & "from  accbom " & "where compon_code not in (select acc_code from accmst) "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.bt,a.tran_type,a.vchno,a.acc_code,a.tran_amt,b.tran_amt from billhist a, eff b where a.bt = b.bt and a.tran_type = b.tran_type  and a.vchno = b.vchno and a.acc_code = b.acc_code  and a.tran_amt <> b.tran_amt;

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from accmst where not (final_grp = 'A000000001' or           final_grp = 'A000000002' or           final_grp = 'A000000003' or           final_grp = 'A000000004');
-- VB6 Expression: "select * from accmst " & "where not (final_grp = 'A000000001' or " & "          final_grp = 'A000000002' or " & "          final_grp = 'A000000003' or " & "          final_grp = 'A000000004')"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from  accmst where acc_code not in (select compon_code from accbom);
-- VB6 Expression: "select * " & "from  accmst " & "where acc_code not in (select compon_code from accbom) "

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.name,b.*,c.*,d.*from  accmst a, eff b, payhist c, jvxref d where a.acc_code = b.acc_code   and a.acc_code = c.acc_code   and b.bt = 'JV' and b.tran_type = '00'   and c.disc_amt > 0   and d.bt = b.bt   and d.tran_type = b.tran_type   and d.vchno = b.vchno   and d.bt1 = c.bt2  and d.tran_type1 = c.tran_type   and d.vchno1 = c.vchno   and b.tran_amt <> c.disc_amt order by a.name,b.vchno,b.tran_type,b.bt;
-- VB6 Expression: "select a.name,b.*,c.*,d.*" & "from  accmst a, eff b, payhist c, jvxref d " & "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and b.bt = 'JV' and b.tran_type = '00' " & "  and c.disc_amt > 0 " & "  and d.bt = b.bt " & "  and d.tran_type = b.tran_type " & "  and d.vchno = b.vchno " & "  and d.bt1 = c.bt2" & "  and d.tran_type1 = c.tran_type " & "  and d.vchno1 = c.vchno " & "  and b.tran_amt <> c.disc_amt " & "order by a.name,b.vchno,b.tran_type,b.bt"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select a.acc_code,a.name,sum(c.disc_amt) as DISCAMT from  accmst a, payhist c where a.acc_code = c.acc_code   and c.disc_amt > 0 group by a.acc_code,a.name;
-- VB6 Expression: "select a.acc_code,a.name,sum(c.disc_amt) as DISCAMT " & "from  accmst a, payhist c " & "where a.acc_code = c.acc_code " & "  and c.disc_amt > 0 " & "group by a.acc_code,a.name"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select sum(tran_amt) as JVAMT from  eff where acc_code = '${mRs!acc_code}'   and bt = 'JV'   and tran_type = '00';
-- VB6 Expression: "select sum(tran_amt) as JVAMT " & "from  eff " & "where acc_code = '" & mRs!acc_code & "' " & "  and bt = 'JV' " & "  and tran_type = '00'"

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from eff;

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
where (bt+tran_type) not in (select (bt+tran_type) from trantype);

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
select * from inf;

-- [Source: Forms/System_Admin_And_Company/frmSysAudit.frm :: Proc_00cd8e50 @ 0x00cd8e50]
where (bt+our_tran_type+our_vchno) not in (select (bt+tran_type+vchno) from inf);

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00ddf1d0 @ 0x00ddf1d0]
select * from ver_no order by major,minor,revision;
-- VB6 Expression: "select * from ver_no " & "order by major,minor,revision"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00ddf1d0 @ 0x00ddf1d0]
mField_48;
-- VB6 Expression: mField_48

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from control where prog_name = 'SLPUMENU';
-- VB6 Expression: "select * from control " & "where prog_name = 'SLPUMENU'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from control where prog_name = 'PURSALAC';
-- VB6 Expression: "select * from control " & "where prog_name = 'PURSALAC'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from control where prog_name = 'USER-SER';
-- VB6 Expression: "select * from control " & "where prog_name = 'USER-SER' "

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from control where prog_name = 'COMPSET-UP';
-- VB6 Expression: "select * from control " & "where prog_name = 'COMPSET-UP' "

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from eff;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from Company;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00deedc0 @ 0x00deedc0]
mField_48;
-- VB6 Expression: mField_48

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00deedc0 @ 0x00deedc0]
[Recordset.Find] "form_caption = '${vVar_28}';
-- VB6 Expression: [Recordset.Find] "form_caption = '" & vVar_28 & "'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00deedc0 @ 0x00deedc0]
[Recordset.Find] "form_caption = 'form_caption = '';
-- VB6 Expression: [Recordset.Find] "form_caption = '" & "form_caption = '" & "'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
Select * from PayHist Where Disc_amt > 0;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
Select * from BillHist;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
Select * from Inf;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
Select * from JvXref;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
delete from jvxref;

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
delete from inf where Bt = 'JV' and Tran_type = '00';

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df8780 @ 0x00df8780]
delete from EFF where Bt = 'JV' and Tran_type = '00';

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df9e20 @ 0x00df9e20]
[Recordset.Find] "form_caption = '${vVar_38}';
-- VB6 Expression: [Recordset.Find] "form_caption = '" & vVar_38 & "'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df9e20 @ 0x00df9e20]
[Recordset.Find] "form_caption = '${rs_18!form_visable}';
-- VB6 Expression: [Recordset.Find] "form_caption = '" & rs_18!form_visable & "'"

-- [Source: Forms/System_Admin_And_Company/FrmUpdatehp.frm :: Proc_00e07000 @ 0x00e07000]
select * from INF  where BT='SL';
-- VB6 Expression: "select * from INF " & " where BT='SL' "

-- [Source: Forms/System_Admin_And_Company/FrmUpdatehp.frm :: Proc_00e07000 @ 0x00e07000]
select * from takadet  where BT='SL' AND id_no = '${vVar_68}' And  Tran_type = '${vVar_b8}';
-- VB6 Expression: "select * from takadet " & " where BT='SL' AND id_no = '" & vVar_68 & "' And " & " Tran_type = '" & vVar_b8 & "' "

-- [Source: Forms/System_Admin_And_Company/FrmUpdatehp.frm :: Proc_00e07000 @ 0x00e07000]
select *  from ItemTrn where bt = 'SL'   and doc_no = ''   and tran_type = '${vVar_b8}';
-- VB6 Expression: "select *  from ItemTrn " & "where bt = 'SL' " & "  and doc_no = '" & "' " & "  and tran_type = '" & vVar_b8 & "' "

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbcf00 @ 0x00fbcf00]
[Recordset.Find] "name = '${ctl_348.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_348.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbd1a0 @ 0x00fbd1a0]
select * from accmst order by name;

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbd1a0 @ 0x00fbd1a0]
select distinct trim(a.name) as name from accmst a, opbill b where b.tran_type = '98'   and a.acc_code = b.acc_code;
-- VB6 Expression: "select distinct trim(a.name) as name " & "from accmst a, opbill b " & "where b.tran_type = '98' " & "  and a.acc_code = b.acc_code "

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbd1a0 @ 0x00fbd1a0]
select * from opbill where tran_type = '98';
-- VB6 Expression: "select * from opbill " & "where tran_type = '98'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbd1a0 @ 0x00fbd1a0]
update billhist set acc_code = '${ctl_344}' where bt = ''   and vchno = '${vVar_f0}'   and tran_type = '${vVar_130}';
-- VB6 Expression: "update billhist " & "set acc_code = '" & ctl_344 & "' " & "where bt = '" & "' " & "  and vchno = '" & vVar_f0 & "' " & "  and tran_type = '" & vVar_130 & "'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbee00 @ 0x00fbee00]
select * from eff where acc_code2 = '*From SL*' or acc_code2 = '*From PU*' order by bt,id_no;
-- VB6 Expression: "select * from eff " & "where acc_code2 = '*From SL*' or acc_code2 = '*From PU*' " & "order by bt,id_no"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbee00 @ 0x00fbee00]
select * from eff where bt = '${mRsTemp!bt}'   and id_no = '${mRsTemp!id_no}'   and acc_code2 <> '${mRsTemp!acc_code2}'   and dbcr <> '${mRsTemp!dbcr}' order by tran_amt desc;
-- VB6 Expression: "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & "  and id_no = '" & mRsTemp!id_no & "' " & "  and acc_code2 <> '" & mRsTemp!acc_code2 & "' " & "  and dbcr <> '" & mRsTemp!dbcr & "' " & "order by tran_amt desc"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbf960 @ 0x00fbf960]
select * from pthl where addons = ${mField_48!addons}   and bt = '${ctl_31c.Text}'   and tran_type = '${mRsCheck!tran_type}' order by bt,id_no;
-- VB6 Expression: "select * from pthl " & "where addons = " & mField_48!addons & " " & "  and bt = '" & ctl_31c.Text & "' " & "  and tran_type = '" & mRsCheck!tran_type & "' " & "order by bt,id_no"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fbf960 @ 0x00fbf960]
update eff set acc_code = '${txt_338.Text}'    naration = '${ctl_350.Value}' where bt = '${rsTemp!bt}'   and id_no = '${rsTemp!id_no}'   and acc_code = '${rsTemp!acc_code}'   and naration = '${mField_48!Name}';
-- VB6 Expression: "update eff " & "set acc_code = '" & txt_338.Text & "'" & "    naration = '" & ctl_350.Value & "' " & "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & "' " & "  and acc_code = '" & rsTemp!acc_code & "' " & "  and naration = '" & mField_48!Name & "' "

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc09b0 @ 0x00fc09b0]
select * from payhist where trim(vchno) = '' or vchno is null;
-- VB6 Expression: "select * from payhist " & "where trim(vchno) = '' or vchno is null "

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc09b0 @ 0x00fc09b0]
select * from billhist where refno = '${rs_1c!refno}'   and bt = '${rs_1c!bt}'   and tran_type = '${rs_1c!tran_type}';
-- VB6 Expression: "select * from billhist " & "where refno = '" & rs_1c!refno & "' " & "  and bt = '" & rs_1c!bt & "' " & "  and tran_type = '" & rs_1c!tran_type & "'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc09b0 @ 0x00fc09b0]
rs_1c;
-- VB6 Expression: rs_1c

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc15d0 @ 0x00fc15d0]
select bt,id_no,sum(tran_qty)As TRNQTY,sum(tran_nos) as TRNNOS from ptl group by bt,id_no;
-- VB6 Expression: "select bt,id_no,sum(tran_qty)As TRNQTY,sum(tran_nos) as TRNNOS " & "from ptl " & "group by bt,id_no"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc15d0 @ 0x00fc15d0]
update pth set tran_qty = ${rsTemp!trnqty}, tran_nos = ${rsTemp!trnnos} where bt = '${rsTemp!bt}'   and id_no = '${rsTemp!id_no}';
-- VB6 Expression: "update pth set tran_qty = " & rsTemp!trnqty & ", tran_nos = " & rsTemp!trnnos & " " & "where bt = '" & rsTemp!bt & "' " & "  and id_no = '" & rsTemp!id_no & "'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc1d10 @ 0x00fc1d10]
select * from issuemst where receiptfin = 'N';
-- VB6 Expression: "select * from issuemst " & "where receiptfin = 'N'"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc1d10 @ 0x00fc1d10]
update issuemst set receiptfin = 'Y' where issuedocno in (select issuedocno from receiptdet                      where receiptdet.issuedocno = issuemst.issuedocno                        and receiptdet.recfin = 'Y');
-- VB6 Expression: "update issuemst " & "set receiptfin = 'Y' " & "where issuedocno in (select issuedocno from receiptdet " & "                     where receiptdet.issuedocno = issuemst.issuedocno " & "                       and receiptdet.recfin = 'Y')"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc1f60 @ 0x00fc1f60]
select * from eff where acc_code2 = '*From JV*' order by bt,id_no;
-- VB6 Expression: "select * from eff " & "where acc_code2 = '*From JV*' " & "order by bt,id_no"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc1f60 @ 0x00fc1f60]
select * from eff where bt = '${mRsTemp!bt}'   and id_no = '${mRsTemp!id_no}'   and dbcr <> '${mRsTemp!dbcr}' order by tran_amt desc;
-- VB6 Expression: "select * from eff " & "where bt = '" & mRsTemp!bt & "' " & "  and id_no = '" & mRsTemp!id_no & "' " & "  and dbcr <> '" & mRsTemp!dbcr & "' " & "order by tran_amt desc"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc2970 @ 0x00fc2970]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc2970 @ 0x00fc2970]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc2970 @ 0x00fc2970]
select * from AddOns order by name;

-- [Source: Forms/System_Admin_And_Company/frmUpd1.frm :: Proc_00fc2e30 @ 0x00fc2e30]
Select * from trantype where bt = '${ctl_31c.Text}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & ctl_31c.Text & "' " & "order by bt,name"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
update PayHist set Check_Sys = ' ';

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
update EFF set Check_Sys = ' ';

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
update BILLHIST set Check_Sys = ' ';

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from Inf where (bt+Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT,a.Id_no,count(*) AS NOS from inf a group by A.BT,a.Id_No having count(*) > 1;
-- VB6 Expression: "select a.BT,a.Id_no,count(*) AS NOS " & "from inf a " & "group by A.BT,a.Id_No " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT,a.Tran_type,a.VchNo,count(*) AS NOS from inf a group by a.BT,a.Tran_type,a.VchNo having count(*) > 1;
-- VB6 Expression: "select a.BT,a.Tran_type,a.VchNo,count(*) AS NOS " & "from inf a " & "group by a.BT,a.Tran_type,a.VchNo " & "having count(*) > 1 "

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from Control;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT,max(id_No) AS NOS from inf a group by a.BT;
-- VB6 Expression: "select a.BT,max(id_No) AS NOS " & "from inf a " & "group by a.BT "

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
[Recordset.Find] "Prog_name = '${mField_44!bt}';
-- VB6 Expression: [Recordset.Find] "Prog_name = '" & mField_44!bt & "'"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from Inf where not isnull(TaxCode) and (TaxCode) not in (select TaxCode from TaxCode);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from Inf where AgentCode <> 0 and (AgentCode) not in (select AgentCode from AgentMst);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select ACC_CODE from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from Eff;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, ACC_CODE, TRAN_TYPE, TAXCODE from PTH;
-- VB6 Expression: "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & "ACC_CODE, TRAN_TYPE, TAXCODE from PTH"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, VCHNO, TRAN_TYPE from PTL;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select  BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, TRAN_TYPE,CHECK_SYS from BillHist;
-- VB6 Expression: "select  BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & "TRAN_TYPE,CHECK_SYS from BillHist"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT,ID_NO,ACC_CODE,VCHNO,VCHDATE, REFNO, REFDATE, TRAN_TYPE, TRAN_AMT, DBCR, ENTRY_DATE,USERID, TAXCODE from Inf;
-- VB6 Expression: "select BT,ID_NO,ACC_CODE,VCHNO,VCHDATE, " & "REFNO, REFDATE, TRAN_TYPE, TRAN_AMT, " & "DBCR, ENTRY_DATE,USERID, TAXCODE from Inf"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, TRAN_TYPE from Eff where (bt+Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, VCHNO, VCHDATE, TRAN_AMT from Inf;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select Acc_Code,name,Acc_type from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, ACC_CODE, TRAN_AMT, CHECK_SYS from BillHist;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, VCHNO, VCHDATE, ACC_CODE, TRAN_AMT, DBCR, ACC_CODE2, TRAN_TYPE, CHECK_SYS from Eff;
-- VB6 Expression: "select BT, ID_NO, VCHNO, VCHDATE, ACC_CODE, TRAN_AMT, DBCR, " & "ACC_CODE2, TRAN_TYPE, CHECK_SYS from Eff"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.ADJ_AMT, A.REFNO, A.REFDATE, A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, A.CHECK_SYS,count(*) AS NOS from billhist a group by a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.ADJ_AMT, A.REFNO, A.REFDATE, A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, A.CHECK_SYS having count(*) > 1;
-- VB6 Expression: "select a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & "A.CHECK_SYS,count(*) AS NOS " & "from billhist a " & "group by a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & "A.CHECK_SYS " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, ACC_CODE, VCHNO, VCHDATE, REFNO, REFDATE, TRAN_AMT from Inf;
-- VB6 Expression: "select BT, ID_NO, ACC_CODE, VCHNO, VCHDATE, REFNO, REFDATE, " & "TRAN_AMT from Inf"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, ACC_CODE, TRAN_AMT from Eff;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT,a.Id_no,count(*) AS NOS from billhist a where len(trim(check_Sys)) = 0 group by A.BT,a.Id_No having count(*) > 1;
-- VB6 Expression: "select a.BT,a.Id_no,count(*) AS NOS " & "from billhist a where len(trim(check_Sys)) = 0 " & "group by A.BT,a.Id_No " & "having count(*) > 1 "

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, ACC_CODE, TRAN_AMT, TRAN_TYPE, CHECK_SYS from BillHist;
-- VB6 Expression: "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, ACC_CODE, " & "TRAN_AMT, TRAN_TYPE, CHECK_SYS from BillHist"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS,count(*) AS NOS from payhist a group by a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS having count(*) > 1;
-- VB6 Expression: "select a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, " & "A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS,count(*) AS NOS " & "from payhist a " & "group by a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, " & "A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT,OUR_TRAN_TYPE from PayHist where (bt+Our_Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT2,TRAN_TYPE from PayHist where (bt2+Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
SELECT a.BT2, a.Tran_Type, a.VchNo, Sum(a.Adj_Amt) as  hpadj FROM payhist AS a GROUP BY a.BT2, a.Tran_Type, a.VchNo;
-- VB6 Expression: "SELECT a.BT2, a.Tran_Type, a.VchNo, Sum(a.Adj_Amt) as " & " hpadj FROM payhist AS a GROUP BY a.BT2, a.Tran_Type, a.VchNo "

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
SELECT BT, TRAN_TYPE, VCHNO, REFNO, REFDATE from INF;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, TRAN_TYPE, VCHNO, VCHDATE, ACC_CODE, TRAN_AMT from INF;
-- VB6 Expression: "select BT, ID_NO, TRAN_TYPE, VCHNO, VCHDATE, ACC_CODE, " & "TRAN_AMT from INF"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, TRAN_TYPE, VCHNO, VCHDATE, TRAN_AMT, ACC_CODE, ADJ_AMT from BillHist;
-- VB6 Expression: "select BT, TRAN_TYPE, VCHNO, VCHDATE, TRAN_AMT, " & "ACC_CODE, ADJ_AMT from BillHist"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from OpPayHist;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select BT, ID_NO, ACC_CODE from EFF;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select * from PayHist;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, A.Id_No, A.Check_Sys, count(*) AS NOS from OpBill a group by a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, A.Id_No, A.Check_Sys having count(*) > 1;
-- VB6 Expression: "select a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & "A.Id_No, A.Check_Sys, count(*) AS NOS " & "from OpBill a " & "group by a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & "A.Id_No, A.Check_Sys " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
Me;
-- VB6 Expression: Me

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_0109a1f0 @ 0x0109a1f0]
select a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, A.Tran_Type, A.Check_Sys, count(*) AS NOS from OpPayHist a group by a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, A.Tran_Type, A.Check_Sys having count(*) > 1;
-- VB6 Expression: "select a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & "A.Tran_Type, A.Check_Sys, count(*) AS NOS " & "from OpPayHist a " & "group by a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & "A.Tran_Type, A.Check_Sys " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a2a30 @ 0x010a2a30]
Select * from AccBom Where len(trim(parent_code)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a2a30 @ 0x010a2a30]
select * from AccBom where (Parent_code) not in (select Acc_Code from AccMst);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a2a30 @ 0x010a2a30]
Select * from AccBom Where len(trim(compon_code)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a2a30 @ 0x010a2a30]
select * from AccBom where (Compon_code) not in (select Acc_Code from AccMst);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a2a30 @ 0x010a2a30]
select a.Compon_Code,count(*) AS NOS from ACCBOM a group by a.Compon_Code having count(*) > 1;
-- VB6 Expression: "select a.Compon_Code,count(*) AS NOS " & "from ACCBOM a " & "group by a.Compon_Code " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
Select acc_code,name from AccMst Where len(trim(Acc_code)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select a.Acc_Code,count(*) AS NOS from ACCMST a group by a.Acc_Code having count(*) > 1;
-- VB6 Expression: "select a.Acc_Code,count(*) AS NOS " & "from ACCMST a " & "group by a.Acc_Code " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select acc_Code,name from AccMst where (Acc_code) not in (select Compon_Code from AccBom);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
Select max(Acc_Code) as maxcode from AccMst where acc_Code <> 'A100000001';

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
Select * from Control where Prog_name ='ACCMST' and Series = 'A';

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
Select acc_code,name from AccMst Where len(trim(Name)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select a.Name,count(*) AS NOS from ACCMST a group by a.Name having count(*) > 1;
-- VB6 Expression: "select a.Name,count(*) AS NOS " & "from ACCMST a " & "group by a.Name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
Select acc_code,Name from AccMst Where len(trim(Acc_type)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select name,acc_type from AccMst where (Acc_type) not in (select Acc_Type from Acc_type);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select name,Grp_Flag from AccMst where (Grp_Flag <> 'Y' and Grp_Flag <> 'N');

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select acc_Code,name,Grp_flag from AccMst where (Grp_flag = 'Y' and  (acc_code) not in (select Parent_code from AccBom));

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select a.*,b.parent_code from accmst a, AccBom b where a.grp_flag =  'N' and a.acc_code = b.parent_code;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select name,op_Bal from AccMst where  op_bal < 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select sum(iif(Op_dbcr = 'D',op_Bal,0)) AS DBAMT,sum(iif(Op_dbcr = 'C',op_bal,0)) AS CRAMT from AccMst where grp_Flag = 'N';
-- VB6 Expression: "select sum(iif(Op_dbcr = 'D',op_Bal,0)) AS DBAMT," & "sum(iif(Op_dbcr = 'C',op_bal,0)) AS CRAMT from AccMst where grp_Flag = 'N'"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select name,Op_dbcr from AccMst where (Op_dbcr <> 'D' and Op_dbcr <> 'C');

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a3c70 @ 0x010a3c70]
select name,Sys_flag from AccMst where (Sys_flag <> 'Y' and Sys_flag <> 'N');

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a78c0 @ 0x010a78c0]
Select * from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a78c0 @ 0x010a78c0]
Select * from AddOns;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a87f0 @ 0x010a87f0]
Select * from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a87f0 @ 0x010a87f0]
Select * from Addr;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a91e0 @ 0x010a91e0]
Select * from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a91e0 @ 0x010a91e0]
Select * from Addr_Ship;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
Select * from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
Select * from Item;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
Select * from CatMast;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
Select * from UnitMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
[Recordset.Find] "Acc_Code = '${mField_64!acc_code_sl_tc}';
-- VB6 Expression: [Recordset.Find] "Acc_Code = '" & mField_64!acc_code_sl_tc & "'"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010a9be0 @ 0x010a9be0]
[Recordset.Find] "Acc_Code = '${mField_64!unit_code}';
-- VB6 Expression: [Recordset.Find] "Acc_Code = '" & mField_64!unit_code & "'"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ac1a0 @ 0x010ac1a0]
Select AgentCode,name from AgentMst Where len(trim(AgentCode)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ac1a0 @ 0x010ac1a0]
Select AgentCode,name from AgentMst Where len(trim(name)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ac1a0 @ 0x010ac1a0]
select a.AgentCode,name,count(*) AS NOS from Agentmst a group by a.AgentCode, a.name having count(*) > 1;
-- VB6 Expression: "select a.AgentCode,name,count(*) AS NOS " & "from Agentmst a " & "group by a.AgentCode, a.name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ad1b0 @ 0x010ad1b0]
Select CatNo,Cat_Desc from CatMast Where len(trim(CatNo)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ad1b0 @ 0x010ad1b0]
Select CatNo,Cat_Desc from CatMast Where len(trim(Cat_Desc)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ad1b0 @ 0x010ad1b0]
select a.CatNo,Cat_Desc,count(*) AS NOS from CatMast a group by a.CatNo,Cat_Desc having count(*) > 1;
-- VB6 Expression: "select a.CatNo,Cat_Desc,count(*) AS NOS " & "from CatMast a " & "group by a.CatNo,Cat_Desc " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ad1b0 @ 0x010ad1b0]
select a.CatNo,Cat_Desc,count(*) AS NOS from CatMast a group by a.CatNo, a.Cat_Desc having count(*) > 1;
-- VB6 Expression: "select a.CatNo,Cat_Desc,count(*) AS NOS " & "from CatMast a " & "group by a.CatNo, a.Cat_Desc " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ae210 @ 0x010ae210]
Select ColorNo,Color_Desc from ColorMst Where len(trim(ColorNo)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ae210 @ 0x010ae210]
Select ColorNo,Color_Desc from ColorMst Where len(trim(Color_Desc)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010ae210 @ 0x010ae210]
select a.ColorNo,Color_Desc,count(*) AS NOS from ColorMst a group by a.ColorNo, a.Color_Desc having count(*) > 1;
-- VB6 Expression: "select a.ColorNo,Color_Desc,count(*) AS NOS " & "from ColorMst a " & "group by a.ColorNo, a.Color_Desc " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010af400 @ 0x010af400]
Select TaxCode,Name from TaxCode Where len(trim(TaxCode)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010af400 @ 0x010af400]
select a.TaxCode,a.Name,count(*) AS NOS from TaxCode a group by a.TaxCode, a.name having count(*) > 1;
-- VB6 Expression: "select a.TaxCode,a.Name,count(*) AS NOS " & "from TaxCode a " & "group by a.TaxCode, a.name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010af400 @ 0x010af400]
select a.TaxCode,Name,count(*) AS NOS from TaxCode a group by a.TaxCode, a.name having count(*) > 1;
-- VB6 Expression: "select a.TaxCode,Name,count(*) AS NOS " & "from TaxCode a " & "group by a.TaxCode, a.name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010b0640 @ 0x010b0640]
Select Unit,Name from UnitMst Where len(trim(Unit)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010b0640 @ 0x010b0640]
Select Unit,Name from UnitMst Where len(trim(name)) = 0;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010b0640 @ 0x010b0640]
select a.Unit,a.Name,count(*) AS NOS from UnitMst a group by a.Unit, a.Name having count(*) > 1;
-- VB6 Expression: "select a.Unit,a.Name,count(*) AS NOS " & "from UnitMst a " & "group by a.Unit, a.Name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010b0640 @ 0x010b0640]
select a.Unit,a.Name,count(*) AS NOS from UnitMst a group by a.unit,a.name having count(*) > 1;
-- VB6 Expression: "select a.Unit,a.Name,count(*) AS NOS " & "from UnitMst a " & "group by a.unit,a.name " & "having count(*) > 1"

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010cfce0 @ 0x010cfce0]
select * from OpBill where (bt+Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010cfce0 @ 0x010cfce0]
select * from OpPayHist where (bt+Tran_Type) not in (select BT+Tran_type from TranType);

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010cfce0 @ 0x010cfce0]
select * from AccMst;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010cfce0 @ 0x010cfce0]
select * from OpBill;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010cfce0 @ 0x010cfce0]
select * from OpPayHist;

-- [Source: Forms/System_Admin_And_Company/FrmDignosis.frm :: Proc_010d6300 @ 0x010d6300]
Select * From Diagnosis where code <> 'A0001';

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ddad0 @ 0x011ddad0]
select a.*,b.name from accbom a, accmst b where a.parent_code not in (select acc_code from accmst )   and a.compon_code = b.acc_code and a.parent_code <> 'A000000000' order by b.name;
-- VB6 Expression: "select a.*,b.name from accbom a, accmst b " & "where a.parent_code not in (select acc_code from accmst ) " & "  and a.compon_code = b.acc_code and a.parent_code <> 'A000000000' " & "order by b.name"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
Select * from PayHist Where Disc_amt > 0;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
Select * from BillHist;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
Select * from Inf;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
Select * from JvXref;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
delete from jvxref;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
delete from inf where Bt = 'JV' and Tran_type = '00';

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011deac0 @ 0x011deac0]
delete from EFF where Bt = 'JV' and Tran_type = '00';

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e0160 @ 0x011e0160]
Update TRANTYPE SET dispacc = 0 where dispacc <> 0;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e0160 @ 0x011e0160]
Update TRANTYPE SET paymod = 0 where paymod <> 0;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e03b0 @ 0x011e03b0]
select bt,vchno,tran_type,sum(iif(dbcr = 'D',tran_amt,0)) as DAMT,sum(iif(dbcr = 'C',tran_amt,0)) as CAMT from eff where (bt = 'PU' or bt = 'SL') group by bt,vchno,tran_type having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'C',tran_amt,0));
-- VB6 Expression: "select bt,vchno,tran_type,sum(iif(dbcr = 'D',tran_amt,0)) as DAMT,sum(iif(dbcr = 'C',tran_amt,0)) as CAMT " & "from eff " & "where (bt = 'PU' or bt = 'SL') " & "group by bt,vchno,tran_type " & "having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'C',tran_amt,0))"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e03b0 @ 0x011e03b0]
select * from eff where bt = '${vVar_5c}'   and vchno = '${vVar_ac}'   and tran_type = '${vVar_ec}'   and dbcr = 'C' order by tran_amt desc;
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_5c & "' " & "  and vchno = '" & vVar_ac & "' " & "  and tran_type = '" & vVar_ec & "' " & "  and dbcr = 'C' " & "order by tran_amt desc"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e03b0 @ 0x011e03b0]
select * from eff where bt = '${vVar_5c}'   and vchno = '${vVar_ac}'   and tran_type = '${vVar_ec}'   and dbcr = 'D' order by tran_amt desc;
-- VB6 Expression: "select * from eff " & "where bt = '" & vVar_5c & "' " & "  and vchno = '" & vVar_ac & "' " & "  and tran_type = '" & vVar_ec & "' " & "  and dbcr = 'D' " & "order by tran_amt desc"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e1fe0 @ 0x011e1fe0]
select * from payhist;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e1fe0 @ 0x011e1fe0]
select id_no from inf where bt = '${rs_20!bt}'   and tran_type = '${rs_20!our_tran_type}'   and vchno = '${rs_20!our_vchno}';
-- VB6 Expression: "select id_no from inf " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!our_tran_type & "' " & "  and vchno = '" & rs_20!our_vchno & "' "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e1fe0 @ 0x011e1fe0]
select id_no from inf where bt = 'JV'   and tran_type = '${rs_20!our_tran_type}'   and vchno = '${rs_20!our_vchno}';
-- VB6 Expression: "select id_no from inf " & "where bt = 'JV' " & "  and tran_type = '" & rs_20!our_tran_type & "' " & "  and vchno = '" & rs_20!our_vchno & "' "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from uid;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from opbank;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from opbill;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update billhist set uid = ${CStr(rs_24!uid)} where bt = '${rs_30!bt}'   and tran_type = '${rs_30!tran_type}'   and vchno = '${rs_30!VchNo}';
-- VB6 Expression: "update billhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_30!bt & "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & rs_30!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update payhist set uid = ${CStr(rs_24!uid)} where bt2 = '${rs_30!bt}'   and tran_type = '${rs_30!tran_type}'   and vchno = '${rs_30!VchNo}';
-- VB6 Expression: "update payhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt2 = '" & rs_30!bt & "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & rs_30!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from opPayHist;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update payhist set our_uid = ${CStr(rs_24!uid)} where bt = '${rs_28!bt}'   and our_tran_type = '${rs_28!tran_type}'   and our_vchno = '${rs_28!VchNo}';
-- VB6 Expression: "update payhist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_28!bt & "' " & "  and our_tran_type = '" & rs_28!tran_type & "' " & "  and our_vchno = '" & rs_28!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from sauda order by saudadocno;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from inf where left(id_no,1) <> '9' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select * from inf " & "where left(id_no,1) <> '9' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Eff set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update EffLine set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update EffLine " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ExcPla set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type2 = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update ExcPla " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type2 = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update InfRem set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update InfRem " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and doc_no = '${rs_20!VchNo}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and doc_no = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PTH set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PTH " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PTL set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PTL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PTHL set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PTHL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PTHL1 set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PTHL1 " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PTLL set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PTLL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update BillHist set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update BillHist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PayHist set uid = ${CStr(rs_24!uid)} where bt2 = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PayHist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt2 = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update PayHist set our_uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and our_tran_type = '${rs_20!tran_type}'   and our_vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update PayHist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and our_tran_type = '" & rs_20!tran_type & "' " & "  and our_vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update INF set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '98'   and vchno = '${rs_20!VchNo}'   and id_no = '9${Mid(rs_20!id_no, 2, 9)}';
-- VB6 Expression: "update INF " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '98' " & "  and vchno = '" & rs_20!VchNo & "' " & "  and id_no = '9" & Mid(rs_20!id_no, 2, 9) & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update EFF set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '98'   and vchno = '${rs_20!VchNo}'   and id_no = '9${Mid(rs_20!id_no, 2, 9)}';
-- VB6 Expression: "update EFF " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '98' " & "  and vchno = '" & rs_20!VchNo & "' " & "  and id_no = '9" & Mid(rs_20!id_no, 2, 9) & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update TakaDet set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and vchno = '${rs_20!VchNo}';
-- VB6 Expression: "update TakaDet " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Receiptmst set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and receiptdocno = '${rs_20!VchNo}';
-- VB6 Expression: "update Receiptmst " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and receiptdocno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Receiptdet set uid = ${CStr(rs_24!uid)} where bt = '${rs_20!bt}'   and tran_type = '${rs_20!tran_type}'   and receiptdocno = '${rs_20!VchNo}';
-- VB6 Expression: "update Receiptdet " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and receiptdocno = '" & rs_20!VchNo & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Salmst set uid = ${CStr(rs_24!uid)} where saldocno = ${CStr(Val(rs_20!VchNo))};
-- VB6 Expression: "update Salmst " & "set uid = " & CStr(rs_24!uid) & " " & "where saldocno = " & CStr(Val(rs_20!VchNo)) & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Saldet set uid = ${CStr(rs_24!uid)} where saldocno = ${CStr(Val(rs_20!VchNo))};
-- VB6 Expression: "update Saldet " & "set uid = " & CStr(rs_24!uid) & " " & "where saldocno = " & CStr(Val(rs_20!VchNo)) & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from Issuemst order by issuedocno;
-- VB6 Expression: "select * from Issuemst " & "order by issuedocno"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update issuedet set uid = ${CStr(rs_24!uid)} where issuedocno = ${rs_14!issuedocno};
-- VB6 Expression: "update issuedet " & "set uid = " & CStr(rs_24!uid) & " " & "where issuedocno = " & rs_14!issuedocno

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from lrh order by format(lr_date,'yyyymmdd'),lr_no;
-- VB6 Expression: "select * from lrh " & "order by format(lr_date,'yyyymmdd'),lr_no"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from DesignMst order by designdocno;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update DesignDet set uid = ${CStr(rs_24!uid)} where designdocno = ${rs_14!designdocno};
-- VB6 Expression: "update DesignDet " & "set uid = " & CStr(rs_24!uid) & " " & "where designdocno = " & rs_14!designdocno & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update Designtaka set uid = ${CStr(rs_24!uid)} where designdocno = ${rs_14!designdocno};
-- VB6 Expression: "update Designtaka " & "set uid = " & CStr(rs_24!uid) & " " & "where designdocno = " & rs_14!designdocno & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from RecMst order by recdocno;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update RecDet set uid = ${CStr(rs_24!uid)} where recdocno = ${rs_14!recdocno};
-- VB6 Expression: "update RecDet " & "set uid = " & CStr(rs_24!uid) & " " & "where recdocno = " & rs_14!recdocno & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from CUTH order by doc_no;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update cutl set uid = ${CStr(rs_24!uid)} where doc_no = ${rs_14!doc_no};
-- VB6 Expression: "update cutl " & "set uid = " & CStr(rs_24!uid) & " " & "where doc_no = " & rs_14!doc_no & " "

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = 'CM'   and tran_type = '99'   and doc_no = '${rs_14!doc_no}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CM' " & "  and tran_type = '99' " & "  and doc_no = '" & rs_14!doc_no & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from JobIssue order by BillNo;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = 'JI'   and doc_no = '${rs_14!billno}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JI' " & "  and doc_no = '" & rs_14!billno & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from JobReceipt order by receiptNo;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = 'JR'   and doc_no = '${rs_14!receiptno}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JR' " & "  and doc_no = '" & rs_14!receiptno & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from production order by prod_doc_No;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = 'PR'   and tran_type = '01'   and doc_no = '${rs_14!prod_doc_no}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'PR' " & "  and tran_type = '01' " & "  and doc_no = '" & rs_14!prod_doc_no & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
select * from chh order by chno;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update chl set uid = ${CStr(rs_24!uid)} where bt = 'CH'   and tran_type = '00'   and chno = '${rs_14!chno}';
-- VB6 Expression: "update chl " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & "  and tran_type = '00' " & "  and chno = '" & rs_14!chno & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011e2c70 @ 0x011e2c70]
update ItemTrn set uid = ${CStr(rs_24!uid)} where bt = 'CH'   and tran_type = '00'   and doc_no = '${rs_14!chno}';
-- VB6 Expression: "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & "  and tran_type = '00' " & "  and doc_no = '" & rs_14!chno & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ece90 @ 0x011ece90]
select * from eff where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf);
-- VB6 Expression: "select * from eff " & "where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf)"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ece90 @ 0x011ece90]
select * from eff;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ece90 @ 0x011ece90]
select * from inf;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ef250 @ 0x011ef250]
select * from ptl order by bt,tran_type,vchno,line_no;
-- VB6 Expression: "select * from ptl " & "order by bt,tran_type,vchno,line_no"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ef250 @ 0x011ef250]
select * from ptll order by bt,tran_type,vchno,line_no,line;
-- VB6 Expression: "select * from ptll " & "order by bt,tran_type,vchno,line_no,line"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ef250 @ 0x011ef250]
select * from pthl order by bt,tran_type,vchno,line;
-- VB6 Expression: "select * from pthl " & "order by bt,tran_type,vchno,line"

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ef250 @ 0x011ef250]
select distinct bt,tran_type,vchno  from pthl;

-- [Source: Forms/System_Admin_And_Company/FrmNewSpUtility.frm :: Proc_011ef250 @ 0x011ef250]
select * from pth order by bt,tran_type,vchno;
-- VB6 Expression: "select * from pth " & "order by bt,tran_type,vchno"

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
update item set acc_code = '', acc_code_sl = '';

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01204ec0 @ 0x01204ec0]
Select Picture File..;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
select * from Company where companyno =;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
select * from control;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
select * from AccMst order by Name;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
Select * From Company;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
Select * From TranType;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_0120b810 @ 0x0120b810]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_0120bd40 @ 0x0120bd40]
[Recordset.Filter] "Name = '${Trim(mField_54)}';
-- VB6 Expression: [Recordset.Filter] "Name = '" & Trim(mField_54) & "'"

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_0120bd40 @ 0x0120bd40]
[Recordset.Filter] ";
-- VB6 Expression: [Recordset.Filter] ""

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_0120d230 @ 0x0120d230]
Select * from inf where bt = 'JV' and tran_type = '${ctl_314.Value}' order by vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'JV' and tran_type = '" & ctl_314.Value & "' " & "order by vchno"

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126ef60 @ 0x0126ef60]
delete from HelpNar where id = ${CStr(Val(0))};
-- VB6 Expression: "delete from HelpNar where id = " & CStr(Val(0))

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126f430 @ 0x0126f430]
Select * from HelpNar where shortkey = '${cbo_310.Text}';
-- VB6 Expression: "Select * from HelpNar where shortkey = '" & cbo_310.Text & "'"

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126f430 @ 0x0126f430]
insert into HelpNar(shortkey,Description,Fkey);

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126f430 @ 0x0126f430]
cbo_30c.Text;
-- VB6 Expression: cbo_30c.Text

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126f430 @ 0x0126f430]
update HelpNar set shortkey = ';

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_0126f430 @ 0x0126f430]
' where id =;

-- [Source: Forms/System_Admin_And_Company/FrmNarHelp.frm :: Proc_012700d0 @ 0x012700d0]
Select * from HelpNar;

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129c890 @ 0x0129c890]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129c890 @ 0x0129c890]
select * from remmst;

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129c890 @ 0x0129c890]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129c890 @ 0x0129c890]
order by remcode;

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129d6c0 @ 0x0129d6c0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129d6c0 @ 0x0129d6c0]
select * from remmstP;

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129d6c0 @ 0x0129d6c0]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/FrmDate.frm :: Proc_0129d6c0 @ 0x0129d6c0]
order by remcode;

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01528530 @ 0x01528530]
select * from ptl;

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01528530 @ 0x01528530]
select * from itemtrn where bt = '${mRsCheck!bt}'   and tran_type = '${mRsCheck!tran_type}'   and doc_no = '${mRsCheck!VchNo}'   and itemcode = ${mRsCheck!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & "  and tran_type = '" & mRsCheck!tran_type & "' " & "  and doc_no = '" & mRsCheck!VchNo & "' " & "  and itemcode = " & mRsCheck!itemcode & " "

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01528fd0 @ 0x01528fd0]
select * from ptl where bt = 'PU' order by id_no;

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01528fd0 @ 0x01528fd0]
select * from item where itemcode = ${mRsCheck!itemcode};
-- VB6 Expression: "select * from item " & "where itemcode = " & mRsCheck!itemcode

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01529520 @ 0x01529520]
select * from pth order by vch_date;

-- [Source: Forms/System_Admin_And_Company/frmstkUpd.frm :: Proc_01529520 @ 0x01529520]
select * from itemtrn where bt = '${mRsCheck!bt}'   and doc_no = '${mRsCheck!VchNo}'   and itemcode = ${mRsCheck!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & "  and doc_no = '" & mRsCheck!VchNo & "' " & "  and itemcode = " & mRsCheck!itemcode & " "

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
Select * from trantype where bt = 'SL' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "SL" & "' " & "order by bt,name"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from taxcode order by taxcode;

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from control where left(prog_name,5) = 'MRPTR';
-- VB6 Expression: "select * from control " & "where left(prog_name,5) = 'MRPTR'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from control;

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from inf where bt = 'SL';
-- VB6 Expression: "select * from inf " & "where bt = '" & "SL" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from eff where bt = 'SL';
-- VB6 Expression: "select * from eff " & "where bt = '" & "SL" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from pth where bt = 'SL';
-- VB6 Expression: "select * from pth " & "where bt = '" & "SL" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from ptl where bt = 'SL';
-- VB6 Expression: "select * from ptl " & "where bt = '" & "SL" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from pthl where bt = 'SL';
-- VB6 Expression: "select * from pthl " & "where bt = '" & "SL" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from addons;

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from accmst order by acc_code;
-- VB6 Expression: "select * from accmst " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from addr order by acc_code;
-- VB6 Expression: "select * from addr " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from accbom;

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from item where name = 'Item-1';
-- VB6 Expression: "select * from item " & "where name = 'Item-1'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select * from item where name = 'LABOUR';
-- VB6 Expression: "select * from item " & "where name = 'LABOUR'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182ab40 @ 0x0182ab40]
select desp_no,desp_date,party_code,grand_amt,discount_amt,packing_amt,sgst_amt,cgst_amt,igst_amt,net_amt from odh where (purge is null or purge = ' ')   and to_char(desp_date ,'yyyymm') >= '201404'  order by to_char(desp_date ,'yyyymmdd'),desp_no;
-- VB6 Expression: "select desp_no,desp_date,party_code,grand_amt,discount_amt,packing_amt,sgst_amt,cgst_amt,igst_amt,net_amt " & "from odh " & "where (purge is null or purge = ' ') " & "  and to_char(desp_date ,'yyyymm') >= '201404' " & " " & "order by to_char(desp_date ,'yyyymmdd'),desp_no "

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182c760 @ 0x0182c760]
select * from odh where desp_no = '';
-- VB6 Expression: "select * from odh " & "where desp_no = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_0182e940 @ 0x0182e940]
select * from billhist where bt = '${mField_c4}'   and tran_type = ''   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = '" & mField_c4 & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransferSL.frm :: Proc_01836400 @ 0x01836400]
[Recordset.Find] "addons = ${0!no_1};
-- VB6 Expression: [Recordset.Find] "addons = " & 0!no_1

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_01845ab0 @ 0x01845ab0]
[Recordset.Find] "NAME = '${ctl_36c.Value}';
-- VB6 Expression: [Recordset.Find] "NAME = '" & ctl_36c.Value & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
Select * from trantype where bt = 'PU' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "PU" & "' " & "order by bt,name"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
Select * from trantype where bt = 'DN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'DN' " & "order by bt,name"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from taxcode order by taxcode;

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
Select * from accmst where grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from control where left(prog_name,5) = 'MRPTR';
-- VB6 Expression: "select * from control " & "where left(prog_name,5) = 'MRPTR'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from control where prog_name = 'ITEM';

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from inf where bt = 'PU';
-- VB6 Expression: "select * from inf " & "where bt = '" & "PU" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from eff where bt = 'PU';
-- VB6 Expression: "select * from eff " & "where bt = '" & "PU" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from pth where bt = 'PU';
-- VB6 Expression: "select * from pth " & "where bt = '" & "PU" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from ptl where bt = 'PU';
-- VB6 Expression: "select * from ptl " & "where bt = '" & "PU" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from pthl where bt = 'PU';
-- VB6 Expression: "select * from pthl " & "where bt = '" & "PU" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from addons;

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from accmst order by acc_code;
-- VB6 Expression: "select * from accmst " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from addr order by acc_code;
-- VB6 Expression: "select * from addr " & "order by acc_code"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from accbom;

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select * from item where name = 'PURCHASE OF GOODS';
-- VB6 Expression: "select * from item " & "where name = 'PURCHASE OF GOODS'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018475c0 @ 0x018475c0]
select challan_serial,party_code,blf_doc_no,bill_no,bill_date,bill_amt,db_doc_no,debit_amt from blh where acc_send_date is not null   and blf_doc_no is not null   and (xflag is null or xflag = ' ')  and to_char(bill_date ,'yyyymm') >= '201804' order by blf_doc_no;
-- VB6 Expression: "select challan_serial,party_code,blf_doc_no,bill_no,bill_date,bill_amt,db_doc_no,debit_amt " & "from blh " & "where acc_send_date is not null " & "  and blf_doc_no is not null " & "  and (xflag is null or xflag = ' ')" & "  and to_char(bill_date ,'yyyymm') >= '201804' " & "order by blf_doc_no"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_018493f0 @ 0x018493f0]
select * from control where series = 'MRP-U';
-- VB6 Expression: "select * from control " & "where series = 'MRP-U'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_01849800 @ 0x01849800]
select * from blh where challan_serial = '';
-- VB6 Expression: "select * from blh " & "where challan_serial = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select sum(bil_qnty)bilqty from bll where challan_serial = '';
-- VB6 Expression: "select sum(bil_qnty)bilqty from bll " & "where challan_serial = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select * from billhist where bt = '${mField_d8}'   and tran_type = ''   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = '" & mField_d8 & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select distinct a.rec_no,a.item_code,a.bil_rate,bil_qnty,a.item_code||'-'||b.name itemname,b.unit from bll a, imm b where challan_serial = '${ctl_384.Value}'   and a.item_code = b.item_code;
-- VB6 Expression: "select distinct a.rec_no,a.item_code,a.bil_rate,bil_qnty,a.item_code||'-'||b.name itemname,b.unit " & "from bll a, imm b " & "where challan_serial = '" & ctl_384.Value & "' " & "  and a.item_code = b.item_code "

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select * from item where name = '${Left(0, 40)}';
-- VB6 Expression: "select * from item " & "where name = '" & Left(0, 40) & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select * from unitmst where unit = '';
-- VB6 Expression: "select * from unitmst " & "where unit = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select * from item where name = 'PURCHASE OF GOODS';
-- VB6 Expression: "select * from item " & "where name = 'PURCHASE OF GOODS'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0184c1c0 @ 0x0184c1c0]
select * from billhist where bt = 'CN'   and tran_type = ''   and vchno = '';
-- VB6 Expression: "select * from billhist " & "where bt = '" & "CN" & "' " & "  and tran_type = '" & "' " & "  and vchno = '" & "'"

-- [Source: Forms/System_Admin_And_Company/frmAccTransfer.frm :: Proc_0185a390 @ 0x0185a390]
[Recordset.Find] "addons = ${0!no_1};
-- VB6 Expression: [Recordset.Find] "addons = " & 0!no_1

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_01885740 @ 0x01885740]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_01885740 @ 0x01885740]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_01885740 @ 0x01885740]
where a.acc_code = b.acc_code;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_01885740 @ 0x01885740]
order by format(vchdate,'yyyymmdd'),vchno,refno;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_01886a60 @ 0x01886a60]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_018878f0 @ 0x018878f0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_018878f0 @ 0x018878f0]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_018878f0 @ 0x018878f0]
where bt2 = ';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
Select * from trantype;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
where bt = ';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
order by bt,name;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
Select * from accmst;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
where (acc_type <= '04' or acc_type = '51' or acc_type = '52');

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
order by name;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
where (acc_type = '02' or acc_type = '01';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
where (acc_type = ';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
where grp_flag <> 'Y';

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
Select * from inf;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188d800 @ 0x0188d800]
order by  format(vchdate,'yyyymmdd'),bt,tran_type,vchno,format(entry_date,'yyyymmddhhmmss'),format(vchdate,'yyyymmdd'),bt,tran_type,vchno;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188ead0 @ 0x0188ead0]
[Recordset.Find] "id_no = '${mField_54}';
-- VB6 Expression: [Recordset.Find] "id_no = '" & mField_54 & "'"

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188ead0 @ 0x0188ead0]
[Recordset.Find] "tran_type = '${mRs!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mRs!tran_type & "'"

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188ead0 @ 0x0188ead0]
[Recordset.Find] "vchno = '${cbo_VchNo.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_VchNo.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188f7b0 @ 0x0188f7b0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188f7b0 @ 0x0188f7b0]
select * from trantypeser;

-- [Source: Forms/System_Admin_And_Company/frmBookTransfer.frm :: Proc_0188f7b0 @ 0x0188f7b0]
where bt = ';
