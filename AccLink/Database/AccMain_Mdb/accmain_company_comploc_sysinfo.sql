-- =============================================================================
-- accmain.mdb — Multi-Company, Location & System Info SQL Queries (Password: ACCADMIN)
-- Tables: company, comploc, sysinfo
-- Total Reconstructed SQL Logic Entries: 90
-- =============================================================================

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071deb0 @ 0x0071deb0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071deb0 @ 0x0071deb0]
select * from comploc where companyno = ${chk_30c.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_30c.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmTaxMast.frm :: Proc_0071fd80 @ 0x0071fd80]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007b81b0 @ 0x007b81b0]
select * from comploc where companyno = ${chk_3f0.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_3f0.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmMaster1Com.frm :: Proc_007c2cf0 @ 0x007c2cf0]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fb690 @ 0x007fb690]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007fb690 @ 0x007fb690]
select * from comploc where companyno = ${chk_318.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_318.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmGrp.frm :: Proc_007ff0e0 @ 0x007ff0e0]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008ae2d0 @ 0x008ae2d0]
select * from COMPLOC where companyno = ${ctl_468!companyno} order by LAST_ACCESS DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & ctl_468!companyno & " " & "order by LAST_ACCESS DESC"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b12a0 @ 0x008b12a0]
select * from comploc where companyno = ${mRs!companyno};
-- VB6 Expression: "select * from comploc " & "where companyno = " & mRs!companyno

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b3f90 @ 0x008b3f90]
select * from sysinfo where code = 2;
-- VB6 Expression: "select * from sysinfo " & "where code = 2"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b6bc0 @ 0x008b6bc0]
select * from COMPLOC where companyno = ${mRs!companyno} order by LAST_ACCESS DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & mRs!companyno & " order by LAST_ACCESS DESC"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b7f90 @ 0x008b7f90]
select * from sysinfo where code = 100;
-- VB6 Expression: "select * from sysinfo " & "where code = 100"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from COMPLOC where companyno = Please Enter Resp. Person order by LAST_ACCESS DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & "Please Enter Resp. Person" & " order by LAST_ACCESS DESC"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from COMPLOC;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b8f80 @ 0x008b8f80]
select * from sysinfo where code = 2;
-- VB6 Expression: "select * from sysinfo " & "where code = 2"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
select * from sysinfo where code = 50;
-- VB6 Expression: "select * from sysinfo " & "where code = 50"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
select * from sysinfo where code = 100;
-- VB6 Expression: "select * from sysinfo " & "where code = 100"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
select * from COMPLOC where companyno = ${mRs!companyno} order by firstdate DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & mRs!companyno & " order by firstdate DESC"

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008c5040 @ 0x008c5040]
select * from sysinfo order by code;

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008cd860 @ 0x008cd860]
select * from comploc where companyno = ${mField_44!companyno}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & mField_44!companyno & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmCatMst.frm :: Proc_008d08f0 @ 0x008d08f0]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmMill.frm :: Proc_00909f50 @ 0x00909f50]
select * from comploc where companyno = ${vVar_54};
-- VB6 Expression: "select * from comploc " & "where companyno = " & vVar_54

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from sysinfo order by code;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from COMPLOC where companyno = Company NO Not Found In ACCMAIN order by LAST_ACCESS DESC\dbf\ACCURATEYEAREND.MDB;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & " order by LAST_ACCESS DESC" & "\dbf\ACCURATEYEAREND.MDB"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a0dc70 @ 0x00a0dc70]
select * from COMPLOC where companyno = Company NO Not Found In ACCMAIN order by LAST_ACCESS DESC\dbf\${mField_9c}'select * from COMPLOC where companyno = Company NO Not Found In ACCMAIN order by LAST_ACCESS DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & " order by LAST_ACCESS DESC" & "\dbf\" & mField_9c & "'" & "select * from COMPLOC " & "where companyno = " & "Company NO Not Found In ACCMAIN" & " order by LAST_ACCESS DESC"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a17270 @ 0x00a17270]
select * from sysinfo where code = 2;
-- VB6 Expression: "select * from sysinfo " & "where code = 2"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a29550 @ 0x00a29550]
select * from comploc where companyno = " & CStr("select * from comploc where companyno = ") & "   and location = '${cbo_user_name.Text}';
-- VB6 Expression: "select * from comploc " & "where companyno = " & CStr("select * from comploc " & "where companyno = ") & " " & "  and location = '" & cbo_user_name.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2b0e0 @ 0x00a2b0e0]
select * from sysinfo;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2b0e0 @ 0x00a2b0e0]
select * from comploc;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2bf00 @ 0x00a2bf00]
select * from comploc order by companyno;

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a40b30 @ 0x00a40b30]
select * from comploc where companyno = ${chk_3e8.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_3e8.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmMaster.frm :: Proc_00a4b0c0 @ 0x00a4b0c0]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a77cb0 @ 0x00a77cb0]
select * from comploc where companyno = ${chk_3d4.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_3d4.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmMaster1.frm :: Proc_00a813a0 @ 0x00a813a0]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_e8, "yyyymmdd") & "'   and companyno = ${vVar_138};
-- VB6 Expression: "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_e8, "yyyymmdd") & "' " & "  and companyno = " & vVar_138

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStandCM.frm :: Proc_00aa45f0 @ 0x00aa45f0]
insert into ldr1 values('' " & Val("select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' ") & ",  'select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_e8, "yyyymmdd") & "', '${vVar_138}');
-- VB6 Expression: "insert into ldr1 values('" & "'" & " " & Val("select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' ") & ",  '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_e8, "yyyymmdd") & "', '" & vVar_138 & "')"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb2d30 @ 0x00bb2d30]
select * from comploc where companyno = ${chk_mst_flag!companyno}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmTransport.frm :: Proc_00bb6300 @ 0x00bb6300]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c94970 @ 0x00c94970]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c94970 @ 0x00c94970]
select * from comploc where companyno = ${chk_30c.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_30c.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmUnit.frm :: Proc_00c96840 @ 0x00c96840]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from sysinfo order by code;

-- [Source: Forms/Masters/frmOPT.frm :: Proc_00d66370 @ 0x00d66370]
select * from COMPLOC where companyno = ${vVar_70} order by LAST_ACCESS DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & vVar_70 & " order by LAST_ACCESS DESC"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from sysinfo where code = 83;
-- VB6 Expression: "select * from sysinfo " & "where code = 83"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00de0fe0 @ 0x00de0fe0]
select * from COMPLOC where companyno = " & CStr("select * from COMPLOC where companyno = ") & " order by firstdate DESC;
-- VB6 Expression: "select * from COMPLOC " & "where companyno = " & CStr("select * from COMPLOC " & "where companyno = ") & " order by firstdate DESC"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e28400 @ 0x00e28400]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e28400 @ 0x00e28400]
select * from comploc where companyno = ${chk_mst_flag!companyno}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_mst_flag!companyno & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmAddonOth.frm :: Proc_00e2ac10 @ 0x00e2ac10]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef70c0 @ 0x00ef70c0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00ef70c0 @ 0x00ef70c0]
select * from comploc where companyno = ${chk_344.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_344.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmAddon.frm :: Proc_00efc490 @ 0x00efc490]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f08260 @ 0x00f08260]
select * from comploc where companyno = ${chk_360.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_360.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmImm.frm :: Proc_00f0f510 @ 0x00f0f510]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010ee700 @ 0x010ee700]
select * from comploc where companyno = ${chk_3fc.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_3fc.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Proc_010f7fb0 @ 0x010f7fb0]
select * from comploc where companyno = ${chk_3fc.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_3fc.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmMasterCom.frm :: Form_Load @ 0x01100a90]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113b2d0 @ 0x0113b2d0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113b2d0 @ 0x0113b2d0]
select * from comploc where companyno = ${chk_344.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_344.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmAgent.frm :: Proc_0113e640 @ 0x0113e640]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Delete from SysInfo where code =;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Select * from sysinfo where code = 83;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Select * from sysinfo where code = 81;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Select * from sysinfo where code = 97;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Select * from sysinfo where code = 98;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_011fbe80 @ 0x011fbe80]
Select * from sysinfo where code = 99;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
select * from sysinfo;

-- [Source: Forms/System_Admin_And_Company/FrmSetupNew.frm :: Proc_01205110 @ 0x01205110]
Select * from sysinfo where code =;

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a5880 @ 0x012a5880]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a5880 @ 0x012a5880]
select * from comploc where companyno = ${chk_mst_flag.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_mst_flag.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmSizeMst.frm :: Proc_012a7650 @ 0x012a7650]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320ea0 @ 0x01320ea0]
update comploc set mst_flag = '0';

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01320ea0 @ 0x01320ea0]
select * from comploc where companyno = ${chk_mst_flag.Value}   and location = '';
-- VB6 Expression: "select * from comploc " & "where companyno = " & chk_mst_flag.Value & " " & "  and location = '" & "'"

-- [Source: Forms/Masters/frmTaxCode.frm :: Proc_01322c70 @ 0x01322c70]
select a.*, b.location,b.mst_flag from company a, comploc b where a.companyno = b.companyno order by a.companyno,b.location;
-- VB6 Expression: "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & "where a.companyno = b.companyno " & "order by a.companyno,b.location"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "'   and companyno = ${vVar_1d8};
-- VB6 Expression: "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' " & "  and companyno = " & vVar_1d8

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "'   and vchno = 'select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' '   and acc_code2 = '${vVar_1f8}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & "  and vchno = '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_1f8 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_013374d0 @ 0x013374d0]
select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "'   and tran_type = 'select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' '   and line_no = ${IIf(0 = vVar_1f8, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_30) & "' " & "  and tran_type = '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_188, "yyyymmdd") & "' " & "' " & "  and line_no = " & IIf(0 = vVar_1f8, 1, 0)

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "'   and companyno = ${vVar_1f4};
-- VB6 Expression: "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' " & "  and companyno = " & vVar_1f4

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from eff where bt = ''   and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "'   and vchno = 'select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' '   and acc_code2 = '${vVar_214}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and tran_type = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and vchno = '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and acc_code2 = '" & vVar_214 & "'"

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmLdrPrnTreeCM.frm :: Proc_01349480 @ 0x01349480]
select * from effline where bt = ''   and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "'   and tran_type = 'select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' '   and line_no = ${IIf(0 = vVar_214, 1, 0)};
-- VB6 Expression: "select * from effline " & "where bt = '" & "' " & "  and vchno = '" & ("*From " = Left(0, 6) And "JV" <> vVar_278) & "' " & "  and tran_type = '" & "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_1a4, "yyyymmdd") & "' " & "' " & "  and line_no = " & IIf(0 = vVar_214, 1, 0)

-- [Source: Forms/Masters/frmColRepAddon.frm :: Proc_013eb510 @ 0x013eb510]
select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_260, "yyyymmdd") & "'   and companyno = ${msf_300!companyno};
-- VB6 Expression: "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_260, "yyyymmdd") & "' " & "  and companyno = " & msf_300!companyno

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018259c0 @ 0x018259c0]
select * from comploc where companyno = " & CStr("select * from comploc where companyno = ") & " order by location;
-- VB6 Expression: "select * from comploc " & "where companyno = " & CStr("select * from comploc " & "where companyno = ") & " " & "order by location"

-- [Source: Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm :: Proc_0183dcd0 @ 0x0183dcd0]
select * from comploc where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "'   and format(lastdate,'yyyymmdd') = '" & Format(vVar_c0, "yyyymmdd") & "'   and companyno = ${vVar_110};
-- VB6 Expression: "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & Format(vVar_c0, "yyyymmdd") & "' " & "  and companyno = " & vVar_110
