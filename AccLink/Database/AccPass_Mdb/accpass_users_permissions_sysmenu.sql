-- =============================================================================
-- AccPass.Mdb — User Authentication, Form Rights & Menu Security SQL Queries (Password: accpass0)
-- Tables: pass, passline, sysmenu
-- Total Reconstructed SQL Logic Entries: 28
-- =============================================================================

-- [Source: Modules/MainModule.bas :: CheckUserFormRights @ 0x0070b100]
select * from passline;

-- [Source: Modules/MainModule.bas :: ApplyMenuSecurity @ 0x0070b7c0]
select * from pass where companyno = " & CStr("select * from pass where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}';
-- VB6 Expression: "select * from pass " & "where companyno = " & CStr("select * from pass " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "'"

-- [Source: Modules/MainModule.bas :: ApplyMenuSecurity @ 0x0070b7c0]
select * from passline where companyno = ${CStr(vVar_24)}   and location = '${Left(Right(gDataPath, 5), 4)}';
-- VB6 Expression: "select * from passline " & "where companyno = " & CStr(vVar_24) & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "'"

-- [Source: Modules/MainModule.bas :: ApplyMenuSecurity @ 0x0070b7c0]
select * from sysmenu order by menu_no,form_no;

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b6bc0 @ 0x008b6bc0]
delete from pass where companyno = ${mRs!companyno};
-- VB6 Expression: "delete from pass " & "where companyno = " & mRs!companyno & " "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008b6bc0 @ 0x008b6bc0]
delete from passline where companyno = ${mRs!companyno};
-- VB6 Expression: "delete from passline " & "where companyno = " & mRs!companyno & " "

-- [Source: Forms/System_Admin_And_Company/frmCompany.frm :: Proc_008bf9c0 @ 0x008bf9c0]
select * from pass where companyno = " & CStr("select * from pass where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}';
-- VB6 Expression: "select * from pass " & "where companyno = " & CStr("select * from pass " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a287f0 @ 0x00a287f0]
select * from sysmenu;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a287f0 @ 0x00a287f0]
select * from passline;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a29550 @ 0x00a29550]
select * from sysmenu;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a29550 @ 0x00a29550]
select * from passline;

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a29550 @ 0x00a29550]
delete from pass where companyno = ${rs_2c!companyno}   and location = '${rs_2c!location}'   and user_name = 'SYSTEM';
-- VB6 Expression: "delete from pass " & "where companyno = " & rs_2c!companyno & " " & "  and location = '" & rs_2c!location & "' " & "  and user_name = 'SYSTEM'"

-- [Source: Forms/System_Admin_And_Company/frmYearEnd.frm :: Proc_00a29550 @ 0x00a29550]
delete from passline where companyno = ${rs_2c!companyno}   and location = '${rs_2c!location}'   and user_name = 'SYSTEM';
-- VB6 Expression: "delete from passline " & "where companyno = " & rs_2c!companyno & " " & "  and location = '" & rs_2c!location & "' " & "  and user_name = 'SYSTEM'"

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2bf00 @ 0x00a2bf00]
select * from sysmenu;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2bf00 @ 0x00a2bf00]
select * from passline;

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2bf00 @ 0x00a2bf00]
delete from pass where companyno = ${rs_30!companyno}   and location = '${rs_30!location}'   and user_name = 'SYSTEM';
-- VB6 Expression: "delete from pass " & "where companyno = " & rs_30!companyno & " " & "  and location = '" & rs_30!location & "' " & "  and user_name = 'SYSTEM'"

-- [Source: Forms/System_Admin_And_Company/frmCreatSysMenu.frm :: Proc_00a2bf00 @ 0x00a2bf00]
delete from passline where companyno = ${rs_30!companyno}   and location = '${rs_30!location}'   and user_name = 'SYSTEM';
-- VB6 Expression: "delete from passline " & "where companyno = " & rs_30!companyno & " " & "  and location = '" & rs_30!location & "' " & "  and user_name = 'SYSTEM'"

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b7bd20 @ 0x00b7bd20]
select * from pass where companyno = " & CStr("select * from pass where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}' order by user_name;
-- VB6 Expression: "select * from pass " & "where companyno = " & CStr("select * from pass " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "order by user_name"

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b7bd20 @ 0x00b7bd20]
select * from PassLine where companyno = " & CStr("select * from PassLine where companyno = ") & " and location = '${Left(Right(gDataPath, 5), 4)}' order by user_name;
-- VB6 Expression: "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & "where companyno = ") & " " & "and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "order by user_name"

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b7bd20 @ 0x00b7bd20]
select * from sysmenu order by menu_no,form_no;
-- VB6 Expression: "select * from sysmenu " & "order by menu_no,form_no"

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b7dc10 @ 0x00b7dc10]
delete from passline where companyno = ${CStr(vVar_20)}   and location = '${Left(Right(gDataPath, 5), 4)}'   and user_name = '${cbo_user_name.Text}';
-- VB6 Expression: "delete from passline " & "where companyno = " & CStr(vVar_20) & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & cbo_user_name.Text & "'"

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b80920 @ 0x00b80920]
select * from pass where ucase(user_name) = '${UCase(cbo_user_name)}'   and companyno = ${cbo_user_name}   and location = '${Left(Right(gDataPath, 5), 4)}';
-- VB6 Expression: "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & "' " & "  and companyno = " & cbo_user_name & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' "

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b81940 @ 0x00b81940]
select * from pass where ucase(user_name) = '${UCase(cbo_user_name)}'   and companyno = ${UCase(cbo_user_name)}   and location = '${Left(Right(gDataPath, 5), 4)}';
-- VB6 Expression: "select * from pass " & "where ucase(user_name) = '" & UCase(cbo_user_name) & "' " & "  and companyno = " & UCase(cbo_user_name) & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' "

-- [Source: Forms/System_Admin_And_Company/frmPass.frm :: Proc_00b81ed0 @ 0x00b81ed0]
select * from PassLine where companyno = " & CStr("select * from PassLine where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}'   and user_name = '${mRs!user_name}';
-- VB6 Expression: "select * from PassLine " & "where companyno = " & CStr("select * from PassLine " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & mRs!user_name & "'"

-- [Source: Forms/System_Admin_And_Company/frmPasswordChange.frm :: Proc_00b83f30 @ 0x00b83f30]
select * from passline where companyno = ${CStr(vVar_18)}   and location = '${Left(Right(gDataPath, 5), 4)}'   and user_name = '${gUserName}';
-- VB6 Expression: "select * from passline " & "where companyno = " & CStr(vVar_18) & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & gUserName & "' "

-- [Source: Forms/System_Admin_And_Company/frmPasswordChange.frm :: Proc_00b846b0 @ 0x00b846b0]
select * from pass where companyno = " & CStr("select * from pass where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}'   and user_name = '${gUserName}';
-- VB6 Expression: "select * from pass " & "where companyno = " & CStr("select * from pass " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & gUserName & "' "

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00deedc0 @ 0x00deedc0]
select * from passline where companyno = " & CStr("select * from passline where companyno = ") & "   and location = '${Left(Right(gDataPath, 5), 4)}'   and user_name = '${gUserName}';
-- VB6 Expression: "select * from passline " & "where companyno = " & CStr("select * from passline " & "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & "' " & "  and user_name = '" & gUserName & "'"

-- [Source: Forms/System_Admin_And_Company/MDIMainAcc.frm :: Proc_00df9e20 @ 0x00df9e20]
select * from sysmenu;
