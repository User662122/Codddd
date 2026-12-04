-- =============================================================================
-- Textile Mill, Twisting (TWS), Embroidery (EMB), Yarn, Taka, Job-Work & Challan SQL Queries
-- Manufacturing, Challan, Lot Costing & Stock Movement SQL logic
-- Total Reconstructed SQL Logic Entries: 511
-- =============================================================================

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_00749ee0 @ 0x00749ee0]
[Recordset.Find] "parent_code = '${0!acc_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & 0!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074a8a0 @ 0x0074a8a0]
select * from AccMst order by name;
-- VB6 Expression: "select * from AccMst " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074aa60 @ 0x0074aa60]
select * from accbom Order by parent_code,compon_code;
-- VB6 Expression: "select * from accbom " & "Order by parent_code,compon_code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074aa60 @ 0x0074aa60]
[Recordset.Find] "acc_code = '${mField_60}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mField_60 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074aa60 @ 0x0074aa60]
[Recordset.Find] "parent_code = '${mField_60}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & mField_60 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074aa60 @ 0x0074aa60]
[Recordset.Find] "acc_code = '${rs_78!compon_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & rs_78!compon_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074aa60 @ 0x0074aa60]
[Recordset.Find] "parent_code = '${rs_78!compon_code}';
-- VB6 Expression: [Recordset.Find] "parent_code = '" & rs_78!compon_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074dfd0 @ 0x0074dfd0]
select * from accbom Order by compon_code,parent_code;
-- VB6 Expression: "select * from accbom " & "Order by compon_code,parent_code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074dfd0 @ 0x0074dfd0]
[Recordset.Find] "compon_code = '${mField_60}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mField_60 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPli.frm :: Proc_0074dfd0 @ 0x0074dfd0]
[Recordset.Find] "compon_code = '${mRs!parent_code}';
-- VB6 Expression: [Recordset.Find] "compon_code = '" & mRs!parent_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079e7b0 @ 0x0079e7b0]
select tran_date,bt,doc_no,doc_date,tran_qty from itemtrn where itemcode = ${ctl_334.Value}   and format(tran_date,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' order by tran_date,doc_no;
-- VB6 Expression: "select tran_date,bt,doc_no,doc_date,tran_qty " & "from itemtrn " & "where itemcode = " & ctl_334.Value & " " & "  and format(tran_date,'yyyymmdd') >= '" & Format(ctl_330.Text, "yyyymmdd") & "' " & "order by tran_date,doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select tran_date,bt,doc_no,doc_date,tran_qty from itemtrn where itemcode = ${ctl_334.Value}   and bt = 'PU' order by tran_date,doc_no;
-- VB6 Expression: "select tran_date,bt,doc_no,doc_date,tran_qty " & "from itemtrn " & "where itemcode = " & ctl_334.Value & " " & "  and bt = 'PU' " & "order by tran_date,doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select a.*,b.refno,b.refdate,b.vchdate,c.name from ptl a, pth b, accmst c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_334.Value}   and (a.bt = 'PU' or a.bt = 'MA') order by format(b.refdate,'yyyymmdd'),b.refno;
-- VB6 Expression: "select a.*,b.refno,b.refdate,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'PU' or a.bt = 'MA') " & "order by format(b.refdate,'yyyymmdd'),b.refno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select b.refdate,b.refno,a.*,b.vchdate,c.name from ptl a, pth b, accmst c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_334.Value}   and a.bt = 'PU' Union select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name from ptl a, pth b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno    and a.itemcode = ${ctl_334.Value}   and a.bt = 'MA' order by 1,2;
-- VB6 Expression: "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & "  and a.bt = 'PU' " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_334.Value & " " & "  and a.bt = 'MA' " & "order by 1,2"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select * from pthl where bt = '${mRsCheck!bt}'   and id_no = '${mRsCheck!id_no}';
-- VB6 Expression: "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & mRsCheck!id_no & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select a.*,b.refno,b.refdate,b.vchdate,c.name from ptl a, pth b, accmst c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_334.Value}   and (a.bt = 'SL' or a.bt = 'ML') order by format(b.refdate,'yyyymmdd'),b.refno;
-- VB6 Expression: "select a.*,b.refno,b.refdate,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'SL' or a.bt = 'ML') " & "order by format(b.refdate,'yyyymmdd'),b.refno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_0079f8f0 @ 0x0079f8f0]
select b.refdate,b.refno,a.*,b.vchdate,c.name from ptl a, pth b, accmst c Where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_334.Value}   and (a.bt = 'SL') Union select b.refdate,b.refno,a.*,b.vchdate, 'ML' as Name from ptl a, pth b Where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and a.itemcode = ${ctl_334.Value}   and (a.bt = 'ML') order by 1,2;
-- VB6 Expression: "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'SL') " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'ML' as Name " & "from ptl a, pth b " & "Where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.itemcode = " & ctl_334.Value & " " & "  and (a.bt = 'ML') " & "order by 1,2"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(fieldname) = 'SGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'SGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(name) = 'SGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'SGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(fieldname) = 'CGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'CGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(name) = 'CGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'CGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(fieldname) = 'IGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'IGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(name) = 'IGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'IGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(fieldname) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'GVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(name) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'GVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(fieldname) = 'ADDVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'ADDVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from addons where trim(name) = 'ADD VAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'ADD VAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from accmst order by acc_Code;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhi.frm :: Proc_007a6b70 @ 0x007a6b70]
select * from item order by name;
-- VB6 Expression: "select * from item " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(a.vchdate,'YYYYMM') as [YYYYMM],        format(a.vchdate,'MMMM - YY') as [MMMM-YY],        sum(a.goodamt) as [GROSS],sum(a.addamt) as [ADD] ,sum(a.lessamt) as [LESS],        sum(a.netamt) as [NET], sum(b.SGST) as [SGST],        sum(b.CGST) as [CGST], sum(b.IGST) as [IGET]  from pth a, querAddonPthlPthCrossTab b where a.bt = '" & IIf(0, "PU", "SL") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno;
-- VB6 Expression: "select format(a.vchdate,'YYYYMM') as [YYYYMM], " & "       format(a.vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(a.goodamt) as [GROSS],sum(a.addamt) as [ADD] ,sum(a.lessamt) as [LESS], " & "       sum(a.netamt) as [NET], sum(b.SGST) as [SGST], " & "       sum(b.CGST) as [CGST], sum(b.IGST) as [IGET] " & " " & "from pth a, querAddonPthlPthCrossTab b " & "where a.bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) from pth where bt = '" & IIf(0, "PU", "SL") & "' group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') Union select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) from pth where bt = '" & IIf(0, "PU", "SL") & "' group by format(a.vchdate,'YYYYMM'),format(a.vchdate,'MMMM - YY') Union select '999999','TOTAL ',sum(a.goodamt),sum(a.addamt),sum(a.lessamt),sum(a.netamt), sum(b.SGST), sum(b.CGST), sum(b.IGST)  from pth a, querAddonPthlPthCrossTab b where a.bt = '" & IIf(0, "PU", "SL") & "'   and a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno;
-- VB6 Expression: "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "group by format(a.vchdate,'YYYYMM'),format(a.vchdate,'MMMM - YY') " & "Union " & "select '999999','TOTAL ',sum(a.goodamt),sum(a.addamt),sum(a.lessamt),sum(a.netamt), sum(b.SGST), sum(b.CGST), sum(b.IGST) " & " " & "from pth a, querAddonPthlPthCrossTab b " & "where a.bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) from pth where bt = '" & IIf(0, "PU", "SL") & "' group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') Union select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) from pth where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = '${mRsCheck!tran_type}'   and a.tran_type = '${mRsCheck!tran_type}' order by 1;
-- VB6 Expression: "select format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY'),sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & "select '999999','TOTAL ',sum(goodamt),sum(addamt),sum(lessamt),sum(netamt) " & "from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & mRsCheck!tran_type & "' " & "  and a.tran_type = '" & mRsCheck!tran_type & "' " & "order by 1"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(vchdate,'YYYYMM') as [YYYYMM],        format(vchdate,'MMMM - YY') as [MMMM-YY],        sum(goodamt) as [GROSS],        sum(addamt) as [ADD] ,        sum(lessamt) as [LESS],        sum(netamt)  as [NET],        sum(SGST) AS [SGST1] ,        sum(CGST) AS [CGST1] ,        sum(IGST) AS [IGST1] ,        sum(tranqty) As TRAN_QTY From (    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty     from pth a, querAddonPthlPthCrossTab b , ptl c     where a.bt = '" & IIf(0, "PU", "SL") & "'       and a.bt = b.bt       and a.tran_type = b.tran_type       and a.vchno = b.vchno       and a.bt = c.bt       and a.tran_type = c.tran_type       and a.vchno = c.vchno        and a.tran_type = '${mRsCheck!tran_type}';
-- VB6 Expression: "select format(vchdate,'YYYYMM') as [YYYYMM], " & "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & "       sum(tranqty) As TRAN_QTY " & "From " & "(" & "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno " & "       and a.tran_type = '" & mRsCheck!tran_type & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(vchdate,'YYYYMM') as [YYYYMM],        format(vchdate,'MMMM - YY') as [MMMM-YY],        sum(goodamt) as [GROSS],        sum(addamt) as [ADD] ,        sum(lessamt) as [LESS],        sum(netamt)  as [NET],        sum(SGST) AS [SGST1] ,        sum(CGST) AS [CGST1] ,        sum(IGST) AS [IGST1] ,        sum(tranqty) As TRAN_QTY From (    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty     from pth a, querAddonPthlPthCrossTab b , ptl c     where a.bt = '" & IIf(0, "PU", "SL") & "'       and a.bt = b.bt       and a.tran_type = b.tran_type       and a.vchno = b.vchno       and a.bt = c.bt       and a.tran_type = c.tran_type       and a.vchno = c.vchno     group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst ) group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') Union select '999999' as [YYYYMM],        'TOTAL' as [MMMM-YY],        sum(goodamt) as [GROSS],        sum(addamt) as [ADD] ,        sum(lessamt) as [LESS],        sum(netamt)  as [NET],        sum(SGST) AS [SGST1] ,        sum(CGST) AS [CGST1] ,        sum(IGST) AS [IGST1] ,        sum(tranqty) As TRAN_QTY From (    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty     from pth a, querAddonPthlPthCrossTab b , ptl c     where a.bt = '" & IIf(0, "PU", "SL") & "'       and a.bt = b.bt       and a.tran_type = b.tran_type       and a.vchno = b.vchno       and a.bt = c.bt       and a.tran_type = c.tran_type       and a.vchno = c.vchno;
-- VB6 Expression: "select format(vchdate,'YYYYMM') as [YYYYMM], " & "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & "       sum(tranqty) As TRAN_QTY " & "From " & "(" & "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno " & "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & "select '999999' as [YYYYMM], " & "       'TOTAL' as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & "       sum(tranqty) As TRAN_QTY " & "From " & "(" & "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007a83d0 @ 0x007a83d0]
select format(vchdate,'YYYYMM') as [YYYYMM],        format(vchdate,'MMMM - YY') as [MMMM-YY],        sum(goodamt) as [GROSS],        sum(addamt) as [ADD] ,        sum(lessamt) as [LESS],        sum(netamt)  as [NET],        sum(SGST) AS [SGST1] ,        sum(CGST) AS [CGST1] ,        sum(IGST) AS [IGST1] ,        sum(tranqty) As TRAN_QTY From (    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty     from pth a, querAddonPthlPthCrossTab b , ptl c     where a.bt = '" & IIf(0, "PU", "SL") & "'       and a.bt = b.bt       and a.tran_type = b.tran_type       and a.vchno = b.vchno       and a.bt = c.bt       and a.tran_type = c.tran_type       and a.vchno = c.vchno     group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst ) group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') Union       and a.tran_type = '${mRsCheck!tran_type}' group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst );
-- VB6 Expression: "select format(vchdate,'YYYYMM') as [YYYYMM], " & "       format(vchdate,'MMMM - YY') as [MMMM-YY], " & "       sum(goodamt) as [GROSS], " & "       sum(addamt) as [ADD] , " & "       sum(lessamt) as [LESS], " & "       sum(netamt)  as [NET], " & "       sum(SGST) AS [SGST1] , " & "       sum(CGST) AS [CGST1] , " & "       sum(IGST) AS [IGST1] , " & "       sum(tranqty) As TRAN_QTY " & "From " & "(" & "    select a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst,sum(c.tran_qty) as tranqty " & "    from pth a, querAddonPthlPthCrossTab b , ptl c " & "    where a.bt = '" & IIf(0, "PU", "SL") & "' " & "      and a.bt = b.bt " & "      and a.tran_type = b.tran_type " & "      and a.vchno = b.vchno " & "      and a.bt = c.bt " & "      and a.tran_type = c.tran_type " & "      and a.vchno = c.vchno " & "    group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & ") " & "group by format(vchdate,'YYYYMM'),format(vchdate,'MMMM - YY') " & "Union " & "      and a.tran_type = '" & mRsCheck!tran_type & "' " & "group by a.bt,a.tran_type,a.vchno,a.vchdate,a.goodamt,a.addamt,a.lessamt,a.netamt,b.sgst,b.cgst,b.igst " & ") "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007abab0 @ 0x007abab0]
[Recordset.Find] "name = '${ctl_318.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007ac090 @ 0x007ac090]
delete from tmpgraph;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007ac090 @ 0x007ac090]
select * from tmpgraph;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMpi.frm :: Proc_007ad3f0 @ 0x007ad3f0]
Select * from trantype where bt = 'SL' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & "SL" & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmTci.frm :: Proc_007ad960 @ 0x007ad960]
TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] SELECT PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name From PTH, ACCMST, TRANTYPE where PTH.bt = '" & IIf(0, "PU", "SL") & "'   and PTH.Acc_Code = ACCMST.Acc_Code   and PTH.Bt = TRANTYPE.Bt   and PTH.Tran_Type = TRANTYPE.Tran_Type   and PTH.Tran_Type in ('01','04','03') GROUP BY PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name PIVOT PTH.TaxCode;
-- VB6 Expression: "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & "SELECT PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & "From PTH, ACCMST, TRANTYPE " & "where PTH.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.Tran_Type in ('01','04','03') " & "GROUP BY PTH.Tran_Type, TRANTYPE.NAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name " & "PIVOT PTH.TaxCode"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_00807620 @ 0x00807620]
select vchdate,vchno,refno,goodamt,addamt,lessamt,netamt,tran_type from pth where acc_code = '${ctl_32c.Value}'   and format(vchdate,'yyyymmdd') >= '" & Format(ctl_328.Text, "yyyymmdd") & "'   and bt = '" & IIf(0, "PU", "SL") & "' order by vchdate;
-- VB6 Expression: "select vchdate,vchno,refno,goodamt,addamt,lessamt,netamt,tran_type " & "from pth " & "where acc_code = '" & ctl_32c.Value & "' " & "  and format(vchdate,'yyyymmdd') >= '" & Format(ctl_328.Text, "yyyymmdd") & "' " & "  and bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchdate"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_00809500 @ 0x00809500]
select * from trantype where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '';
-- VB6 Expression: "select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_00809500 @ 0x00809500]
[Recordset.Find] "name = '${ctl_32c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_32c.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_0080af50 @ 0x0080af50]
Select * from accmst where acc_type in ('" & IIf(0, "02','52", "01','51") & " order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_type in ('" & IIf(0, "02','52", "01','51") & " " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_0080af50 @ 0x0080af50]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_0080b420 @ 0x0080b420]
select a.type,b.name,a.per,a.amount from pthl a, addons b where a.addons = b.addons   and a.vchno = ''   and a.tran_type = ''   and a.bt = '" & IIf(0, "PU", "SL") & "' order by b.name;
-- VB6 Expression: "select a.type,b.name,a.per,a.amount " & "from pthl a, addons b " & "where a.addons = b.addons " & "  and a.vchno = '" & "' " & "  and a.tran_type = '" & "' " & "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPpi.frm :: Proc_0080b420 @ 0x0080b420]
select b.name,a.unit,a.tran_qty,a.unit_rate,a.value from ptl a, item b where a.itemcode = b.itemcode   and a.vchno = ''   and a.tran_type = ''   and a.bt = '" & IIf(0, "PU", "SL") & "' order by b.name;
-- VB6 Expression: "select b.name,a.unit,a.tran_qty,a.unit_rate,a.value " & "from ptl a, item b " & "where a.itemcode = b.itemcode " & "  and a.vchno = '" & "' " & "  and a.tran_type = '" & "' " & "  and a.bt = '" & IIf(0, "PU", "SL") & "' " & "order by b.name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00830a90 @ 0x00830a90]
delete from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00830a90 @ 0x00830a90]
select * from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00832ca0 @ 0x00832ca0]
select * from addr;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00832ca0 @ 0x00832ca0]
select * from taxcode order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00836450 @ 0x00836450]
Select * from accmst where acc_code not in (select parent_code from accbom)   and acc_type between '03' and '04'   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00836450 @ 0x00836450]
Select * from trantype order by bt,name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00836450 @ 0x00836450]
Select * from trantype where bt = 'PU' or bt = 'CN' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00836450 @ 0x00836450]
Purchasewhere bt = 'SL' or bt = 'DN' order by bt,name;
-- VB6 Expression: "Purchase" & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00836450 @ 0x00836450]
Select * from trantype where bt = '${gVar_18935bc}' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00839460 @ 0x00839460]
Select * from accmst where acc_code not in (select parent_code from accbom)   and (acc_type = '02' or acc_type = '01')   and sys_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & "  and (acc_type = '02' or acc_type = '01') " & "  and sys_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00839460 @ 0x00839460]
Select * from accmst where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51')   and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPcl.frm :: Proc_00839460 @ 0x00839460]
Select * from accmst where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')  and sys_flag <> 'Y'   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '01'  or acc_type = '02' or acc_type = '51'  or acc_type = '52')" & "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm :: Proc_008ed330 @ 0x008ed330]
delete from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm :: Proc_008ee670 @ 0x008ee670]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm :: Proc_008ee670 @ 0x008ee670]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm :: Proc_008eeb90 @ 0x008eeb90]
select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr from issuemst a, item b, accmst c,receiptdet d, receiptmst e where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno   and d.receiptdocno = e.receiptdocno   and d.tran_type = e.tran_type  and a.Tran_Type = '01'   and d.tran_type = '${mSql}'  and a.Tran_Type = '02'   and d.tran_type = '${mField_54}' order by a.issuedocno,d.receiptdocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, e.receiptdocno,e.receiptdocdate,d.pcs,d.mtr " & "from issuemst a, item b, accmst c,receiptdet d, receiptmst e " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(CrystalReport1.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "  and d.receiptdocno = e.receiptdocno " & "  and d.tran_type = e.tran_type " & " and a.Tran_Type = '01' " & "  and d.tran_type = '" & mSql & "' " & " and a.Tran_Type = '02' " & "  and d.tran_type = '" & mField_54 & "' " & "order by a.issuedocno,d.receiptdocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueReceipt.frm :: Proc_008eeb90 @ 0x008eeb90]
0;
-- VB6 Expression: 0

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_0091f590 @ 0x0091f590]
delete from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_0091f590 @ 0x0091f590]
select * from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_0091f590 @ 0x0091f590]
select count(*) from issuemst where millcode = '${ctl_330.Value}'   and receiptfin = 'N' and recmtr < totmtr;
-- VB6 Expression: "select count(*) from issuemst " & "where millcode = '" & ctl_330.Value & "' " & "  and receiptfin = 'N' and recmtr < totmtr"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_0091f590 @ 0x0091f590]
delete from ldr2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_0091f590 @ 0x0091f590]
select * from ldr2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
[Recordset.Find] "prog_name = 'RECTRNEMB';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNEMB'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
select * from AccMst where (Acc_type = '02'    or Acc_type = '52')   and grp_flag = 'N' order by name;
-- VB6 Expression: "select * from AccMst " & "where (Acc_type = '02' " & "   or Acc_type = '52') " & "  and grp_flag = 'N' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
${10}where Acc_type = '52'   and grp_flag = 'N' order by name;
-- VB6 Expression: 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm :: Proc_00921850 @ 0x00921850]
select * from Item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmDmr.frm :: Proc_0092cb00 @ 0x0092cb00]
select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,c.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type from receiptmst a, item b, accmst c, issuemst d where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.issuedocno = d.issuedocno   and a.itemcode = b.itemcode   and d.millcode = c.acc_code order by format(a.receiptdocno,'0000000000');
-- VB6 Expression: "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,c.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & "from receiptmst a, item b, accmst c, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "order by format(a.receiptdocno,'0000000000')"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmDmr.frm :: Proc_0092ea30 @ 0x0092ea30]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmDmr.frm :: Proc_0092f5f0 @ 0x0092f5f0]
Select * from trantype where bt = 'PU' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_0092fc60 @ 0x0092fc60]
[Recordset.Find] "acc_code = '${mshf_318!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_318!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00930120 @ 0x00930120]
select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type from receiptmst a, accmst b, issuemst d where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.issuedocno = d.issuedocno   and d.millcode = b.acc_code   and a.itemcode = ${mshf_318.Value} order by format(a.receiptdocno,'0000000000');
-- VB6 Expression: "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as millname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & "from receiptmst a, accmst b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.issuedocno = d.issuedocno " & "  and d.millcode = b.acc_code " & "  and a.itemcode = " & mshf_318.Value & " " & "order by format(a.receiptdocno,'0000000000')"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00932060 @ 0x00932060]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00932760 @ 0x00932760]
[Recordset.Find] "acc_code = '${mshf_318!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_318!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00933050 @ 0x00933050]
Select * from trantype where bt = 'PU' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00933050 @ 0x00933050]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImr.frm :: Proc_00933050 @ 0x00933050]
Select * from Item order by name;
-- VB6 Expression: "Select * from Item " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm :: Proc_00933860 @ 0x00933860]
[Recordset.Find] "name = '${ctl_318.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_318.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm :: Proc_00933b50 @ 0x00933b50]
select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type from receiptmst a, item b, issuemst d where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.issuedocno = d.issuedocno   and a.itemcode = b.itemcode   and d.millcode = '${ctl_318.Value}' order by format(a.receiptdocno,'0000000000');
-- VB6 Expression: "select a.receiptdocno,a.receiptdocdate,d.lotno,b.name as itemname,a.greymtr,a.pcs,a.mtr,a.bt,a.tran_type " & "from receiptmst a, item b, issuemst d " & "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & "  and d.millcode = '" & ctl_318.Value & "' " & "order by format(a.receiptdocno,'0000000000')"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm :: Proc_00935970 @ 0x00935970]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm :: Proc_00936530 @ 0x00936530]
Select * from trantype where bt = 'PU' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = 'PU' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmr.frm :: Proc_00936530 @ 0x00936530]
Select * from accmst where (acc_type = '02' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmDmi.frm :: Proc_00936be0 @ 0x00936be0]
select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,c.name as millname,a.totpcs,a.totmtr from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code order by a.issuedocno;
-- VB6 Expression: "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,c.name as millname,a.totpcs,a.totmtr " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmDmi.frm :: Proc_009391c0 @ 0x009391c0]
select srno,mtr from issuedet where issuedocno = ${CStr(Val(0))} order by srno;
-- VB6 Expression: "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmi.frm :: Proc_0093a070 @ 0x0093a070]
[Recordset.Find] "name = '${ctl_31c.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_31c.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmi.frm :: Proc_0093a360 @ 0x0093a360]
select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,a.totpcs,a.totmtr,a.recpcs,a.recmtr from issuemst a, item b where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = '${ctl_31c.Value}' order by a.issuedocno;
-- VB6 Expression: "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & "from issuemst a, item b " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = '" & ctl_31c.Value & "' " & "order by a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmi.frm :: Proc_0093cde0 @ 0x0093cde0]
Select * from accmst where (acc_type = '02' or acc_type = '52') order by name;
-- VB6 Expression: "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMmi.frm :: Proc_0093d130 @ 0x0093d130]
select srno,mtr from issuedet where issuedocno = ${CStr(Val(0))} order by srno;
-- VB6 Expression: "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_0093dfa0 @ 0x0093dfa0]
[Recordset.Find] "acc_code = '${mshf_31c!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_31c!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_0093e460 @ 0x0093e460]
select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as millname,a.totpcs,a.totmtr,a.recpcs,a.recmtr from issuemst a, accmst b where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "'   and a.millcode = b.acc_code   and a.itemcode = ${mshf_31c.Value} order by a.issuedocno;
-- VB6 Expression: "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as millname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & "from issuemst a, accmst b " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & "  and a.millcode = b.acc_code " & "  and a.itemcode = " & mshf_31c.Value & " " & "order by a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_00940a20 @ 0x00940a20]
[Recordset.Find] "acc_code = '${mshf_31c!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & mshf_31c!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_009412f0 @ 0x009412f0]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_009412f0 @ 0x009412f0]
Select * from Item order by name;
-- VB6 Expression: "Select * from Item " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmImi.frm :: Proc_00941640 @ 0x00941640]
select srno,mtr from issuedet where issuedocno = ${CStr(Val(0))} order by srno;
-- VB6 Expression: "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmTpi.frm :: Proc_00a2deb0 @ 0x00a2deb0]
TRANSFORM sum(PTHL.Amount) AS [The Value] SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] From PTHL, PTH where PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.addons = 2   and PTH.vchno = PTHL.vchno   and PTH.bt = PTHL.bt GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns PIVOT PTHL.Per;
-- VB6 Expression: "TRANSFORM sum(PTHL.Amount) AS [The Value] " & "SELECT format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & "GROUP BY format(PTH.vchdate,'YYYYMM'),format(PTH.vchdate,'MMMM - YY'),PTHL.AddOns " & "PIVOT PTHL.Per "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmTpi.frm :: Proc_00a2deb0 @ 0x00a2deb0]
TRANSFORM sum(PTHL.Amount) AS [The Value] SELECT '999999',' TOTAL ',PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] From PTHL, PTH where PTHL.bt = '" & IIf(0, "PU", "SL") & "'   and PTHL.addons = 2   and PTH.vchno = PTHL.vchno   and PTH.bt = PTHL.bt GROUP BY '999999',' TOTAL ',PTHL.AddOns PIVOT PTHL.Per;
-- VB6 Expression: "TRANSFORM sum(PTHL.Amount) AS [The Value] " & "SELECT '999999',' TOTAL ',PTHL.AddOns, sum(PTHL.Amount) AS [Total Of Amount] " & "From PTHL, PTH " & "where PTHL.bt = '" & IIf(0, "PU", "SL") & "' " & "  and PTHL.addons = 2 " & "  and PTH.vchno = PTHL.vchno " & "  and PTH.bt = PTHL.bt " & "GROUP BY '999999',' TOTAL ',PTHL.AddOns " & "PIVOT PTHL.Per "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1d4b0 @ 0x00b1d4b0]
delete from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e410 @ 0x00b1e410]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e410 @ 0x00b1e410]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno order by a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "order by a.issuedocno,d.srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code order by a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno order by c.name,a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "order by c.name,a.issuedocno,d.srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code order by c.name,a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by c.name,a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr from issuemst a, item b, accmst c,issuedet d where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code   and a.issuedocno = d.issuedocno order by b.name,a.issuedocno,d.srno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & "from issuemst a, item b, accmst c,issuedet d " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "order by b.name,a.issuedocno,d.srno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm :: Proc_00b1e930 @ 0x00b1e930]
select a.*,b.name as itemname,c.name as millname from issuemst a, item b, accmst c where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "'   and a.itemcode = b.itemcode   and a.millcode = c.acc_code order by b.name,a.issuedocno;
-- VB6 Expression: "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by b.name,a.issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Proc_00b31ff0 @ 0x00b31ff0]
select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt from issuemst a, accmst b, item d where a.millcode = b.acc_code   and a.itemcode = d.itemcode   and a.op_flag = '${mField_a0}'   and a.bt = 'IS'   and a.tran_type = '${mField_b0}'   and a.millcode = '${CrystalReport1.Value}'   and a.itemcode = ${CrystalReport_350.Value}   and trim(issuedocno) = '${cbo_300.Text}' order by format(issuedocdate,'yyyymmdd'),issuedocno;
-- VB6 Expression: "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,'' as name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & "from issuemst a, accmst b, item d " & "where a.millcode = b.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.itemcode = " & CrystalReport_350.Value & " " & "  and trim(issuedocno) = '" & cbo_300.Text & "' " & "order by format(issuedocdate,'yyyymmdd'),issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Proc_00b33ed0 @ 0x00b33ed0]
[Recordset.Find] "IssueDocNo = ${vVar_24};
-- VB6 Expression: [Recordset.Find] "IssueDocNo = " & vVar_24

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from trantype where bt = 'PU'   and tran_type = '${Trim(vVar_4c)}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(vVar_4c) & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from trantype where bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from IssueMst where op_flag = '${mField_a0}'   and bt = 'IS'   and tran_type = '${mField_b0}' order by IssueDocNo;
-- VB6 Expression: "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from IssueDet where op_flag = '${mField_a0}'   and bt = 'IS'   and tran_type = '${mField_b0}' order by IssueDocNo,SrNo;
-- VB6 Expression: "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from AccMst where Acc_type = '52'   and grp_flag <> 'Y' order by name,Acc_Code;
-- VB6 Expression: "select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from Item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Form_Load @ 0x00b36d80]
select * from Item order by ItemCode;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Repl_Data @ 0x00b394d0]
[Recordset.Find] "ItemCode = ${CStr(Val(CrystalReport_360.Value))};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CStr(Val(CrystalReport_360.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Repl_Data @ 0x00b394d0]
[Recordset.Find] "ItemCode = ${CrystalReport_360.Value};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CrystalReport_360.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Repl_Data @ 0x00b394d0]
select * from itemtrn where bt = 'IS'   and tran_type = '${mField_b0}'   and doc_no = '${cbo_330.Text}'   and ItemCode = ${CStr(Val(CrystalReport_360.Value))};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_330.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_360.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Add_Pro @ 0x00b41e50]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
[Recordset.Find] "ItemCode = ${CrystalReport_360.Value};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CrystalReport_360.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
delete from itemtrn where bt = 'IS'   and tran_type = '99'   and doc_no = '${cbo_330.Text}'   and ItemCode = ${CStr(Val(CrystalReport_360.Value))};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '99' " & "  and doc_no = '" & cbo_330.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_360.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
mField_7c;
-- VB6 Expression: mField_7c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
Delete * from IssueDet where op_flag = '${mField_a0}'   And IssueDocNo = ${cbo_330.Text};
-- VB6 Expression: "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & cbo_330.Text & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
select * from takadet where issuedocno = ${CStr(Val(cbo_330.Text))};
-- VB6 Expression: "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_330.Text)) & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
select * from takadet where issuedocno = 0     and bt = 'PU'   and id_no = '${CrystalReport_360}';
-- VB6 Expression: "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & CrystalReport_360 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
update pth set issuefull = 'Y' where bt = 'PU'   and id_no = '${CrystalReport_360}';
-- VB6 Expression: "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & CrystalReport_360 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
update pth set issuefull = 'N' where bt = 'PU'   and id_no = '${CrystalReport_360}';
-- VB6 Expression: "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & CrystalReport_360 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Delete_Pro @ 0x00b440c0]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Save_Pro @ 0x00b47f70]
select * from IssueMst where op_flag = '${mField_a0}'   And IssueDocNo = ${cbo_330.Text}   and bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & cbo_330.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Save_Pro @ 0x00b47f70]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Save_Pro @ 0x00b47f70]
delete from itemtrn where bt = 'IS'   and tran_type = '${mField_b0}'   and doc_no = '${cbo_330.Text}';
-- VB6 Expression: "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_330.Text & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Save_Pro @ 0x00b47f70]
mField_7c;
-- VB6 Expression: mField_7c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWSEMB.frm :: Proc_00b4b230 @ 0x00b4b230]
[Recordset.Find] "issuedocno = ${CStr(Val(cbo_330.Text))};
-- VB6 Expression: [Recordset.Find] "issuedocno = " & CStr(Val(cbo_330.Text))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba5a70 @ 0x00ba5a70]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba5a70 @ 0x00ba5a70]
select * from RecMst order by recdocdate,serialno;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba5a70 @ 0x00ba5a70]
select * from RecDet order by RecDocNo,SrNo;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba5a70 @ 0x00ba5a70]
select * from ColorMst order by ColorNo;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba5a70 @ 0x00ba5a70]
select * from Item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba6670 @ 0x00ba6670]
Delete * from RecDet where RecDocNo = ${cbo_recdocno.Text};
-- VB6 Expression: "Delete * from RecDet " & "where RecDocNo = " & cbo_recdocno.Text & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba6670 @ 0x00ba6670]
select * from RecDet order by RecDocNo,SrNo;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00ba9c20 @ 0x00ba9c20]
[Recordset.Find] "Prog_Name = 'RecDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "RecDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00baa410 @ 0x00baa410]
select * from Saldet where recdocno = ${CStr(Val(cbo_recdocno.Text))};
-- VB6 Expression: "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00baa7d0 @ 0x00baa7d0]
select * from Saldet where recdocno = ${CStr(Val(cbo_recdocno.Text))};
-- VB6 Expression: "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00baa7d0 @ 0x00baa7d0]
Delete * from RecDet;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00baa7d0 @ 0x00baa7d0]
where RecDocNo =;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00bab2a0 @ 0x00bab2a0]
select * from RecMst where RecDocNo = ${cbo_recdocno.Text};
-- VB6 Expression: "select * from RecMst where RecDocNo = " & cbo_recdocno.Text

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm :: Proc_00bab2a0 @ 0x00bab2a0]
[Recordset.Find] "Prog_Name = 'RecDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "RecDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecList.frm :: Proc_00bbd340 @ 0x00bbd340]
Select * from RecDet where Pcs > Sal_Pcs and RecDocNo in (Select RecDocNo from RecMst where ColorNo = ${ctl_38c.Value} and ItemCode = ${ctl_394.Value});
-- VB6 Expression: "Select * from RecDet where Pcs > Sal_Pcs and RecDocNo in (Select RecDocNo from RecMst where ColorNo = " & ctl_38c.Value & " and ItemCode = " & ctl_394.Value & ")"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmRecList.frm :: Proc_00bbd340 @ 0x00bbd340]
select * from recMst Where recdocno = ${rs_38!recdocno};
-- VB6 Expression: "select * from recMst Where recdocno = " & rs_38!recdocno

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c31720 @ 0x00c31720]
[Recordset.Find] "doc_no = '${ctl_334.Value}';
-- VB6 Expression: [Recordset.Find] "doc_no = '" & ctl_334.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c31ad0 @ 0x00c31ad0]
select a.*,b.name from mr a, item b where a.itemcode = ${ctl_328.Value}   and a.rowitem = b.itemcode;
-- VB6 Expression: "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & ctl_328.Value & " " & "  and a.rowitem = b.itemcode"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c32db0 @ 0x00c32db0]
[Recordset.Find] "name = '${ctl_330.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_330.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from control where prog_name = 'IT-AC-IN';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from trantype where bt = 'CP' and tran_type = '99';
-- VB6 Expression: "select * from trantype " & "where bt = 'CP' and tran_type = '99'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from control where prog_name = 'CUT-NO';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from cuth where left(doc_no,3) = 'OP-' order by doc_no;
-- VB6 Expression: "select * from cuth " & "where left(doc_no,3) = 'OP-' " & "order by doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from cutl order by doc_no;
-- VB6 Expression: "select * from cutl " & "order by doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c33f40 @ 0x00c33f40]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c35850 @ 0x00c35850]
select * from cutl where doc_no = '${vVar_38}';
-- VB6 Expression: "select * from cutl " & "where doc_no = '" & vVar_38 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c3a3a0 @ 0x00c3a3a0]
Select * from CutH where doc_no = '${cbo_no_2.Text}';
-- VB6 Expression: "Select * from CutH " & "where doc_no = '" & cbo_no_2.Text & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c3af60 @ 0x00c3af60]
select * from itemtrn where bt = 'CP'   and tran_type = '99'   and doc_no = ''   and ItemCode = ${txt_30c};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'CP' " & "  and tran_type = '99' " & "  and doc_no = '" & "' " & "  and ItemCode = " & txt_30c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c3af60 @ 0x00c3af60]
select * from itemtrn where bt = 'CM'   and tran_type = '99'   and doc_no = ''   and ItemCode = ${txt_uid.Value};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'CM' " & "  and tran_type = '99' " & "  and doc_no = '" & "' " & "  and ItemCode = " & txt_uid.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c3f220 @ 0x00c3f220]
delete * from itemtrn where (bt = 'CP' or bt = 'CM')   and tran_type = '99'   and doc_no = '${vVar_3c}';
-- VB6 Expression: "delete * from itemtrn " & "where (bt = 'CP' or bt = 'CM') " & "  and tran_type = '99' " & "  and doc_no = '" & vVar_3c & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTwsOp.frm :: Proc_00c3f220 @ 0x00c3f220]
select * from cutl where doc_no = '';
-- VB6 Expression: "select * from cutl " & "where doc_no = '" & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c428e0 @ 0x00c428e0]
delete from mr where itemcode = ${txt_rowitem.Value};
-- VB6 Expression: "delete from mr where itemcode = " & txt_rowitem.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c428e0 @ 0x00c428e0]
[Recordset.Find] "rowitem = ${CStr(Val(ctl_31c.Value))};
-- VB6 Expression: [Recordset.Find] "rowitem = " & CStr(Val(ctl_31c.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c428e0 @ 0x00c428e0]
delete from mr_cost where itemcode = ${txt_rowitem.Value};
-- VB6 Expression: "delete from mr_cost where itemcode = " & txt_rowitem.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c428e0 @ 0x00c428e0]
[Recordset.Find] "remcode = ${CStr(Val(ctl_328.Value))};
-- VB6 Expression: [Recordset.Find] "remcode = " & CStr(Val(ctl_328.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c43d90 @ 0x00c43d90]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c44110 @ 0x00c44110]
select * from remmst  where bt = 'MC'   and tran_type = '00' order by remcode;
-- VB6 Expression: "select * from remmst " & " where bt = 'MC' " & "  and tran_type = '00' " & "order by remcode"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c45250 @ 0x00c45250]
[Recordset.Find] "name = '${txt_rowitem.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & txt_rowitem.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c45250 @ 0x00c45250]
select * from mr where itemcode = ${txt_rowitem.Value};
-- VB6 Expression: "select * from mr where itemcode = " & txt_rowitem.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c45250 @ 0x00c45250]
[Recordset.Find] "itemcode = ${mRs!rowitem};
-- VB6 Expression: [Recordset.Find] "itemcode = " & mRs!rowitem

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c45250 @ 0x00c45250]
select * from mr_cost where itemcode = ${txt_rowitem.Value};
-- VB6 Expression: "select * from mr_cost where itemcode = " & txt_rowitem.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMr.frm :: Proc_00c467e0 @ 0x00c467e0]
[Recordset.Find] "name = '${ctl_320.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_320.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4b090 @ 0x00c4b090]
[Recordset.Find] "doc_no = '${ctl_334.Value}';
-- VB6 Expression: [Recordset.Find] "doc_no = '" & ctl_334.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4b440 @ 0x00c4b440]
select a.*,b.name from mr a, item b where a.itemcode = ${txt_itemcode.Value}   and a.rowitem = b.itemcode;
-- VB6 Expression: "select a.*,b.name " & "from mr a, item b " & "where a.itemcode = " & txt_itemcode.Value & " " & "  and a.rowitem = b.itemcode"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4c720 @ 0x00c4c720]
[Recordset.Find] "name = '${ctl_330.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_330.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from control where prog_name = 'IT-AC-IN';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from trantype where bt = 'CP' and tran_type = '99';
-- VB6 Expression: "select * from trantype " & "where bt = 'CP' and tran_type = '99'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from control where prog_name = 'CUT-NO';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from cuth where left(doc_no,3) <> 'OP-' order by doc_no;
-- VB6 Expression: "select * from cuth " & "where left(doc_no,3) <> 'OP-' " & "order by doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from cutl order by doc_no;
-- VB6 Expression: "select * from cutl " & "order by doc_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4d950 @ 0x00c4d950]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c4f260 @ 0x00c4f260]
select * from cutl where doc_no = '${vVar_38}';
-- VB6 Expression: "select * from cutl " & "where doc_no = '" & vVar_38 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c53d50 @ 0x00c53d50]
Select * from CutH where doc_no = '${cbo_doc_no.Text}';
-- VB6 Expression: "Select * from CutH " & "where doc_no = '" & cbo_doc_no.Text & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c54900 @ 0x00c54900]
select * from itemtrn where bt = 'CP'   and tran_type = '99'   and doc_no = '${cbo_doc_no.Text}'   and ItemCode = ${mSql!itemcode};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'CP' " & "  and tran_type = '99' " & "  and doc_no = '" & cbo_doc_no.Text & "' " & "  and ItemCode = " & mSql!itemcode

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c54900 @ 0x00c54900]
select * from itemtrn where bt = 'CM'   and tran_type = '99'   and doc_no = '${cbo_doc_no.Text}'   and ItemCode = ${txt_uid.Value};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'CM' " & "  and tran_type = '99' " & "  and doc_no = '" & cbo_doc_no.Text & "' " & "  and ItemCode = " & txt_uid.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c58c30 @ 0x00c58c30]
delete * from itemtrn where (bt = 'CP' or bt = 'CM')   and tran_type = '99'   and doc_no = '${vVar_3c}';
-- VB6 Expression: "delete * from itemtrn " & "where (bt = 'CP' or bt = 'CM') " & "  and tran_type = '99' " & "  and doc_no = '" & vVar_3c & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmCutTws.frm :: Proc_00c58c30 @ 0x00c58c30]
select * from cutl where doc_no = '';
-- VB6 Expression: "select * from cutl " & "where doc_no = '" & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c7fb40 @ 0x00c7fb40]
update item set cl_st = cl_st + bt = 'JI' and doc_no='${cbo_no_2.Text}' where itemcode = ${vVar_88};
-- VB6 Expression: "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & cbo_no_2.Text & "'" & " " & "where itemcode = " & vVar_88

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c7fb40 @ 0x00c7fb40]
[Recordset.Find] "itemcode=${ctl_324.Value};
-- VB6 Expression: [Recordset.Find] "itemcode=" & ctl_324.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c7fb40 @ 0x00c7fb40]
Delete * from ItemTrn where bt='JI' and doc_no=';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c81a00 @ 0x00c81a00]
[Recordset.Find] "ACC_CODE='';
-- VB6 Expression: [Recordset.Find] "ACC_CODE='" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c81a00 @ 0x00c81a00]
[Recordset.Find] "ITEMCODE=;
-- VB6 Expression: [Recordset.Find] "ITEMCODE="

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c836c0 @ 0x00c836c0]
[Recordset.Find] "billno='${ctl_328.Value}';
-- VB6 Expression: [Recordset.Find] "billno='" & ctl_328.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c843f0 @ 0x00c843f0]
select * from control where prog_name='JOBISSUE';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c85910 @ 0x00c85910]
select * from jobreceipt where billno='';
-- VB6 Expression: "select * from jobreceipt where billno='" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c85910 @ 0x00c85910]
update item set cl_st = cl_st + bt = 'JI' and doc_no='' where itemcode = ${vVar_84};
-- VB6 Expression: "update item set cl_st = cl_st + " & "bt = 'JI' and doc_no='" & "'" & " " & "where itemcode = " & vVar_84

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c85910 @ 0x00c85910]
[Recordset.Find] "itemcode=${ctl_324.Value};
-- VB6 Expression: [Recordset.Find] "itemcode=" & ctl_324.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c85910 @ 0x00c85910]
Delete * from ItemTrn where bt='JI' and doc_no=';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c86760 @ 0x00c86760]
update  control set no_1=${CStr(Val(0))} where prog_name='JOBISSUE';
-- VB6 Expression: "update  control " & "set no_1=" & CStr(Val(0)) & " " & "where prog_name='JOBISSUE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c86760 @ 0x00c86760]
update  control set no_2=${CStr(Val(0))} where prog_name='JOBISSUE';
-- VB6 Expression: "update  control " & "set no_2=" & CStr(Val(0)) & " " & "where prog_name='JOBISSUE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: ResetForm @ 0x00c88820]
select * from jobIssue where op_flag = '${mField_58}'   and FullyReceived <> 1;
-- VB6 Expression: "select * from jobIssue " & "where op_flag = '" & mField_58 & "' " & "  and FullyReceived <> 1"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: ResetForm @ 0x00c88820]
select * from AccMst where (acc_type='02' or acc_type = '52')   and grp_flag='N' order by name;
-- VB6 Expression: "select * from AccMst " & "where (acc_type='02' or acc_type = '52') " & "  and grp_flag='N' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: ResetForm @ 0x00c88820]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: ResetForm @ 0x00c88820]
select * from ItemTrn;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobIssue.frm :: Proc_00c88e60 @ 0x00c88e60]
select * from jobIssue WHERE billno = '${cbo_no_2.Text}';
-- VB6 Expression: "select * from jobIssue " & "WHERE billno = '" & cbo_no_2.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c89920 @ 0x00c89920]
[Recordset.Find] "itemcode=${txt_itemcode.Value};
-- VB6 Expression: [Recordset.Find] "itemcode=" & txt_itemcode.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c89920 @ 0x00c89920]
Delete * from ItemTrn where bt='JR' and doc_no=';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Issue_Data_assign @ 0x00c8c150]
select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,a.qty,a.value  from jobissue a,item b,accmst c  where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code  and a.BILLNO='${ctl_338.Value}';
-- VB6 Expression: "select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,a.qty,a.value " & " from jobissue a,item b,accmst c " & " where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code " & " and a.BILLNO='" & ctl_338.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8cca0 @ 0x00c8cca0]
[Recordset.Find] "billno='';
-- VB6 Expression: [Recordset.Find] "billno='" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8cca0 @ 0x00c8cca0]
[Recordset.Find] "itemcode='';
-- VB6 Expression: [Recordset.Find] "itemcode='" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8ebd0 @ 0x00c8ebd0]
[Recordset.Find] "Receiptno='${ctl_344.Value}';
-- VB6 Expression: [Recordset.Find] "Receiptno='" & ctl_344.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8f690 @ 0x00c8f690]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8f690 @ 0x00c8f690]
[Recordset.Find] "itemcode=${txt_itemcode.Value};
-- VB6 Expression: [Recordset.Find] "itemcode=" & txt_itemcode.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8f690 @ 0x00c8f690]
update item set cl_st = cl_st -;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8f690 @ 0x00c8f690]
where itemcode =;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c8f690 @ 0x00c8f690]
Delete * from ItemTrn where bt='JR' and doc_no=';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c90280 @ 0x00c90280]
update  control set no_1=${CStr(Val(cbo_receiptno.Text))} where prog_name='JOBRECEIPT';
-- VB6 Expression: "update  control set no_1=" & CStr(Val(cbo_receiptno.Text)) & " where prog_name='JOBRECEIPT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: ResetForm @ 0x00c92300]
select * from JOBReceipt;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: ResetForm @ 0x00c92300]
select * from JOBIssue;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: ResetForm @ 0x00c92300]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: ResetForm @ 0x00c92300]
select * from ItemTrn;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c929e0 @ 0x00c929e0]
select * from control where prog_name='JOBRECEIPT';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c931f0 @ 0x00c931f0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c931f0 @ 0x00c931f0]
select * from jobreceipt;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm :: Proc_00c931f0 @ 0x00c931f0]
WHERE receiptno = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb12b0 @ 0x00cb12b0]
Delete * from ItemTrn where bt='PR' and doc_no='${cbo_no_1.Text}';
-- VB6 Expression: "Delete * from ItemTrn where bt='PR' and doc_no='" & cbo_no_1.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb12b0 @ 0x00cb12b0]
[Recordset.Find] "itemcode=${txt_itemcode.Value};
-- VB6 Expression: [Recordset.Find] "itemcode=" & txt_itemcode.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb23a0 @ 0x00cb23a0]
[Recordset.Find] "ITEMCODE=;
-- VB6 Expression: [Recordset.Find] "ITEMCODE="

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb3ad0 @ 0x00cb3ad0]
[Recordset.Find] "Prod_Doc_No='${ctl_320.Value}';
-- VB6 Expression: [Recordset.Find] "Prod_Doc_No='" & ctl_320.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb3d40 @ 0x00cb3d40]
select * from control where prog_name='PRODUCTION';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb4f40 @ 0x00cb4f40]
Delete * from ItemTrn where bt='PR' and doc_no='${cbo_no_1.Text}';
-- VB6 Expression: "Delete * from ItemTrn where bt='PR' and doc_no='" & cbo_no_1.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: Proc_00cb5290 @ 0x00cb5290]
update  control set no_1=${CStr(Val(cbo_no_1.Text))} where prog_name='PRODUCTION';
-- VB6 Expression: "update  control set no_1=" & CStr(Val(cbo_no_1.Text)) & " where prog_name='PRODUCTION'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: ResetForm @ 0x00cb6a20]
select * from production;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: ResetForm @ 0x00cb6a20]
select * from item;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm :: ResetForm @ 0x00cb6a20]
select * from ItemTrn;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: cboLotNo_Validate @ 0x00da72c0]
[Recordset.Find] "lotno = '${txt_3ec.Value}';
-- VB6 Expression: [Recordset.Find] "lotno = '" & txt_3ec.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: cboLotNo_Validate @ 0x00da72c0]
Select Name from Item where ItemCode = ${txt_380};
-- VB6 Expression: "Select Name from Item where ItemCode = " & txt_380

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00da9d20 @ 0x00da9d20]
[Recordset.Find] "name = '${CrystalReport_3e8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3e8.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00da9d20 @ 0x00da9d20]
${2 & vVar_34.Value}'   and ReceiptFin = 'N'   and tran_type = '02' order by IssueDocNo;
-- VB6 Expression: 2 & vVar_34.Value & "' " & "  and ReceiptFin = 'N' " & "  and tran_type = '02' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00da9d20 @ 0x00da9d20]
select * from IssueMst;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00da9d20 @ 0x00da9d20]
where millcode = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00daa490 @ 0x00daa490]
select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt from receiptmst a, accmst b, item d where a.suppcode = b.acc_code   and a.itemcode = d.itemcode   and a.tran_type = '${mField_e0}'   and a.suppcode = '${CrystalReport1.Value}'   and a.lotno = '${cbo_304.Text}'   and a.itemcode = ${CrystalReport_3d4.Value}   and trim(receiptdocno) = '${cbo_310.Text}' order by format(receiptdocdate,'yyyymmdd'),receiptdocno;
-- VB6 Expression: "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & "  and a.suppcode = '" & CrystalReport1.Value & "' " & "  and a.lotno = '" & cbo_304.Text & "' " & "  and a.itemcode = " & CrystalReport_3d4.Value & " " & "  and trim(receiptdocno) = '" & cbo_310.Text & "' " & "order by format(receiptdocdate,'yyyymmdd'),receiptdocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dab980 @ 0x00dab980]
select * from Item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db1510 @ 0x00db1510]
[Recordset.Find] "ReceiptDocNo = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "ReceiptDocNo = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
[Recordset.Find] "prog_name = 'JOB-CHG';
-- VB6 Expression: [Recordset.Find] "prog_name = 'JOB-CHG'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
[Recordset.Find] "prog_name = 'RECTRNEMB';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNEMB'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from trantype where bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from ReceiptMst where bt = ''   and tran_type  = '' order by ReceiptDocNo;
-- VB6 Expression: "select * from ReceiptMst " & "where bt = '" & "' " & "  and tran_type  = '" & "' " & "order by ReceiptDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from IssueMst where tran_type = '02' order by IssueDocNo;
-- VB6 Expression: "select * from IssueMst " & "where tran_type = '02' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from Item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
select * from AccMst where (acc_type = '52')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from inf where bt = 'PU'   and id_no < '9000000000' order by vchdate,bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and id_no < '9000000000' " & "order by vchdate,bt,tran_type,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from eff where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from PTH where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Form_Load @ 0x00db3d40]
Select * from PTL where bt = 'PU' order by id_no,vchno,line_no;
-- VB6 Expression: "Select * from PTL " & "where bt = 'PU' " & "order by id_no,vchno,line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
select * from receiptdet where receiptdocno = '${CrystalReport_3e8.Value}'   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & CrystalReport_3e8.Value & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
delete from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = ''   and ItemCode = ${CrystalReport_3e8.Value};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & "' " & "  and ItemCode = " & CrystalReport_3e8.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
select * from takadet where bt = 'PU'   and tran_type = '${mField_e0}'   and vchno = '';
-- VB6 Expression: "select * from takadet " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and vchno = '" & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
Select * from IssueMst where IssueDocNo = ${ctl_3d8.Value}   and tran_type = '02';
-- VB6 Expression: "Select * from IssueMst " & "where IssueDocNo = " & ctl_3d8.Value & " " & "  and tran_type = '02'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
select * from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = ''   and ItemCode = ${ctl_3d8.Value};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & "' " & "  and ItemCode = " & ctl_3d8.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
select * from billhist where bt = 'PU'   and tran_type = '${mField_e0}'   and vchno = '${mField_dc}';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and vchno = '" & mField_dc & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
select * from billhist where bt = 'PU'   and tran_type = '98'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
Select * from inf where bt = 'PU'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '98' '   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
Select * from ExcPla where bt = 'PU'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '98' '   and tran_type = '98'   and tran_type2 = '${mField_e0}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00db90d0 @ 0x00db90d0]
Select * from IssueMst where tran_type = '02' order by IssueDocNo;
-- VB6 Expression: "Select * from IssueMst " & "where tran_type = '02' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Data_Assign @ 0x00dc7b70]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Data_Assign @ 0x00dc7b70]
select * from receiptdet where receiptdocno = ''   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Data_Assign @ 0x00dc7b70]
[Recordset.Find] "ItemCode = '';
-- VB6 Expression: [Recordset.Find] "ItemCode = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Add_Pro @ 0x00dcd2e0]
[Recordset.Find] "Prog_Name = 'PU';
-- VB6 Expression: [Recordset.Find] "Prog_Name = 'PU'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Add_Pro @ 0x00dcd2e0]
[Recordset.Find] "Prog_Name = 'ReceiptNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "ReceiptNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Delete_Pro @ 0x00dce6b0]
[Recordset.Find] "Prog_Name = 'ReceiptNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "ReceiptNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Delete_Pro @ 0x00dce6b0]
Select * from IssueMst where tran_type = '02' order by IssueDocNo;
-- VB6 Expression: "Select * from IssueMst " & "where tran_type = '02' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Delete_Pro @ 0x00dce6b0]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dd02d0 @ 0x00dd02d0]
select * from ReceiptMst where ReceiptDocNo = '${cbo_348.Text}'   and bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from ReceiptMst " & "where ReceiptDocNo = '" & cbo_348.Text & "' " & "  and bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dd6040 @ 0x00dd6040]
[Recordset.Find] "receiptdocno = '${cbo_348.Text}';
-- VB6 Expression: [Recordset.Find] "receiptdocno = '" & cbo_348.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
select * from receiptdet where receiptdocno = '${vVar_4c}'   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & vVar_4c & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
[Recordset.Find] "ItemCode = '${vVar_4c}';
-- VB6 Expression: [Recordset.Find] "ItemCode = '" & vVar_4c & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
delete from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = '${cbo_348.Text}'   and ItemCode = ${mField_44};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & cbo_348.Text & "' " & "  and ItemCode = " & mField_44

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
Select * from IssueMst where IssueDocNo = ${mField_44}   and tran_type = '02';
-- VB6 Expression: "Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & "  and tran_type = '02'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Del_Pro @ 0x00dd65f0]
delete from receiptdet where receiptdocno = '${mField_44}'   and tran_type = '${mField_e0}';
-- VB6 Expression: "delete from receiptdet " & "where receiptdocno = '" & mField_44 & "' " & "  and tran_type = '" & mField_e0 & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
select * from inf where bt = 'PU'   and id_no = '${mField_dc}';
-- VB6 Expression: "select * from inf " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
select * from eff where bt = 'PU'   and id_no = '${mField_dc}';
-- VB6 Expression: "select * from eff " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
Select * from ExcPla where bt = 'PU'   and vchno = '${cbo_348}'   and tran_type = '98'   and tran_type2 = '${mField_e0}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & cbo_348 & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
select * from eff where bt = ''   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
delete * from billhist;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSEMB.frm :: Proc_00dda5e0 @ 0x00dda5e0]
delete * from takadet;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e127c0 @ 0x00e127c0]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_320.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_320.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e13630 @ 0x00e13630]
select * from control where series = 'BILL';
-- VB6 Expression: "select * from control " & "where series = 'BILL' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e13630 @ 0x00e13630]
Select * from inf where bt = '" & IIf(0, "PU", "SL") & "' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
delete from TEMPCHALLAN1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
delete from TEMPCHALLAN2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
select * from TEMPCHALLAN1 order by bt,tran_type,vchno;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
select * from TEMPCHALLAN2 order by bt,id_no;
-- VB6 Expression: "select * from TEMPCHALLAN2 " & "order by bt,id_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
Select * from pth where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_320.Value}'   and vchno between '${ctl_318.Value}' and '${ctl_31c.Value}' order by bt,vchno;
-- VB6 Expression: "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & ctl_31c.Value & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
Select a.*,b.name from ptl a, item b where bt = '" & IIf(0, "PU", "SL") & "'   and a.tran_type = '${ctl_320.Value}'   and vchno between '${ctl_318.Value}' and '${ctl_31c.Value}'   and a.itemcode = b.itemcode order by bt,vchno,b.name;
-- VB6 Expression: "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & ctl_31c.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
Select * from takadet where bt = '" & IIf(0, "PU", "SL") & "'   and tran_type = '${ctl_320.Value}'   and vchno='${rs_24!VchNo} order by bt,vchno;
-- VB6 Expression: "Select * from takadet " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_320.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e14130 @ 0x00e14130]
select * from tempchallan2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm :: Proc_00e172c0 @ 0x00e172c0]
Select * from trantype where bt = '" & IIf(0, "PU", "SL") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18410 @ 0x00e18410]
select * from IssueMst order by IssueDocNo;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
delete from TEMPCHALLAN3;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
delete from TEMPCHALLAN4;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
Select * from IssueMst where  IssueDocNo between ${ctl_30c.Value} and ${ctl_310.Value} order by IssueDocNo;
-- VB6 Expression: "Select * from IssueMst " & "where  IssueDocNo between " & ctl_30c.Value & " and " & ctl_310.Value & " " & "order by IssueDocNo "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
INSERT INTO TEMPCHALLAN3(IssueDocNo,IssueDocDate,ChlnNo,ChlnDate,totPcs,totMtr,Rate,Narr) values (${CStr(ctl_30c.Value)},#" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "','${ctl_30c.Value}','" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "', ${ctl_30c.Value}'${ctl_30c.Value}'${ctl_30c.Value},#${ctl_30c.Value}');
-- VB6 Expression: "INSERT INTO TEMPCHALLAN3" & "(IssueDocNo,IssueDocDate,ChlnNo,ChlnDate,totPcs,totMtr,Rate,Narr)" & " values (" & CStr(ctl_30c.Value) & ",#" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "','" & ctl_30c.Value & "','" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "'," & " " & ctl_30c.Value & "'" & ctl_30c.Value & "'" & ctl_30c.Value & ",#" & ctl_30c.Value & "')"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
Me;
-- VB6 Expression: Me

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
Select * from IssueDet where  IssueDocNo = dd-MMM-yyyy order by IssueDocNo,Mtr;
-- VB6 Expression: "Select * from IssueDet " & "where  IssueDocNo = " & "dd-MMM-yyyy" & " " & "order by IssueDocNo,Mtr "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
INSERT INTO TEMPCHALLAN4(IssueDocNo,IssueDocDate,SrNo1,Mtr1) values (" & CStr("dd-MMM-yyyy") & ",#" & Format("dd-MMM-yyyy", "dd-MMM-yyyy") & "','dd-MMM-yyyy);
-- VB6 Expression: "INSERT INTO TEMPCHALLAN4" & "(IssueDocNo,IssueDocDate,SrNo1,Mtr1)" & " values (" & CStr("dd-MMM-yyyy") & ",#" & Format("dd-MMM-yyyy", "dd-MMM-yyyy") & "'," & "'" & "dd-MMM-yyyy" & ")"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm :: Proc_00e18820 @ 0x00e18820]
update  TEMPCHALLAN4 set SrNo2=${CStr(0)},Mtr2=" & CStr("dd-MMM-yyyy") & " where srno1=${CStr(0)} and IssueDocNo = dd-MMM-yyyy;
-- VB6 Expression: "update  TEMPCHALLAN4 set " & "SrNo2=" & CStr(0) & ",Mtr2=" & CStr("dd-MMM-yyyy") & " where srno1=" & CStr(0) & " and IssueDocNo = " & "dd-MMM-yyyy"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc3180 @ 0x00fc3180]
delete from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc3180 @ 0x00fc3180]
select * from ldr1;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc3180 @ 0x00fc3180]
delete from ldr2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc3180 @ 0x00fc3180]
select * from ldr2;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc45d0 @ 0x00fc45d0]
select a.* from issuemst a, ldr1 b, ldr2 c where a.receiptfin = 'Y'   and a.millcode = b.acc_code   and a.itemcode = c.itemcode   and format(issuedocdate,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & Format(ctl_2fc.Text, "yyyymmdd") & "' order by a.itemcode,lotno;
-- VB6 Expression: "select a.* " & "from issuemst a, ldr1 b, ldr2 c " & "where a.receiptfin = 'Y' " & "  and a.millcode = b.acc_code " & "  and a.itemcode = c.itemcode " & "  and format(issuedocdate,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by a.itemcode,lotno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc45d0 @ 0x00fc45d0]
delete from tmplotcost;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc45d0 @ 0x00fc45d0]
select * from tmplotcost;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc45d0 @ 0x00fc45d0]
select a.*,b.mtr as FINMTR ,b.exc_amt from receiptdet a, receiptMst b where a.issuedocno =    and a.receiptdocno = b.receiptdocno;
-- VB6 Expression: "select a.*,b.mtr as FINMTR ,b.exc_amt " & "from receiptdet a, receiptMst b " & "where a.issuedocno = " & " " & "  and a.receiptdocno = b.receiptdocno "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc5fa0 @ 0x00fc5fa0]
select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm :: Proc_00fc5fa0 @ 0x00fc5fa0]
select * from Item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013042c0 @ 0x013042c0]
[Recordset.Find] "name = '${ctl_358.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_358.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013042c0 @ 0x013042c0]
select * from mr where itemcode = ${ctl_358.Value};
-- VB6 Expression: "select * " & "from mr " & "where itemcode = " & ctl_358.Value & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013055b0 @ 0x013055b0]
[Recordset.Find] "name = '${ctl_350.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & ctl_350.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: cboTranType_Validate @ 0x01305dc0]
[Recordset.Find] "name = '${txt_bt.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & txt_bt.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01306830 @ 0x01306830]
select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty from mp3 a, item b, trantype c where a.itemcode = b.itemcode   and a.bt = '" & IIf(0, "IS", "RC") & "'   and a.bt = c.bt   and a.tran_type = c.tran_type   and a.tran_type = '${ctl_344.Value}'   and a.itemcode = ${ctl_348.Value}   and trim(vchno) = '${Trim(cbo_300.Text)}' order by format(vchdate,'yyyymmdd'),vchno;
-- VB6 Expression: "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & "  and a.tran_type = '" & ctl_344.Value & "' " & "  and a.itemcode = " & ctl_348.Value & " " & "  and trim(vchno) = '" & Trim(cbo_300.Text) & "' " & "order by format(vchdate,'yyyymmdd'),vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01307c50 @ 0x01307c50]
[Recordset.Find] "tran_type = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
select * from ItemTrn where bt = '" & IIf(0, "IS", "RC") & "' order by doc_no,tran_type;
-- VB6 Expression: "select * from ItemTrn " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by doc_no,tran_type"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
select * from mp3 where bt = '" & IIf(0, "IS", "RC") & "' order by tran_type,vchno;
-- VB6 Expression: "select * from mp3 " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by tran_type,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
select * from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
[Recordset.Find] "Prog_name = 'PR';
-- VB6 Expression: [Recordset.Find] "Prog_name = 'PR'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01308e70 @ 0x01308e70]
Select * from trantype where bt = '" & IIf(0, "IS", "RC") & "' order by bt,name;
-- VB6 Expression: "Select * from trantype " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by bt,name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0130aaa0 @ 0x0130aaa0]
[Recordset.Find] "tran_type = '';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0130e760 @ 0x0130e760]
select * from trantypeser where bt = '${cbo_doc_no}'   and tran_type = '${cbo_doc_no!tran_type}'   and ser_val = '" & Format(txt_doc_date.Text, "yyyymm") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & cbo_doc_no & "' " & "  and tran_type = '" & cbo_doc_no!tran_type & "' " & "  and ser_val = '" & Format(txt_doc_date.Text, "yyyymm") & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0130e760 @ 0x0130e760]
select * from trantypeser where bt = '${mField_58!no_1}'   and tran_type = '${mField_58!tran_type}'   and ser_val = '" & Format(txt_doc_date.Text, "yymmdd") & "';
-- VB6 Expression: "select * from trantypeser " & "where bt = '" & mField_58!no_1 & "' " & "  and tran_type = '" & mField_58!tran_type & "' " & "  and ser_val = '" & Format(txt_doc_date.Text, "yymmdd") & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01311da0 @ 0x01311da0]
vVar_120;
-- VB6 Expression: vVar_120

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01311da0 @ 0x01311da0]
select * from trantypeser;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01311da0 @ 0x01311da0]
where bt = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013137c0 @ 0x013137c0]
Select * from mp3 where bt = '${IIf(0, mField_54!tran_type, txt_bt.Value)}'   and vchno = '${cbo_doc_no.Text}'   and tran_type = '${mField_54!tran_type}' order by bt,tran_type,vchno;
-- VB6 Expression: "Select * from mp3 " & "where bt = '" & IIf(0, mField_54!tran_type, txt_bt.Value) & "' " & "  and vchno = '" & cbo_doc_no.Text & "' " & "  and tran_type = '" & mField_54!tran_type & "' " & "order by bt,tran_type,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013137c0 @ 0x013137c0]
[Recordset.Find] "tran_type = '${mField_54!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_54!tran_type & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_013137c0 @ 0x013137c0]
[Recordset.Find] "vchno = '${cbo_doc_no.Text}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & cbo_doc_no.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01315560 @ 0x01315560]
select * from mp9 where bt = '${mRs!bt}'   and vchno = '${mRs!VchNo}'   and tran_type = '${mRs!tran_type}';
-- VB6 Expression: "select * from mp9 " & "where bt = '" & mRs!bt & "' " & "  and vchno = '" & mRs!VchNo & "' " & "  and tran_type = '" & mRs!tran_type & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_01315560 @ 0x01315560]
[Recordset.Find] "itemcode = ${CStr(Val(ctl_34c.Value))};
-- VB6 Expression: [Recordset.Find] "itemcode = " & CStr(Val(ctl_34c.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0131aae0 @ 0x0131aae0]
delete from ItemTrn where (bt = '${vVar_50}' or bt = 'IS')  and doc_no = '${vVar_a0}'   and tran_type = '${vVar_e0}';
-- VB6 Expression: "delete from ItemTrn " & "where (bt = '" & vVar_50 & "' or bt = 'IS')" & "  and doc_no = '" & vVar_a0 & "' " & "  and tran_type = '" & vVar_e0 & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0131c370 @ 0x0131c370]
select * from mp9 where bt = 'Transection Type Not Define'   and vchno = '${vVar_90}'   and tran_type = '${vVar_d0}';
-- VB6 Expression: "select * from mp9 " & "where bt = '" & "Transection Type Not Define" & "' " & "  and vchno = '" & vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0131e670 @ 0x0131e670]
[Recordset.Find] "tran_type = '${ctl_35c!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & ctl_35c!tran_type & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0131e670 @ 0x0131e670]
[Recordset.Find] "vchno = '${ctl_35c.Value}';
-- VB6 Expression: [Recordset.Find] "vchno = '" & ctl_35c.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm :: Proc_0131e670 @ 0x0131e670]
[Recordset.Find] "tran_type = '${mField_54!tran_type}';
-- VB6 Expression: [Recordset.Find] "tran_type = '" & mField_54!tran_type & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_0167eab0 @ 0x0167eab0]
select * from LastSavedBar order by ItemCode;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_0167edc0 @ 0x0167edc0]
Delete from stickrPrn;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_0167edc0 @ 0x0167edc0]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_0167edc0 @ 0x0167edc0]
insert into stickrPrn values (0,'');

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_0167edc0 @ 0x0167edc0]
insert into stickrPrn values (;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01680160 @ 0x01680160]
Delete from LastSavedBar;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01680160 @ 0x01680160]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01680160 @ 0x01680160]
insert into LastSavedBar values ( ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01680b20 @ 0x01680b20]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01680b20 @ 0x01680b20]
select * from catmast order by cat_desc;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01681480 @ 0x01681480]
gSql;
-- VB6 Expression: gSql

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01681480 @ 0x01681480]
select  itemcode as code ,name,0 as Qty,Cl_st as Closing  from item where CatNo in (;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01681480 @ 0x01681480]
) order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01681480 @ 0x01681480]
select  itemcode as code ,name,0 as Qty,Cl_st as Closing  from item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_01683190 @ 0x01683190]
select ItemCode from item where Name = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm :: Proc_016834b0 @ 0x016834b0]
select Name from item where ItemCode =;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_01685f10 @ 0x01685f10]
select a.bt,a.tran_type,a.vchno,a.vchdate,a.id_no,b.line_no,b.tran_nos,b.tran_qty,b.unit_rate as RATEQTY from pth a, ptl b where a.bt = b.bt   and a.id_no = b.id_no   and a.bt = 'PU'   and a.Acc_Code = '${CrystalReport_390.Value}'   and b.ItemCode = ${CrystalReport_394.Value}   and a.issuefull <> 'Y';
-- VB6 Expression: "select a.bt,a.tran_type,a.vchno,a.vchdate,a.id_no,b.line_no,b.tran_nos,b.tran_qty,b.unit_rate as RATEQTY " & "from pth a, ptl b " & "where a.bt = b.bt " & "  and a.id_no = b.id_no " & "  and a.bt = 'PU' " & "  and a.Acc_Code = '" & CrystalReport_390.Value & "' " & "  and b.ItemCode = " & CrystalReport_394.Value & " " & "  and a.issuefull <> 'Y' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_01687020 @ 0x01687020]
select distinct ItemCode,Name from item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_01687020 @ 0x01687020]
select distinct Item.ItemCode,Item.Name from (PTH INNER JOIN PTL ON (PTH.VchNo = PTL.VchNo) AND (PTH.ID_NO = PTL.ID_NO) AND (PTH.BT = PTL.BT))  INNER JOIN Item ON PTL.ItemCode = Item.ItemCode where pth.Acc_code = '${CrystalReport_390.Value}' order by item.name;
-- VB6 Expression: "select distinct Item.ItemCode,Item.Name from " & "(PTH INNER JOIN PTL ON (PTH.VchNo = PTL.VchNo) AND (PTH.ID_NO = PTL.ID_NO) AND (PTH.BT = PTL.BT)) " & " INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "where pth.Acc_code = '" & CrystalReport_390.Value & "' order by item.name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_01688840 @ 0x01688840]
select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt from issuemst a, accmst b, accmst c, item d where a.millcode = b.acc_code   and a.suppcode = c.acc_code   and a.itemcode = d.itemcode   and a.op_flag = '${mField_a0}'   and a.bt = 'IS'   and a.tran_type = '${mField_b0}'   and a.millcode = '${CrystalReport1.Value}'   and a.suppcode = '${CrystalReport_378.Value}'   and a.itemcode = ${CrystalReport_37c.Value}   and trim(issuedocno) = '${cbo_300.Text}' order by format(issuedocdate,'yyyymmdd'),issuedocno;
-- VB6 Expression: "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & CrystalReport_378.Value & "' " & "  and a.itemcode = " & CrystalReport_37c.Value & " " & "  and trim(issuedocno) = '" & cbo_300.Text & "' " & "order by format(issuedocdate,'yyyymmdd'),issuedocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_0168ad80 @ 0x0168ad80]
[Recordset.Find] "IssueDocNo = ${vVar_24};
-- VB6 Expression: [Recordset.Find] "IssueDocNo = " & vVar_24

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: flexSel_DblClick @ 0x0168b6e0]
${CStr(Val(cbo_384.Value))}   and issuedocno = 0;
-- VB6 Expression: CStr(Val(cbo_384.Value)) & " " & "  and issuedocno = 0 "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: flexSel_DblClick @ 0x0168b6e0]
select * from takadet;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: flexSel_DblClick @ 0x0168b6e0]
where bt = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
[Recordset.Find] "prog_name = 'TWSTAKAIS';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TWSTAKAIS'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from trantype where bt = 'PU'   and tran_type = '${Trim(vVar_4c)}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(vVar_4c) & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from trantype where bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from IssueMst where op_flag = '${mField_a0}'   and bt = 'IS'   and tran_type = '${mField_b0}' order by IssueDocNo;
-- VB6 Expression: "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from IssueDet where op_flag = '${mField_a0}'   and bt = 'IS'   and tran_type = '${mField_b0}' order by IssueDocNo,SrNo;
-- VB6 Expression: "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from AccMst where (Acc_type = '02')   and grp_flag <> 'Y' order by name,Acc_Code;
-- VB6 Expression: "select * from AccMst " & "where (Acc_type = '02') " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from AccMst where Acc_type = '52'   and grp_flag <> 'Y' order by name,Acc_Code;
-- VB6 Expression: "select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from Item order by name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Form_Load @ 0x01690ca0]
select * from Item order by ItemCode;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
[Recordset.Find] "ItemCode = ${CStr(Val(CrystalReport_394.Value))};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CStr(Val(CrystalReport_394.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
[Recordset.Find] "ItemCode = ${CrystalReport_394.Value};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CrystalReport_394.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
select * from itemtrn where bt = 'IS'   and tran_type = '${mField_b0}'   and doc_no = '${cbo_acc_code.Text}'   and ItemCode = ${CStr(Val(CrystalReport_394.Value))};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_acc_code.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_394.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
Delete * from IssueDet where op_flag = '${mField_a0}'   And IssueDocNo = ${cbo_acc_code.Text}   and bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
mField_7c;
-- VB6 Expression: mField_7c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
select * from takadet where issuedocno = ${CStr(Val(Trim(cbo_acc_code)))};
-- VB6 Expression: "select * from takadet " & "where issuedocno = " & CStr(Val(Trim(cbo_acc_code)))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
select * from takadet where issuedocno = 0     and bt = 'PU'   and id_no = '';
-- VB6 Expression: "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
update pth set issuefull = 'Y' where bt = 'PU'   and id_no = '';
-- VB6 Expression: "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
update pth set issuefull = 'N' where bt = 'PU'   and id_no = '';
-- VB6 Expression: "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Repl_Data @ 0x016945d0]
select * from IssueDet where op_flag = '${mField_a0}'   and bt = 'IS'   and tran_type = '${mField_b0}' order by IssueDocNo,SrNo;
-- VB6 Expression: "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Add_Pro @ 0x016a0030]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
[Recordset.Find] "ItemCode = ${CrystalReport_394.Value};
-- VB6 Expression: [Recordset.Find] "ItemCode = " & CrystalReport_394.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
delete from itemtrn where bt = 'IS'   and tran_type = '99'   and doc_no = '${cbo_acc_code.Text}'   and ItemCode = ${CStr(Val(CrystalReport_394.Value))};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '99' " & "  and doc_no = '" & cbo_acc_code.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_394.Value))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
mField_7c;
-- VB6 Expression: mField_7c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
Delete * from IssueDet where op_flag = '${mField_a0}'   And IssueDocNo = ${cbo_acc_code.Text};
-- VB6 Expression: "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & cbo_acc_code.Text & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
select * from takadet where issuedocno = ${CStr(Val(cbo_acc_code.Text))};
-- VB6 Expression: "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_acc_code.Text)) & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
select * from takadet where issuedocno = 0     and bt = 'PU'   and id_no = '${CrystalReport_394}';
-- VB6 Expression: "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & CrystalReport_394 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
update pth set issuefull = 'Y' where bt = 'PU'   and id_no = '${CrystalReport_394}';
-- VB6 Expression: "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & CrystalReport_394 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
update pth set issuefull = 'N' where bt = 'PU'   and id_no = '${CrystalReport_394}';
-- VB6 Expression: "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & CrystalReport_394 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Delete_Pro @ 0x016a27d0]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Save_Pro @ 0x016a6760]
Select * from IssueMst where op_flag = '${mField_a0}'   And MillCode = '${CrystalReport_38c.Value}'   and LotNo = '${Trim(cbo_35c)}'   and bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "Select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And MillCode = '" & CrystalReport_38c.Value & "' " & "  and LotNo = '" & Trim(cbo_35c) & "' " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Save_Pro @ 0x016a6760]
mField_7c;
-- VB6 Expression: mField_7c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Save_Pro @ 0x016a6760]
select * from IssueMst where op_flag = '${mField_a0}'   And IssueDocNo = ${cbo_acc_code.Text}   and bt = 'IS'   and tran_type = '${mField_b0}';
-- VB6 Expression: "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Save_Pro @ 0x016a6760]
[Recordset.Find] "Prog_Name = 'IssueDocNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "IssueDocNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Save_Pro @ 0x016a6760]
delete from itemtrn where bt = 'IS'   and tran_type = '${mField_b0}'   and doc_no = '${cbo_acc_code.Text}';
-- VB6 Expression: "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_acc_code.Text & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm :: Proc_016aa470 @ 0x016aa470]
[Recordset.Find] "issuedocno = ${CStr(Val(cbo_acc_code.Text))};
-- VB6 Expression: [Recordset.Find] "issuedocno = " & CStr(Val(cbo_acc_code.Text))

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: cboLotNo_Validate @ 0x016adb30]
[Recordset.Find] "lotno = '${txt_3fc.Value}';
-- VB6 Expression: [Recordset.Find] "lotno = '" & txt_3fc.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: cboLotNo_Validate @ 0x016adb30]
Select Name from Item where ItemCode = ${txt_38c};
-- VB6 Expression: "Select Name from Item where ItemCode = " & txt_38c

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b0100 @ 0x016b0100]
[Recordset.Find] "name = '${CrystalReport_3f8.Value}';
-- VB6 Expression: [Recordset.Find] "name = '" & CrystalReport_3f8.Value & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b0100 @ 0x016b0100]
${2 & vVar_34.Value}'   and ReceiptFin = 'N'   and tran_type = '01' order by IssueDocNo;
-- VB6 Expression: 2 & vVar_34.Value & "' " & "  and ReceiptFin = 'N' " & "  and tran_type = '01' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b0100 @ 0x016b0100]
select * from IssueMst;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b0100 @ 0x016b0100]
where millcode = ';

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b1f10 @ 0x016b1f10]
select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt from receiptmst a, accmst b, item d where a.suppcode = b.acc_code   and a.itemcode = d.itemcode   and a.tran_type = '${mField_e0}'   and a.suppcode = '${CrystalReport_3e4.Value}'   and a.lotno = '${cbo_314.Text}'   and a.itemcode = ${CrystalReport_3e8.Value}   and trim(receiptdocno) = '${cbo_320.Text}' order by format(receiptdocdate,'yyyymmdd'),receiptdocno;
-- VB6 Expression: "select a.receiptdocno,a.receiptdocdate,a.suppcode,b.name,a.itemcode,d.name,a.lotno,a.pcs,a.mtr,a.netamt " & "from receiptmst a, accmst b, item d " & "where a.suppcode = b.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.tran_type = '" & mField_e0 & "' " & "  and a.suppcode = '" & CrystalReport_3e4.Value & "' " & "  and a.lotno = '" & cbo_314.Text & "' " & "  and a.itemcode = " & CrystalReport_3e8.Value & " " & "  and trim(receiptdocno) = '" & cbo_320.Text & "' " & "order by format(receiptdocdate,'yyyymmdd'),receiptdocno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b3400 @ 0x016b3400]
select * from Item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016b9a50 @ 0x016b9a50]
[Recordset.Find] "ReceiptDocNo = '${vVar_24}';
-- VB6 Expression: [Recordset.Find] "ReceiptDocNo = '" & vVar_24 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from control;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
[Recordset.Find] "prog_name = 'TWSTAKARE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'TWSTAKARE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
[Recordset.Find] "prog_name = 'IT-AC-IN';
-- VB6 Expression: [Recordset.Find] "prog_name = 'IT-AC-IN'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
[Recordset.Find] "prog_name = 'JOB-CHG';
-- VB6 Expression: [Recordset.Find] "prog_name = 'JOB-CHG'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
[Recordset.Find] "prog_name = 'RECTRNTYPE';
-- VB6 Expression: [Recordset.Find] "prog_name = 'RECTRNTYPE'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from trantype where bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from ReceiptMst where bt = 'PU'   and tran_type = '${mField_e0}' order by ReceiptDocNo;
-- VB6 Expression: "select * from ReceiptMst " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "order by ReceiptDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from IssueMst where tran_type = '01' order by IssueDocNo;
-- VB6 Expression: "select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from Item order by Name;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
select * from AccMst where (acc_type = '52')   and grp_flag <> 'Y' order by name;
-- VB6 Expression: "select * from AccMst " & "where (acc_type = '52') " & "  and grp_flag <> 'Y' " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
[Recordset.Find] "prog_name = 'EXCPLA';
-- VB6 Expression: [Recordset.Find] "prog_name = 'EXCPLA'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from inf where bt = 'PU'   and id_no < '9000000000' order by vchdate,bt,tran_type,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and id_no < '9000000000' " & "order by vchdate,bt,tran_type,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from eff where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from eff " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from accbom order by compon_code,parent_code;
-- VB6 Expression: "Select * from accbom " & "order by compon_code,parent_code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from accmst order by name;
-- VB6 Expression: "Select * from accmst " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from PTH where bt = 'PU' order by vchno;
-- VB6 Expression: "Select * from PTH " & "where bt = 'PU' " & "order by vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Form_Load @ 0x016bcb20]
Select * from PTL where bt = 'PU' order by id_no,vchno,line_no;
-- VB6 Expression: "Select * from PTL " & "where bt = 'PU' " & "order by id_no,vchno,line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
select * from receiptdet where receiptdocno = '${CrystalReport_3f8.Value}'   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & CrystalReport_3f8.Value & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
delete from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = ''   and ItemCode = ${CrystalReport_3f8.Value};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & "' " & "  and ItemCode = " & CrystalReport_3f8.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
select * from takadet where bt = 'PU'   and tran_type = '${mField_e0}'   and vchno = '';
-- VB6 Expression: "select * from takadet " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and vchno = '" & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
Select * from IssueMst where IssueDocNo = ${ctl_3ec.Value}   and tran_type = '01';
-- VB6 Expression: "Select * from IssueMst " & "where IssueDocNo = " & ctl_3ec.Value & " " & "  and tran_type = '01'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
select * from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = ''   and ItemCode = ${ctl_3ec.Value};
-- VB6 Expression: "select * from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & "' " & "  and ItemCode = " & ctl_3ec.Value

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
select * from billhist where bt = 'PU'   and tran_type = '${mField_e0}'   and vchno = '${mField_dc}';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and vchno = '" & mField_dc & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
select * from billhist where bt = 'PU'   and tran_type = '98'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
Select * from inf where bt = 'PU'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '98' '   and tran_type = '98' order by bt,vchno;
-- VB6 Expression: "Select * from inf " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
Select * from ExcPla where bt = 'PU'   and vchno = 'select * from billhist where bt = 'PU'   and tran_type = '98' '   and tran_type = '98'   and tran_type2 = '${mField_e0}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016c2a70 @ 0x016c2a70]
Select * from IssueMst where tran_type = '01' order by IssueDocNo;
-- VB6 Expression: "Select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Data_Assign @ 0x016d2040]
[Recordset.Find] "acc_code = '';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Data_Assign @ 0x016d2040]
select * from receiptdet where receiptdocno = ''   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Data_Assign @ 0x016d2040]
[Recordset.Find] "ItemCode = '';
-- VB6 Expression: [Recordset.Find] "ItemCode = '" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Data_Assign @ 0x016d2040]
select * from takadet where bt = 'PU'   and tran_type = '${mField_e0}'   and vchno = '${cbo_358.Text}'   and line_no = ${CStr(ctl_3ec.WindowTitle)} order by line;
-- VB6 Expression: "select * from takadet " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and vchno = '" & cbo_358.Text & "' " & "  and line_no = " & CStr(ctl_3ec.WindowTitle) & " " & "order by line"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Data_Assign @ 0x016d2040]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Add_Pro @ 0x016d89e0]
[Recordset.Find] "Prog_Name = 'PU';
-- VB6 Expression: [Recordset.Find] "Prog_Name = 'PU'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Add_Pro @ 0x016d89e0]
[Recordset.Find] "Prog_Name = 'ReceiptNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "ReceiptNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Delete_Pro @ 0x016d9ea0]
[Recordset.Find] "Prog_Name = 'ReceiptNo';
-- VB6 Expression: [Recordset.Find] "Prog_Name = '" & "ReceiptNo" & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Delete_Pro @ 0x016d9ea0]
Select * from IssueMst where tran_type = '01' order by IssueDocNo;
-- VB6 Expression: "Select * from IssueMst " & "where tran_type = '01' " & "order by IssueDocNo"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Delete_Pro @ 0x016d9ea0]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016dbac0 @ 0x016dbac0]
select * from ReceiptMst where ReceiptDocNo = '${cbo_358.Text}'   and bt = 'PU'   and tran_type = '${mField_e0}';
-- VB6 Expression: "select * from ReceiptMst " & "where ReceiptDocNo = '" & cbo_358.Text & "' " & "  and bt = 'PU' " & "  and tran_type = '" & mField_e0 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e1290 @ 0x016e1290]
[Recordset.Find] "receiptdocno = '${cbo_358.Text}';
-- VB6 Expression: [Recordset.Find] "receiptdocno = '" & cbo_358.Text & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
select * from receiptdet where receiptdocno = '${vVar_4c}'   and tran_type = '${mField_e0}' order by line_no;
-- VB6 Expression: "select * from receiptdet " & "where receiptdocno = '" & vVar_4c & "' " & "  and tran_type = '" & mField_e0 & "' " & "order by line_no"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
[Recordset.Find] "ItemCode = '${vVar_4c}';
-- VB6 Expression: [Recordset.Find] "ItemCode = '" & vVar_4c & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
delete from itemtrn where bt = 'PU'   and tran_type = '${mField_e0}'   and doc_no = '${cbo_358.Text}'   and ItemCode = ${mField_44};
-- VB6 Expression: "delete from itemtrn " & "where bt = 'PU' " & "  and tran_type = '" & mField_e0 & "' " & "  and doc_no = '" & cbo_358.Text & "' " & "  and ItemCode = " & mField_44

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
mField_70;
-- VB6 Expression: mField_70

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
Select * from IssueMst where IssueDocNo = ${mField_44}   and tran_type = '01';
-- VB6 Expression: "Select * from IssueMst " & "where IssueDocNo = " & mField_44 & " " & "  and tran_type = '01'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Del_Pro @ 0x016e1840]
delete from receiptdet where receiptdocno = '${mField_44}'   and tran_type = '${mField_e0}';
-- VB6 Expression: "delete from receiptdet " & "where receiptdocno = '" & mField_44 & "' " & "  and tran_type = '" & mField_e0 & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
select * from inf where bt = 'PU'   and id_no = '${mField_dc}';
-- VB6 Expression: "select * from inf " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
select * from eff where bt = 'PU'   and id_no = '${mField_dc}';
-- VB6 Expression: "select * from eff " & "where bt = 'PU' " & "  and id_no = '" & mField_dc & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
Select * from ExcPla where bt = 'PU'   and vchno = '${cbo_358}'   and tran_type = '98'   and tran_type2 = '${mField_e0}' order by bt,vchno;
-- VB6 Expression: "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & cbo_358 & "' " & "  and tran_type = '98' " & "  and tran_type2 = '" & mField_e0 & "' " & "order by bt,vchno"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
select * from eff where bt = ''   and id_no = '9${Right(0, 9)}';
-- VB6 Expression: "select * from eff " & "where bt = '" & "' " & "  and id_no = '9" & Right(0, 9) & "' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
delete * from billhist;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmReceiptTWSLot.frm :: Proc_016e5830 @ 0x016e5830]
delete * from takadet;

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmStkTransfer.frm :: Proc_016fc1c0 @ 0x016fc1c0]
delete from itemtrn where bt = 'PU'   and mid(doc_no,1,2) = 'O-';
-- VB6 Expression: "delete from itemtrn " & "where bt = 'PU' " & "  and mid(doc_no,1,2) = 'O-' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmStkTransfer.frm :: Proc_016fc1c0 @ 0x016fc1c0]
select * from itemtrn where itemcode = 0   and bt = 'PU' order by tran_date desc;
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & "0" & " " & "  and bt = 'PU' " & "order by tran_date desc"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmStkTransfer.frm :: Proc_016fc1c0 @ 0x016fc1c0]
select * from itemtrn where itemcode = 0 order by tran_date;
-- VB6 Expression: "select * from itemtrn " & "where itemcode = " & "0" & " " & "order by tran_date"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmStkTransfer.frm :: Proc_016fc1c0 @ 0x016fc1c0]
select b.*, a.refno,a.refdate from ptl b, pth a where a.bt = b.bt   and a.tran_type = b.tran_type   and a.id_no = b.id_no   and b.itemcode = 0   and b.bt = 'select * from itemtrn where itemcode = 0   and bt = 'PU' order by tran_date desc'  and b.id_no = '${vVar_100}';
-- VB6 Expression: "select b.*, a.refno,a.refdate " & "from ptl b, pth a " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.id_no = b.id_no " & "  and b.itemcode = " & "0" & " " & "  and b.bt = '" & "select * from itemtrn " & "where itemcode = " & "0" & " " & "  and bt = 'PU' " & "order by tran_date desc" & "'" & "  and b.id_no = '" & vVar_100 & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMissChNo.frm :: Proc_0176e9d0 @ 0x0176e9d0]
select * from lrh where bt = 'SL'   and val(lr_no) = ${CStr(vVar_1c)};
-- VB6 Expression: "select * from lrh " & "where bt = 'SL' " & "  and val(lr_no) = " & CStr(vVar_1c) & " "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_01823910 @ 0x01823910]
[Recordset.Find] "acc_code = '${ctl_320!acc_code}';
-- VB6 Expression: [Recordset.Find] "acc_code = '" & ctl_320!acc_code & "'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(fieldname) = 'SGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'SGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(name) = 'SGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'SGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(fieldname) = 'CGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'CGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(name) = 'CGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'CGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(fieldname) = 'IGST';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'IGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(name) = 'IGST';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'IGST'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(fieldname) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'GVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(name) = 'GVAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'GVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(fieldname) = 'ADDVAT';
-- VB6 Expression: "select * from addons " & "where trim(fieldname) = 'ADDVAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from addons where trim(name) = 'ADD VAT';
-- VB6 Expression: "select * from addons " & "where trim(name) = 'ADD VAT'"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from accmst order by name,acc_Code;
-- VB6 Expression: "select * from accmst " & "order by name,acc_Code"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018243b0 @ 0x018243b0]
select * from item order by name;
-- VB6 Expression: "select * from item " & "order by name"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018259c0 @ 0x018259c0]
select b.refdate,b.refno,a.*,b.vchdate,c.name from ptl a, pth b, accmst c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_320.Value}   and a.bt = 'PU'   and format(b.refdate,'yyyymmdd') >= '" & Format(ctl_31c.Value, "yyyymmdd") & "'   and b.acc_code = '${mField_70}' Union select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name from ptl a, pth b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno    and a.itemcode = ${ctl_320.Value}   and a.bt = 'MA';
-- VB6 Expression: "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'PU' " & "  and format(b.refdate,'yyyymmdd') >= '" & Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'MA' "

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018259c0 @ 0x018259c0]
select b.refdate,b.refno,a.*,b.vchdate,c.name from ptl a, pth b, accmst c where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno   and b.acc_code = c.acc_code   and a.itemcode = ${ctl_320.Value}   and a.bt = 'SL'   and format(b.refdate,'yyyymmdd') >= '" & Format(ctl_31c.Value, "yyyymmdd") & "'   and b.acc_code = '${mField_70}' Union select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name from ptl a, pth b where a.bt = b.bt   and a.tran_type = b.tran_type   and a.vchno = b.vchno    and a.itemcode = ${ctl_320.Value}   and a.bt = 'ML'   and b.acc_code = '${mField_70}' order by 1,2;
-- VB6 Expression: "select b.refdate,b.refno,a.*,b.vchdate,c.name " & "from ptl a, pth b, accmst c " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and b.acc_code = c.acc_code " & "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'SL' " & "  and format(b.refdate,'yyyymmdd') >= '" & Format(ctl_31c.Value, "yyyymmdd") & "' " & "  and b.acc_code = '" & mField_70 & "' " & "Union " & "select b.refdate,b.refno,a.*,b.vchdate, 'MA' as name " & "from ptl a, pth b " & "where a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & " " & "  and a.itemcode = " & ctl_320.Value & " " & "  and a.bt = 'ML' " & "  and b.acc_code = '" & mField_70 & "' " & "order by 1,2"

-- [Source: Forms/Transactions_Textile_Mill_JobWork/frmMhiYera.frm :: Proc_018259c0 @ 0x018259c0]
select * from pthl where bt = '${mRsCheck!bt}'   and id_no = '${mRsCheck!id_no}';
-- VB6 Expression: "select * from pthl " & "where bt = '" & mRsCheck!bt & "' " & "  and id_no = '" & mRsCheck!id_no & "' "
