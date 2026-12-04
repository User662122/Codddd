-- =============================================================================
-- Accurate.Mdb — Saved MS Access Queries ([QueryOutUnion], [QueryUnAdj], [QueryOpPay])
-- Queries referencing pre-saved MS Access QueryDefs in Accurate.Mdb
-- Total Reconstructed SQL Logic Entries: 3
-- =============================================================================

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOutUnion];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryUnAdj];

-- [Source: Forms/Reports_Ledger_FinalAccounts/frmOutStand_Qry.frm :: Proc_012e7580 @ 0x012e7580]
insert into TmpOutstanding Select * from [QueryOpPay];
