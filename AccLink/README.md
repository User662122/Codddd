# AccLink (`Account.exe` / `AccNew.exe`) — Reconstructed VB6 & SQL Query Logic Codebase

This repository contains the complete SQL query logic, ADO database access layer, and Visual Basic 6.0 project structure reconstructed from `AccNew.exe` (`AccLink.vbp` — *Accurate Accounting & Textile ERP*).

All **222 VB6 objects** (`6` Standard Modules, `1` Class Module, `5` UserControls, and `210` Forms) and **5,085+ SQL / ADO query expressions** (including all **268 large procedures** where standard C decompilation timed out, such as `Modulereg_dos.bas`) were reconstructed directly from the MSVBVM60 x86 instruction stream, COM vtable dispatch tables, and UTF-16LE BSTR constant pools.

---

## Project & Folder Structure

```text
AccLink/
├── AccLink.vbp                                      # Original Visual Basic 6.0 Project File
├── README.md                                        # Architecture, Database & SQL Logic Reference
├── Modules/                                         # Standard VB6 Modules (.bas)
│   ├── MainModule.bas                               # Sub Main, Global Connections, OpenRecordset, PostLedgerVoucher, Security, BOM
│   ├── modulereg.bas                                # Accounting & Stock Register SQL Builders + Crystal Report Formulas
│   ├── Modulereg_dos.bas                            # DOS / Dot-Matrix Register & Voucher SQL Query Procedures
│   ├── ModPrintFile.bas                             # Print Setup & File Output Helpers
│   ├── Modulefinrep.bas                             # Financial Report Module Declarations
│   └── Mod_ReportNew.bas                            # Extended Report Module Declarations
├── Classes/                                         # VB6 Class Modules (.cls)
│   └── AccTextAddOns.cls                            # Tax/Charge Add-On Calculation Class
├── UserControls/                                    # ActiveX UserControls (.ctl)
│   ├── AccLT.ctl                                    # Database SQL Lookup TextBox Control
│   ├── AccText.ctl                                  # Validated Data-Entry TextBox Control
│   ├── AccUtility.ctl                               # Master/Transaction Toolbar & Navigation Control
│   ├── AccUtilityN.ctl                              # Extended Transaction Navigation Control
│   └── CompTitle.ctl                                # Company Header / Title Banner Control
├── Forms/                                           # 210 VB6 Forms Organized by ERP Functional Domain (.frm)
│   ├── System_Admin_And_Company/                    # MDIMainAcc, frmCompany, frmSysSetup, frmPass, frmYearEnd, frmBackUp, etc.
│   ├── Masters/                                     # frmMaster, frmTaxMast, frmCatMst, frmColorMst, frmDesign, frmMill, frmAddon, etc.
│   ├── Transactions_Sales_Purchase_Orders/          # frmSaleBill, frmPurchaseNew, frmSauda, frmPO, frmBill2Bill2006New, etc.
│   ├── Transactions_Banking_JV_Cash/                # frmBankCash, frmBankRecPay, frmReceiptVoucher, frmJv1new, frmVoucharJV, etc.
│   ├── Transactions_Textile_Mill_JobWork/           # frmIssueTWS, frmReceiptTWSEMB, frmJobIssue, frmJobReceipt, frmProduction, etc.
│   ├── Reports_Ledger_FinalAccounts/                # FrmLgrInq, FrmLdrPrnTree, frmTbrSum, frmPlr, frmBls, frmRojMal, frmOutStand, etc.
│   └── Reports_Registers_Stock_Tax/                 # frmSalPurReg, frmSalPurRegTax, frmRptStock, frmVat201, frmTDS, frmGstReconsile, etc.
├── Database/                                        # Pure SQL Schema, DDL, Saved Queries, Crosstabs & Domain DML (.sql)
│   ├── Accurate_Mdb/                                # Active Company/Year Accounting & Inventory DB (\DBF\Accurate.Mdb)
│   │   ├── 00_Reconstructed_Database_Schema.sql     # Reconstructed CREATE TABLE Schema (124 tables) & Raw DDL
│   │   ├── 01_TempTables_InsertSelect_And_SelectInto.sql # Working/Report Table INSERT INTO ... SELECT & SELECT INTO Queries
│   │   ├── 02_Saved_Queries_And_Views.sql           # Queries against Access QueryDefs ([QueryOutUnion], [QueryUnAdj], [QueryOpPay])
│   │   ├── 03_Crosstab_Transform_Pivot_Queries.sql  # MS Access Jet TRANSFORM ... PIVOT Crosstab SQL Queries
│   │   ├── 04_Core_Modules_SQL.sql                  # SQL Logic from MainModule.bas, modulereg.bas & Modulereg_dos.bas
│   │   ├── 05_Masters_And_System_SQL.sql            # SQL Logic from Masters & System Administration Forms
│   │   ├── 06_Sales_Purchase_Banking_JV_SQL.sql     # SQL Logic from Sales, Purchase, Orders, Banking & JV Forms
│   │   ├── 07_Textile_Mill_JobWork_Production_SQL.sql # SQL Logic from Mill, Twisting, Embroidery, Yarn, Taka & Challan Forms
│   │   └── 08_Ledger_FinalAccounts_Registers_GST_VAT_TDS_SQL.sql # Ledger, Trial Balance, P&L, Balance Sheet, GST, VAT & TDS SQL
│   ├── AccMain_Mdb/
│   │   └── accmain_company_comploc_sysinfo.sql      # Multi-Company & Location Directory DB (\dbf\accmain.mdb; Password: ACCADMIN)
│   ├── AccPass_Mdb/
│   │   └── accpass_users_permissions_sysmenu.sql    # User Authentication & Form/Menu Rights DB (\AccPass.Mdb; Password: accpass0)
│   ├── Accurate_Log_Mdb/
│   │   └── accurate_log_error_audit.sql             # Runtime Error Audit Log DB (\DBF\Accurate_Log.Mdb)
│   └── SQLServer_Mode/
│       └── sqlserver_dual_mode_connection.sql       # Dual-Engine Jet 4.0 OLEDB vs SQL Server (SQLOLEDB.1) Connection Config
└── Reports_Formulas/
    └── CrystalReports_SelectionFormulas_And_Bindings.bas # 578 Crystal Reports (.rpt) Bindings, Formulas & SelectionFormulas
```

---

## Database Architecture & Connection Topology

Defined in `Modules/MainModule.bas`:

| Global Variable | ADO Type | Backing Database / Purpose |
| :--- | :--- | :--- |
| `gCon` | `ADODB.Connection` | Active Company & Financial Year database (`<gDataPath>\DBF\Accurate.Mdb` or SQL Server `PIYUSHACC`) |
| `gConMain` | `ADODB.Connection` | Master Company & Location registry (`<App.Path>\dbf\accmain.mdb`, tables `company`, `comploc`, `sysinfo`) |
| `gConPass` | `ADODB.Connection` | Security, Users, Form Rights & Menu Access (`<App.Path>\AccPass.Mdb`, tables `pass`, `passline`, `sysmenu`) |
| `gConTarget` | `ADODB.Connection` | Secondary Company/Location connection used for multi-branch master sync and year-end transfers |
| `gConLog` | `ADODB.Connection` | Error Logging database (`<App.Path>\DBF\Accurate_Log.Mdb`, table `Error_Log`) |
| `gDbType` | `Integer` | `0` = Microsoft Jet 4.0 OLEDB (`Microsoft.Jet.OLEDB.4.0`), `<> 0` = Microsoft SQL Server (`SQLOLEDB.1`) |

### Core Data-Access Helpers (`Modules/MainModule.bas`)
- `OpenConnection(pPath, pPassword, pCon)` (`0x00703870`): Opens `ADODB.Connection` with `adUseClient` (`CursorLocation = 3`) in either Jet 4.0 or SQL Server mode.
- `OpenRecordset(pRs, pSql)` (`0x007087c0`) & `OpenRecordsetCon(pRs, pSql, pCon)` (`0x00708860`): Opens dynamic/optimistic `ADODB.Recordset` on `gCon` or an explicit connection.
- `PostLedgerVoucher(...)` (`0x00708d10`): Central double-entry accounting posting routine writing voucher headers/lines to `inf` and ledger postings to `eff`.
- `CheckUserFormRights(pFormCaption)` (`0x0070b100`) & `ApplyMenuSecurity(pForm)` (`0x0070b7c0`): Queries `pass`, `passline`, and `sysmenu` to set `gCanAdd`, `gCanEdit`, `gCanDelete`, and `gReadOnlyMode`.
- `UpdateBOMLevel_Master` / `UpdateBOMLevel_Tree` / `RebuildAccountHierarchy`: Traverses `accmst` and `accbom` to maintain hierarchical account group levels (`final_grp`, `grp_flag`).
- `IsRecordExist(pTable, pField, pValue)` (`0x00718810`) & `FillComboSQL(pTable, pField, pCombo, pWhere)` (`0x00718ae0`): Dynamic SQL lookup and combo-population helpers.
- `GetNextUID()` (`0x00718fe0`): Atomic sequence generator against the `uid` table.
- `Error_Log(pFormName, pProcName, pErrNo, pErrDesc)` (`0x00711090`): Inserts structured error audit rows into `Error_Log`.


## Repair and verification notes

This delivery includes a static-repair pass over the reconstructed VB6 source and database SQL. The pass corrected VB6-invalid C-style hexadecimal tokens, repaired the import-table quote/comment corruption, restored missing UserControl property interfaces, corrected the recovered database field names, exported the address-named shared routines for cross-module visibility, and added the `AccLT` UserControl to the project manifest. The five UserControls now expose VB6 `Property Get/Let/Set` members; `AccTextAddOns.cls` is represented as a helper class without undeclared PropertyPage controls.

Static checks performed: all project-manifest paths resolve; the source has 210 forms and 13 SQL files; no C-style `0x...` integer tokens remain outside string literals/comments; no lifter `('IAT', ...)` comment injections remain; the automated VB6 parenthesis/If-block checker reports no findings; and the code has no malformed `_Let`/`_Get`/`_Set`-named Sub/Function declarations. The selected fields were cross-checked against the reconstructed database schema.

**Recovery limitations:** fourteen native routines had call sites but no recoverable VB6 body in the source set. Explicit no-op `Proc_...` entry points were added to keep those cross-module names bindable; they are marked in `Modules/MainModule.bas` and are not claimed as functionally reconstructed. A follow-up scan also found 77 unresolved `0.<member>` receiver placeholders across 11 VB6 files (including controls and report catalog code); these are likely lifter artifacts and must be resolved before a true VB6 compile. This workspace does not include the Windows VB6/ADO/Crystal Reports toolchain, so a native VB6 compile or runtime validation was not performed. The SQL scripts are reconstructed reference/schema/query files and should be tested against a disposable database before production use.
