# Codddd — AccLink Reconstructed VB6 & SQL Codebase

This repository hosts the complete reconstructed **VB6 & SQL query-logic codebase** for
**AccLink** (`Account.exe` / `AccNew.exe`) — *Accurate Accounting & Textile ERP*.

The code was reconstructed from the original executable's MSVBVM60 x86 instruction stream,
COM vtable dispatch tables, and UTF-16LE BSTR constant pools, and delivered as
`AccLink_Reconstructed_VB6_SQL.zip` (imported from Google Drive).

> **Latest update (2026-12-04):** a static-repair pass over the reconstructed source is
> included — 189 files repaired (C-style `0x...` tokens converted to VB6 `&H...` literals,
> import-table quote/comment artifacts removed, missing UserControl `Property Get/Let/Set`
> interfaces restored, recovered database field names applied, `AccLT.ctl` registered in
> `AccLink.vbp`), plus a new [`AccLink/VERIFICATION_REPORT.md`](AccLink/VERIFICATION_REPORT.md)
> documenting the static checks run and the outstanding compile blockers.

## What's inside

| Path | Contents |
|---|---|
| [`AccLink/AccLink.vbp`](AccLink/AccLink.vbp) | Original Visual Basic 6.0 project file |
| [`AccLink/Modules/`](AccLink/Modules) | 6 standard VB6 modules (`.bas`) — SQL builders, reporting, print/file helpers |
| [`AccLink/Classes/`](AccLink/Classes) | 1 class module (`.cls`) — tax/charge add-on calculations |
| [`AccLink/UserControls/`](AccLink/UserControls) | 5 ActiveX UserControls (`.ctl`) — lookup textbox, validated entry, navigation, company banner |
| [`AccLink/Forms/`](AccLink/Forms) | 210 VB6 forms (`.frm`) organized by ERP functional domain (masters, transactions, reports, system admin) |
| [`AccLink/Database/`](AccLink/Database) | 13 `.sql` files — reconstructed Access/Jet schema (124 tables), saved queries, crosstabs, and per-domain SQL logic, plus SQL Server dual-mode connection config |
| [`AccLink/Reports_Formulas/`](AccLink/Reports_Formulas) | Crystal Reports selection formulas & bindings (`.bas`) |
| [`AccLink/README.md`](AccLink/README.md) | Full architecture, database & SQL logic reference |
| [`AccLink/VERIFICATION_REPORT.md`](AccLink/VERIFICATION_REPORT.md) | Repair-pass verification report, incl. outstanding compile blockers |

**Totals:** 239 files — 6 `.bas` modules, 1 `.cls`, 5 `.ctl`, 210 `.frm` forms, 13 `.sql`,
1 `.vbp`, the project `README.md`, and the `VERIFICATION_REPORT.md` — covering 5,085+
SQL / ADO query expressions.

## Opening the project

- All source files are plain text and can be viewed/diffed in any editor or on GitHub directly.
- To compile or edit the project properly, open `AccLink/AccLink.vbp` with
  **Visual Basic 6.0** (VB6 IDE) on Windows; the `.frm`, `.cls`, `.ctl`, and `.bas`
  files are VB6-native formats.
- The `.sql` files under `AccLink/Database/` document the Microsoft Access (Jet) schema
  and query logic; they can be read as-is or adapted for SQL Server (see
  `Database/SQLServer_Mode/`).

See [`AccLink/README.md`](AccLink/README.md) for the detailed module-by-module and
database-by-database reference.
