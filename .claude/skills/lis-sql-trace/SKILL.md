---
name: lis-sql-trace
description: Trace a SQL Server stored procedure or table through the LIS — which VB6 procedures, forms, plugins and Crystal reports call it, and which tables it reads/writes. Use before changing a proc/table, or when asked "where is sp_X used" / "what touches table Y".
---

# Trace a stored procedure or table

## 1. From the graph (fast)

```powershell
graphify explain "sp_GetInstRequestInfo2"
graphify query "who calls sp_GetInstRequestInfo2 and which tables does it write" --dfs
```

The relevant edges are:

- `calls_sp`: a VB6 procedure or Crystal report (`rpt_*`) calls the procedure. VB6 callers are matched on
  string literals.
- `calls_sp` between `sql_*` nodes: an `EXEC` inside another procedure.
- `reads` / `writes`: proc to table. These are regex-derived from `FROM/JOIN` and
  `INTO/UPDATE/DELETE FROM`.
- `sql_kind=proc_unresolved`: the code references the procedure, but the schema dump doesn't define it.
  It may be dropped, renamed, or live in another database.

## 2. Confirm in source (the graph is regex-based)

- Read the proc in `LISDatabaseSchema/LIS Database Schema.sql`, which is UTF-16:

  ```python
  t = open(p, encoding='utf-16').read()
  ```

  Then find `CREATE PROCEDURE [dbo].[sp_X]`.
- Grep the VB6 callers to see how parameters are built:

  ```text
  Grep pattern "sp_X" glob "*.{bas,frm,cls}"
  ```

  Exclude `*-Luis-PC*` and `*-L-WRFABROA*` copies.
- Crystal reports: list the `rpt_*` callers. They can only be changed in the Crystal designer.

## 3. Report back

Give the caller list grouped by project (main app, plugin, form DLL, report), the tables touched, and the
blast radius of the proposed change. Never run SQL against a server without explicit approval.
