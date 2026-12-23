---
description: SQL Server schema, stored procedures and Crystal Reports conventions
paths:
  - "LISDatabaseSchema/**"
  - "**/*.sql"
  - "**/*.rpt"
  - "**/Reports/**"
---

# SQL & reports

- `LISDatabaseSchema/LIS Database Schema.sql` is a **UTF-16 LE** SSMS script of the production DB
  `LABCLMMRH`. Read it with `encoding='utf-16'`. If you rewrite it, keep UTF-16.
- Schema changes go in a new versioned script, following the pattern of
  `New Lab-I System v2/MS SQL SCRIPT UPDATES/LMS_DB_VERSION_4.0_UPDATE.sql`. Never edit the full schema
  dump for a migration.
- Stored procedures follow `sp_<Verb><Noun>`. Report procedures are `sp_rpt*`.
- Before changing a proc's parameters or result columns, find every caller:
  - VB6 string literals
  - Crystal `.rpt` files
  - other procs (`EXEC`)

  Use `graphify query "callers of sp_X"` or the `lis-sql-trace` skill.
- `.rpt` files are binary. Don't modify them. They are edited in Crystal Reports designer. You can only
  read their embedded proc names.
- Never run SQL against a live server unless the user gives explicit approval and a connection.
