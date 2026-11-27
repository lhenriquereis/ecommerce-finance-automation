# Synthetic data and spreadsheet summaries

All records are fictional. Import CSV using semicolon separators and Brazil locale; verify dates and numeric values. `Gastos` and `Saques` store date, description, amount, person and month in A:E; N:T contain technical metadata. `Faturamento` stores archived monthly balances in D:F, not individual transactions. Do not copy archive balances into `Saques`.

Optional spreadsheet summary: place a month-start date in A5 of a separate `Geral` sheet. Use the following formula in B5 for receipts (Brazilian formula separators):

```text
=SUMIFS(Saques!C:C;Saques!A:A;">="&A5;Saques!A:A;"<"&EDATE(A5;1);Saques!P:P;"<>Pendente";Saques!P:P;"<>Cancelado")+SUMIFS(Faturamento!F:F;Faturamento!D:D;">="&A5;Faturamento!D:D;"<"&EDATE(A5;1))
```

For expenses in C5:

```text
=SUMIFS(Gastos!C:C;Gastos!A:A;">="&A5;Gastos!A:A;"<"&EDATE(A5;1);Gastos!P:P;"<>Pendente";Gastos!P:P;"<>Cancelado";Gastos!Q:Q;"<>Não")
```

D5: `=B5-C5`. Use `=EDATE(A5;1)` in A6 and copy down. For a fully automatic month list, replace the month column with an expanding `SEQUENCE`/`EDATE` formula and sum using `MAP` (ensure sufficient grid rows). These formulas are optional; the dashboard works without them.
