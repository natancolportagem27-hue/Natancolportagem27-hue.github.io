# Excel KPI report generator

Python script that builds a formatted financial workbook with three sheets and real Excel formulas.

**Português:** script Python que gera uma pasta financeira formatada com três abas e fórmulas reais do Excel.

## What it creates

| Sheet | Role |
| --- | --- |
| `Dashboard` | KPI cards for Revenue, Expenses, Net Profit, and Margin, plus a category snapshot |
| `Transactions` | Sample 2026 ledger with filters, data validation, and currency formatting |
| `Monthly Summary` | `SUMIFS` totals by month, Net Profit, Margin, `AVERAGE` rows, and a clustered column chart |

Dashboard cards reference the Monthly Summary totals. Monthly Summary reads Transactions with `SUMIFS`. If you edit a transaction amount or type, Excel recalculates the rest of the file.

## Requirements

- Python 3.9+
- [openpyxl](https://openpyxl.readthedocs.io/)

```bash
pip install openpyxl
```

## Usage

From the repository root:

```bash
python3 demos/excel-automation/generate_kpi_report.py
```

Write the file somewhere else:

```bash
python3 demos/excel-automation/generate_kpi_report.py --output /tmp/kpi_report.xlsx
```

The default output is `demos/excel-automation/kpi_report.xlsx`.

## Formula examples

Monthly revenue for January:

```excel
=SUMIFS(Transactions!$F$5:$F$26,Transactions!$E$5:$E$26,"Revenue",Transactions!$A$5:$A$26,">="&DATE(2026,B5,1),Transactions!$A$5:$A$26,"<"&DATE(2026,B5+1,1))
```

Margin:

```excel
=IF(C5=0,0,E5/C5)
```

Dashboard revenue card:

```excel
='Monthly Summary'!C17
```

## Notes

- Sample amounts are illustrative and stored in BRL.
- `Transactions` includes a dropdown so Type stays `Revenue` or `Expense`.
- Open the generated file in Excel, LibreOffice, or Google Sheets (upload the `.xlsx`).

---

## Uso (PT-BR)

```bash
pip install openpyxl
python3 demos/excel-automation/generate_kpi_report.py
```

O arquivo gerado contém as abas `Dashboard`, `Transactions` e `Monthly Summary`, com fórmulas `SUMIFS`, `AVERAGE` e cálculo de margem.
