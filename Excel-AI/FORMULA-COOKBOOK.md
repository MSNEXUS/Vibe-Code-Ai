# Excel AI — Formula Cookbook

Original examples and explanations for common spreadsheet tasks. The topic selection is informed by the ExcelTable Formula Examples collection; this is not a copy of its articles or workbooks.

## 1. Basic calculations and references

| Task | Formula | Notes |
|---|---|---|
| Add values | `=SUM(B2:B100)` | Prefer table references for expanding datasets. |
| Average | `=AVERAGE(B2:B100)` | Ignores text and blank cells. |
| Percentage of total | `=IFERROR(B2/SUM($B$2:$B$100),0)` | Format as percentage. |
| Absolute difference | `=ABS(B2-C2)` | Useful for reconciliation tolerances. |
| Percentage change | `=IFERROR((C2-B2)/ABS(B2),0)` | Define treatment of zero/negative bases before using. |
| Markup price | `=Cost*(1+MarkupRate)` | Markup is based on cost. |
| Margin price | `=Cost/(1-MarginRate)` | Margin is based on selling price; do not confuse with markup. |

## 2. Conditional aggregation

Assume an Excel Table named `Transactions` with columns `Date`, `Direction`, `Category`, `Amount`, and `Status`.

**Sum withdrawals in a date range**
```excel
=SUMIFS(Transactions[Amount],
        Transactions[Direction],"Withdrawal",
        Transactions[Date],">="&$H$2,
        Transactions[Date],"<"&$H$3+1)
```

**Sum a specific category**
```excel
=SUMIFS(Transactions[Amount],
        Transactions[Category],$K$2,
        Transactions[Direction],"Withdrawal")
```

**Count transactions by category and status**
```excel
=COUNTIFS(Transactions[Category],$K$2,
          Transactions[Status],"Approved")
```

**Sum multiple categories or criteria**
```excel
=SUMPRODUCT((Transactions[Direction]="Withdrawal")*
            (Transactions[Amount])*
            (Transactions[Date]>=$H$2)*
            (Transactions[Date]<$H$3+1))
```

Use `SUMIFS`/ `COUNTIFS` for straightforward criteria; use `SUMPRODUCT` when array-based conditions or weighted calculations are required. Check performance on large workbooks.

## 3. Lookups and two-way retrieval

**Modern exact lookup**
```excel
=XLOOKUP(A2,Categories[Code],Categories[Name],"Not found",0)
```

**INDEX + MATCH**
```excel
=INDEX(Products[Unit Price],MATCH(A2,Products[SKU],0))
```

**Two-dimensional lookup**
```excel
=INDEX(ReportData,
       MATCH($A2,ReportRows,0),
       MATCH(B$1,ReportColumns,0))
```

**Return a value using two conditions**
```excel
=XLOOKUP(1,(Ledger[Account]=A2)*(Ledger[Period]=B2),
           Ledger[Closing Balance],"Not found")
```

XLOOKUP is not available in older perpetual Excel versions before Microsoft 365 / Excel 2021. INDEX/MATCH is a broadly compatible alternative.

## 4. Text extraction and cleaning

**Extract a substring using positions**
```excel
=MID(A2,StartPosition,CharacterCount)
```

**Find the position of a delimiter**
```excel
=FIND("/",A2)
```

**Extract text before/after a delimiter (Microsoft 365)**
```excel
=TEXTBEFORE(A2,"/")
=TEXTAFTER(A2,"/")
```

**Remove ordinary extra spaces**
```excel
=TRIM(A2)
```

**Remove non-printing characters**
```excel
=CLEAN(A2)
```

**Important source-data rule:** cleaning formulas should create a separate comparison or search field. Never overwrite original bank narration, legal descriptions or source evidence merely to make matching easier. TRIM does not remove every Unicode whitespace character.

## 5. Logical tests and error handling

```excel
=IF(AND(B2>0,C2=0),"Withdrawal",
   IF(AND(C2>0,B2=0),"Deposit","Review"))
```

```excel
=IF(OR(A2="",B2=""),"Incomplete","Ready")
```

```excel
=IFERROR(XLOOKUP(A2,Map[Key],Map[Value]),"Unmapped")
```

```excel
=NOT(ISBLANK(A2))
```

For transaction direction, a positive withdrawal and zero deposit means Withdrawal; positive deposit and zero withdrawal means Deposit; both positive, both zero, negative amounts or invalid source data should be reviewed. The formula is a control, not a substitute for validating the statement.

## 6. Date and time formulas

```excel
=DATE(YEAR(A2),MONTH(A2),1)        // first day of month
=EOMONTH(A2,0)                     // month end
=YEAR(A2)                          // calendar year
=MONTH(A2)                         // month number
=DAY(A2)                           // day number
=DATEDIF(A2,B2,"d")                // elapsed days
=WORKDAY(A2,5,Holidays[Date])      // fifth working day after date
=NETWORKDAYS(A2,B2,Holidays[Date]) // working days in interval
```

Use real Excel dates, not date-looking text. Be explicit about inclusive/exclusive period boundaries and the financial-year calendar.

## 7. Financial functions

**Annuity loan payment**
```excel
=PMT(AnnualRate/12,TermYears*12,-Principal)
```

**Interest component for a period**
```excel
=IPMT(AnnualRate/12,PeriodNumber,TermYears*12,-Principal)
```

**Principal component for a period**
```excel
=PPMT(AnnualRate/12,PeriodNumber,TermYears*12,-Principal)
```

**Future value**
```excel
=FV(PeriodicRate,NumberOfPeriods,-PeriodicPayment,-PresentValue)
```

For loans with fees, irregular dates or changing rates, PMT alone does not represent the effective cost. Model fees and actual cash-flow dates separately.

## 8. Forecasting and statistics

**Linear forecast (Excel 2016+; FORECAST.LINEAR)**
```excel
=FORECAST.LINEAR(NewX,KnownY,KnownX)
```

**Slope and intercept**
```excel
=SLOPE(KnownY,KnownX)
=INTERCEPT(KnownY,KnownX)
```

**Moving average**
```excel
=AVERAGE(B2:B7)
```

**Median and mode**
```excel
=MEDIAN(B2:B100)
=MODE.SNGL(B2:B100)
```

**Correlation**
```excel
=CORREL(ActualRange,DriverRange)
```

Forecasts should show actual history, forecast horizon, model assumptions and error metrics. Do not extrapolate a straight line without checking seasonality, structural breaks and outliers.

## 9. Dynamic arrays and selection

```excel
=FILTER(Transactions,Transactions[Status]="Review","No exceptions")
=SORT(UNIQUE(Transactions[Category]))
=TAKE(SORTBY(Transactions,Transactions[Amount],-1),10)
=CHOOSE(A2,"Low","Medium","High")
```

Dynamic array formulas are available in Microsoft 365 and modern Excel builds. For older versions, use helper columns, INDEX/AGGREGATE or PivotTables.

## 10. Dynamic ranges and totals

Prefer Excel Tables over volatile OFFSET-based ranges.

**Table total (automatically expands)**
```excel
=SUM(Sales[Net Amount])
```

**Visible rows only**
```excel
=SUBTOTAL(109,Sales[Net Amount])
```

**Last non-empty value (modern Excel)**
```excel
=XLOOKUP(2,1/(A:A<>""),A:A,"",0,-1)
```

Avoid whole-column array calculations in very large workbooks when a bounded table column will do.

## 11. Rounding and data integrity

- Store financial calculations with suitable precision and round at the required accounting boundary.
- Use integer minor units (for example, paise) or Decimal in Python for authoritative money calculations.
- Do not assume displayed decimals equal stored precision.
- Use explicit tolerances for reconciliation; never hide material differences with ROUND or IFERROR.
- Preserve raw source columns and place cleaned/derived fields beside them.

## 12. ExcelTable topic map

Topics identified in the source collection include moving averages, INDEX, MID/FIND, INTERCEPT, FORECAST, INDIRECT, date functions, PMT, POWER/SQRT, CHOOSE, COLUMN, array formulas, VLOOKUP, TRIM, dynamic summation, series calculations, rounding errors, NOT/TRUE/FALSE and SUMIF. The source catalogue records links and observed coverage.

Source: https://exceltable.com/formula-example/
