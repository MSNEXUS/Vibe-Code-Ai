# Excel AI — Extended Formula Reference

This is an original formula library built around the subject areas in the ExcelTable Formula Examples collection and related Excel function pages. It supplies fresh examples; it does not reproduce article bodies or downloadable templates.

Assume Microsoft 365 / Excel 2024 unless stated. Use Excel Tables and structured references for expanding data.

## 1. Lookup and matching

### Exact VLOOKUP
```excel
=VLOOKUP([@SKU],Products[[SKU]:[Unit Price]],2,FALSE)
```
Use FALSE for IDs and exact keys. Approximate mode requires a sorted lookup column and is suitable for bands or effective-dated rates.

### HLOOKUP
```excel
=HLOOKUP(B$1,RateMatrix, MATCH($A2,RateMatrixRows,0), FALSE)
```

### INDEX + MATCH
```excel
=INDEX(Products[Unit Price],MATCH([@SKU],Products[SKU],0))
```

### Multiple-criteria lookup
```excel
=XLOOKUP(1,(Rates[Product]=A2)*(Rates[Effective From]<=B2)*
           (Rates[Effective To]>=B2),Rates[Rate],"No match")
```

### Approximate nearest lower band
```excel
=XLOOKUP(A2,Bands[Lower Bound],Bands[Label],"No band",-1)
```
The lower-bound column should be sorted ascending. Validate the selected band boundaries.

### Exact, case-sensitive match
```excel
=EXACT(A2,B2)
```

### Last non-empty cell in a column
```excel
=XLOOKUP(2,1/(A:A<>""),A:A,"",0,-1)
```

### Return all matching records
```excel
=FILTER(Transactions,Transactions[Customer]=H2,"No transactions")
```

## 2. Text parsing, conversion and cleanup

### Extract between delimiters
```excel
=MID(A2,FIND("(",A2)+1,FIND(")",A2)-FIND("(",A2)-1)
```

### Modern extraction before / after delimiter
```excel
=TEXTBEFORE(A2,"/")
=TEXTAFTER(A2,"/")
```

### Replace selected text
```excel
=SUBSTITUTE(A2,"old","new")
=REPLACE(A2,StartPosition,CharacterCount,"replacement")
```

### Convert extracted numeric text
```excel
=VALUE(SUBSTITUTE(A2,",",""))
```

### Join fields with separators
```excel
=TEXTJOIN(" / ",TRUE,A2:C2)
```

### Count characters and words
```excel
=LEN(A2)
=IF(TRIM(A2)="",0,LEN(TRIM(A2))-LEN(SUBSTITUTE(TRIM(A2)," ",""))+1)
```

### Data integrity
Keep the original source string in its own field. Use TRIM/CLEAN/SUBSTITUTE in a separate helper column for matching or presentation. Never overwrite source narration or legal text.

## 3. Rounding, percentages and numerical stability

### Round to nearest multiple
```excel
=MROUND(A2,1000)
```

### Round to significant figures
```excel
=IF(A2=0,0,ROUND(A2,n-1-INT(LOG10(ABS(A2)))))
```

### Percentage of total
```excel
=IFERROR(B2/SUM($B$2:$B$100),0)
```

### Variance percentage with negative baseline
```excel
=IF(Baseline=0,NA(),(Actual-Baseline)/ABS(Baseline))
```
This is one explicit convention: divide by the absolute baseline. For comparisons where both values can be negative or cross zero, define the business-specific convention before reporting a percentage.

### Symmetric percentage difference
```excel
=IF(AND(A2=0,B2=0),0,2*(A2-B2)/(ABS(A2)+ABS(B2)))
```

### Divide-by-zero protection
```excel
=IF(Denominator=0,NA(),Numerator/Denominator)
```
Prefer a visible NA/exception to quietly returning zero when zero would misrepresent the measure.

## 4. Conditional counting, averages and aggregation

### Multiple criteria sum
```excel
=SUMIFS(Sales[Net Sales],Sales[Region],$H$2,
        Sales[Date],">="&$H$3,Sales[Date],"<"&$H$4+1)
```

### Multiple criteria count
```excel
=COUNTIFS(Transactions[Category],A2,Transactions[Status],"Approved")
```

### Conditional average
```excel
=AVERAGEIFS(Sales[Margin],Sales[Region],$H$2,Sales[Product],$H$3)
```

### Equivalent average using sum / count
```excel
=IFERROR(SUMIFS(Sales[Amount],Sales[Region],H2)/
         COUNTIFS(Sales[Region],H2),NA())
```

### Visible rows only
```excel
=SUBTOTAL(109,Sales[Net Sales])
```

### Weighted average
```excel
=SUMPRODUCT(Values,Weights)/SUM(Weights)
```
Weights should be non-negative unless the model has a clear reason otherwise; handle a zero total weight.

## 5. Dynamic arrays, ranking and frequency

### Unique sorted list
```excel
=SORT(UNIQUE(Transactions[Category]))
```

### Top ten records
```excel
=TAKE(SORTBY(Sales,Sales[Net Sales],-1),10)
```

### Rank
```excel
=RANK.EQ(B2,$B$2:$B$100,0)
```

### Nth largest / smallest
```excel
=LARGE(B2:B100,3)
=SMALL(B2:B100,3)
```

### Frequency distribution
```excel
=FREQUENCY(DataRange,BinRange)
```
In modern Excel, FREQUENCY spills an array. In legacy versions it may require selecting the output range and entering as an array formula.

### Quartiles and interquartile range
```excel
=QUARTILE.INC(DataRange,1)
=QUARTILE.INC(DataRange,3)
=QUARTILE.INC(DataRange,3)-QUARTILE.INC(DataRange,1)
```

### Outlier fence (1.5 × IQR convention)
```excel
=Q1-1.5*IQR
=Q3+1.5*IQR
```
This is a screening convention, not proof that a record is erroneous.

## 6. Statistics, correlation and regression

### Mean, median and mode
```excel
=AVERAGE(DataRange)
=MEDIAN(DataRange)
=MODE.SNGL(DataRange)
```

### Population / sample coefficient of variation
```excel
=STDEV.P(DataRange)/AVERAGE(DataRange)
=STDEV.S(DataRange)/AVERAGE(DataRange)
```
Choose population or sample standard deviation based on how the data was generated. Protect against a zero or near-zero mean.

### Pearson correlation
```excel
=CORREL(XRange,YRange)
=PEARSON(XRange,YRange)
```

### Regression coefficients
```excel
=SLOPE(KnownY,KnownX)
=INTERCEPT(KnownY,KnownX)
=RSQ(KnownY,KnownX)
```

### Multiple linear regression
```excel
=LINEST(KnownY,KnownX,TRUE,TRUE)
```
In modern Excel, LINEST can return a spilled array with coefficients and statistics. Understand the output layout and check assumptions before interpreting.

### Forecast one future point
```excel
=FORECAST.LINEAR(NewX,KnownY,KnownX)
```

### Moving averages
```excel
=AVERAGE(B2:B7)
```
A window size should be explicit. For time-series data, define whether the moving average is trailing, centred or seasonal.

## 7. Date and working-time functions

```excel
=EOMONTH(A2,0)
=YEARFRAC(StartDate,EndDate,1)
=NETWORKDAYS(StartDate,EndDate,Holidays[Date])
=WORKDAY(StartDate,WorkingDays,Holidays[Date])
=DATE(YEAR(A2),ROUNDUP(MONTH(A2)/3,0)*3,1)
=YEAR(A2)&"-Q"&ROUNDUP(MONTH(A2)/3,0)
```

Fiscal-year month index when the financial year starts in April:
```excel
=MOD(MONTH(A2)-4,12)+1
```

Fiscal-year label:
```excel
=IF(MONTH(A2)>=4,YEAR(A2)&"-"&RIGHT(YEAR(A2)+1,2),
                 YEAR(A2)-1&"-"&RIGHT(YEAR(A2),2))
```
Use actual date values and define inclusive/exclusive date boundaries.

## 8. Financial functions and models

### Periodic payment
```excel
=PMT(AnnualRate/12,Years*12,-Principal)
```

### Present value / future value
```excel
=PV(PeriodicRate,Periods,-Payment)
=FV(PeriodicRate,Periods,-Payment,-PresentValue)
```

### Principal and interest for a period
```excel
=PPMT(PeriodicRate,Period,TotalPeriods,-Principal)
=IPMT(PeriodicRate,Period,TotalPeriods,-Principal)
```

### NPV and IRR
```excel
=NPV(DiscountRate,Period1ToN_CashFlows)+InitialCashFlow
=IRR(CashFlowRange)
```
Excel NPV assumes the first supplied cash flow is one period from now; add the time-zero cash flow separately. For irregular dates, consider XNPV/XIRR.

### Depreciation
```excel
=SLN(Cost,Salvage,Life)
=DB(Cost,Salvage,Life,Period)
=DDB(Cost,Salvage,Life,Period)
```

### Gross profit, margin and markup
```excel
=Revenue-COGS
=(Revenue-COGS)/Revenue
=(SellingPrice-Cost)/Cost
```

### Break-even units and margin of safety
```excel
=FixedCosts/(SellingPricePerUnit-VariableCostPerUnit)
=(ActualSales-BreakEvenSales)/ActualSales
```
Ensure contribution per unit is positive and capacity assumptions are realistic.

## 9. Dynamic tables and reporting practice

- Convert source ranges to Excel Tables (Ctrl+T) before building reports.
- Use structured references such as Sales[Net Sales].
- Use PivotTables and slicers for interactive summaries.
- Use GETPIVOTDATA when formulas need to retrieve a specific PivotTable intersection.
- Use conditional formatting to highlight overdue items, negative margins, exceptions and threshold breaches.
- Use data validation for controlled lists, and validate the list source itself.
- Use named ranges for inputs and scenario parameters.
- Avoid volatile OFFSET/INDIRECT where a table, INDEX or Power Query solution is simpler.

## 10. Source links

- Formula Examples collection: https://exceltable.com/formula-example/
- Public source sitemap: https://exceltable.com/en/sitemap/
- Selected article-level notes: SOURCE-ARTICLE-NOTES.md

The formula definitions above are original study notes and implementation examples. See COLLECTION-INDEX.md for a source topic inventory and SOURCES-AND-COVERAGE.md for source-access limitations.
