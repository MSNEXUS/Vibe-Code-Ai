# Excel AI — Source Article Notes

This file captures compact, source-grounded observations from selected public ExcelTable articles. The explanations and implementation recommendations are written independently. Follow the source links for the full article, screenshots and any workbook download.

## Formula Examples collection

### Exponential Moving Average (EMA)
Source: https://exceltable.com/formula-example/exponential-moving-average-calculation-in-excel

The article distinguishes a simple moving average (equal weight across the selected observations) from an exponential moving average (greater weight on newer observations). It builds SMA using a configurable period and uses a recursive EMA calculation.

Source formula patterns:
- SMA window in the article: `=AVERAGE(OFFSET(B6,0,0,$I$4,1))`
- Recursive EMA: `=(I7*$J$4+J6*(1-$J$4))`
- Channel limits are derived by multiplying EMA by configurable lower/upper percentages.

Implementation notes:
- Keep the period and smoothing factor as visible inputs.
- Seed the first EMA value explicitly and document the seed choice.
- OFFSET is volatile; for production workbooks consider INDEX-based ranges or structured table formulas.
- A moving-average chart should use correctly aligned date/category axes. If overlaying multiple charts, ensure both plot areas and axes match.
- The source also illustrates MEDIAN and MODE as alternatives for reducing sensitivity to isolated extreme observations. This is an indicator example, not a validated trading strategy.

### INDEX for two-dimensional retrieval
Source: https://exceltable.com/formula-example/index-function-and-examples-of-its-use

The article demonstrates returning a value at the intersection of a row and a column inside a selected data range.

Source formula pattern:
```excel
=INDEX(B2:G10,B13,B12)
```

Key interpretation: row and column arguments are relative to the supplied array (B2:G10), not absolute worksheet row/column numbers. INDEX can be combined with MATCH to look up a row dynamically and avoids VLOOKUP's leftmost-column constraint.

### MID and FIND for text extraction
Source: https://exceltable.com/formula-example/how-to-extract-part-of-text

MID returns a specified number of characters from a text value, starting at a 1-based character position. The article pairs MID with FIND when the position or substring length varies. It notes that text extracted with MID can remain text even when it looks numeric, so VALUE may be required before arithmetic.

Independent pattern:
```excel
=MID(A2,FIND("(",A2)+1,
     FIND(" ",A2,FIND("(",A2))-FIND("(",A2)-1)
```

Data integrity note: source narration or bank descriptions should never be overwritten by an extraction formula. Store extracted identifiers in additional derived columns and retain the original string unchanged.

### FORECAST and linear trends
Source: https://exceltable.com/formula-example/forecast-function-for-predictions

The article presents FORECAST as a least-squares linear-trend prediction from paired known x/y observations. It explains that the function returns a predicted y value but does not itself expose the model's full statistical description.

Modern Excel pattern:
```excel
=FORECAST.LINEAR(NewX,KnownY,KnownX)
```

Implementation notes:
- Known x and y ranges must be aligned and of compatible dimensions.
- Use a chart trendline or regression functions when the model equation/statistics also need to be reviewed.
- A straight-line trend is appropriate only when the relationship and historical period support it; seasonality, structural changes and outliers need separate treatment.

### PMT, PPMT and IPMT
Source: https://exceltable.com/formula-example/pmt-function-for-calculating-annuity-loan-payments

The article explains PMT's periodic payment calculation for an annuity with fixed payment size and constant periodic interest. It defines rate, nper, pv, optional fv and optional type. It explicitly notes that PMT covers principal and interest, not extra fees, taxes or insurance.

Independent monthly payment pattern:
```excel
=PMT(AnnualRate/12,Years*12,-Principal)
```

Related schedule formulas:
```excel
=PPMT(AnnualRate/12,Period,Years*12,-Principal)
=IPMT(AnnualRate/12,Period,Years*12,-Principal)
```

The interest-rate period must match the payment period. To calculate the true cost of borrowing, add relevant fees and dated cash flows rather than treating PMT as an APR calculation.

### VLOOKUP for business decisions
Source: https://exceltable.com/formula-example/how-to-solve-business-tasks-using-vlookup-function

The article demonstrates VLOOKUP for effective-dated prices and for locating a debtor with the highest balance. It highlights that approximate-match mode requires the first lookup column to be sorted ascending; unsorted lists need exact matching or a different lookup method.

Safe exact-match pattern:
```excel
=VLOOKUP(A2,PriceTable,2,FALSE)
```

INDEX/MATCH alternative for a maximum-debt lookup:
```excel
=INDEX(Debtors[Name],MATCH(MAX(Debtors[Debt]),Debtors[Debt],0))
```

Use explicit exact match for IDs and transaction references. Approximate matching is for banded/effective-dated lookups with a validated sort order.

## Analyses & Reports collection

### ABC analysis and XYZ demand variability
Source: https://exceltable.com/en/analyses-reports/abc-xyz-analysis-in-excel

ABC ranks homogeneous items by a selected objective measure (for example revenue, profit or debt). The article's example sorts descending, calculates each item's share of total, then calculates cumulative share. It illustrates A/B/C boundaries around 80% and 95%, while explicitly noting that boundaries are not mandatory and should fit the use case.

Independent table patterns:
```excel
=[@AnnualValue]/SUM(Items[AnnualValue])
=SUM(INDEX(Items[Share],1):[@Share])
=IF([@[Cumulative Share]]<=80%,"A",
   IF([@[Cumulative Share]]<=95%,"B","C"))
```

XYZ adds demand predictability through the coefficient of variation:
```excel
=STDEV.P(MonthlyDemand)/AVERAGE(MonthlyDemand)
```

The source example uses STDEVP and illustrative thresholds X 0–10%, Y 10–25%, Z above 25%. Treat thresholds as configurable policy, not universal truth. Trend and seasonality can distort the coefficient of variation; examine the time series before making stock decisions. Avoid comparing unlike items in one ABC population.

### KPI scorecards and weighted performance
Source: https://exceltable.com/en/analyses-reports/calculation-kpi-in-excel

The source describes a KPI matrix containing weighted indicators, a base (minimum acceptable level), norm (plan) and target (aspiration), alongside actual performance. It gives a scaled KPI index:

```excel
=((Fact-Base)/(Norm-Base))*100%
```

It expects weights to represent priorities and sum to 1. A weighted overall score can be:
```excel
=SUMPRODUCT(KPIMatrix[Weight],KPIMatrix[KPI Index])
```

Its example also calculates a variable premium using a plan premium multiplied by the sum of weighted index components. For an actual company, define floors, caps, negative performance, overachievement and missing data before linking KPI to payroll. Never treat an illustrative scorecard as a universal compensation policy.

### Absolute liquidity
Source: https://exceltable.com/en/analyses-reports/how-to-calculate-absolute-liquidity-ratio

The article defines absolute liquidity as cash and cash equivalents (and, depending on the definition, short-term liquid investments) divided by current liabilities.

```excel
=(Cash+CashEquivalents+ShortTermInvestments)/CurrentLiabilities
```

The source discusses 0.2 as a commonly cited benchmark but also cautions that liability maturity structure and business context matter. Do not hard-code a universal pass/fail benchmark without industry, policy and period context.

### Total cost of credit / APR
Source: https://exceltable.com/en/analyses-reports/how-to-calculate-true-total-cost-of-credit

The article distinguishes the nominal interest rate from the overall credit cost by including qualifying additional borrower payments such as commissions and insurance that affect lending terms. It describes finding a base-period rate from the dated cash-flow equation and annualising it by base periods per year.

Implementation notes:
- Build a dated cash-flow schedule with the disbursement and borrower payments using consistent signs.
- Include fees that legally/contractually belong in the APR definition being applied.
- Exclude charges that the governing APR definition excludes.
- Use the applicable jurisdiction's prescribed method; an Excel PMT schedule alone does not capture all costs.
- Document day-count, timing and annualisation conventions.

### Factor and variance analysis
Source: https://exceltable.com/en/analyses-reports/factor-variance-analysis

The article covers variance analysis with one- and two-factor ANOVA using Excel's Data Analysis ToolPak, and a factor decomposition example that separates positive growth and decline contributions. It demonstrates formula-based growth/decrease components and charting the contributions.

Independent bridge pattern:
```excel
=MAX(CurrentPeriod-PriorPeriod,0)
=MAX(PriorPeriod-CurrentPeriod,0)
```

Use ANOVA only when the data design and assumptions support it. Interpret F-statistics and p-values against the chosen significance level; the presence of a numerical difference alone does not prove a factor effect.

## Related source collection

- Formula Examples (9-page listing): https://exceltable.com/formula-example/
- Analyses & Reports (7-page listing): https://exceltable.com/en/analyses-reports/
- Public sitemap: https://exceltable.com/en/sitemap/

This article note file covers selected high-value examples only. See COLLECTION-INDEX.md for the broader topic inventory. It does not claim every individual source article or downloadable workbook has been inspected.
