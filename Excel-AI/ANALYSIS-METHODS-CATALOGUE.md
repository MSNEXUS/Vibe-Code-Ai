# Excel AI — Analysis Methods Catalogue

This is an original methods catalogue for topics listed in ExcelTable.com's Analyses & Reports collection. It converts topic headings into reusable calculations and implementation checklists; it is not copied source article text.

## 1. Financial statement analysis

Create a consistent period model with income statement, balance sheet and cash-flow information. Ratios should specify the reporting date/period, units and definitions.

| Measure | Common calculation |
|---|---|
| Current ratio | Current assets / current liabilities |
| Quick ratio | (Cash + liquid investments + net receivables) / current liabilities |
| Absolute liquidity | Cash and cash equivalents (plus included liquid investments) / current liabilities |
| Equity ratio | Total equity / total assets |
| Debt-to-equity | Interest-bearing debt / total equity |
| Interest coverage | EBIT / finance costs |
| Gross margin | Gross profit / revenue |
| Operating margin | Operating profit / revenue |
| ROA | Profit measure / average total assets |
| ROE | Profit after tax / average equity |
| Asset turnover | Revenue / average assets |

Do not compare ratio values without checking accounting policies, business model, seasonality and balance-sheet dates.

## 2. Liquidity and working capital

### Receivables days
```excel
=AverageTradeReceivables/CreditSales*DaysInPeriod
```

### Payables days
```excel
=AverageTradePayables/CreditPurchases*DaysInPeriod
```

### Inventory days
```excel
=AverageInventory/COGS*DaysInPeriod
```

### Cash conversion cycle
```excel
=InventoryDays+ReceivablesDays-PayablesDays
```

### Ageing analysis
Create days-past-due using the contractual due date, then classify current, 1–30, 31–60, 61–90 and 90+ days. A customer statement date is not a substitute for the contractual due date.

## 3. Credit and loan cost analysis

Separate:
- Amount advanced.
- Contractual principal and interest.
- Fees/commissions/insurance included under the relevant APR rule.
- Payment dates and cash-flow signs.
- Excluded penalties or optional services, as applicable to governing rules.

For a regular fixed-rate loan, PMT / IPMT / PPMT can create a payment schedule. Effective credit cost with fees and irregular dates requires a dated cash-flow model and the legally applicable APR convention. PMT alone is not a true cost-of-credit calculation.

## 4. ABC and XYZ analysis

ABC:
1. Pick a homogeneous population and a clearly defined measure (annual revenue, gross profit, debt exposure or order quantity).
2. Sort descending by the measure.
3. Calculate each item's share of total.
4. Calculate cumulative share.
5. Apply policy-defined A/B/C cutoffs.

XYZ:
1. Build a consistent time series for each item.
2. Calculate a coefficient of variation.
3. Set organisation-specific thresholds for X/Y/Z stability groups.
4. Investigate trend, seasonality, intermittent demand and outliers before action.

Example:
```excel
=AnnualValue/SUM(AnnualValueColumn)
=STDEV.P(MonthlyDemand)/AVERAGE(MonthlyDemand)
```

The source example illustrates ABC cut-offs around 80% and 95%, and XYZ bands of 0–10%, 10–25% and over 25%. These are examples, not universally mandatory thresholds.

## 5. KPI matrix and scorecards

Each KPI needs a definition, owner, data source, target, baseline, actual, unit, weight, frequency and direction of improvement.

Example scaled index:
```excel
=IFERROR((Actual-Base)/(Norm-Base)*100,NA())
```

Weighted score:
```excel
=SUMPRODUCT(Weights,KPI_Indices)
```

Controls:
- Weights should sum to 100%.
- Define treatment of values below base and above target.
- Cap/floor only when policy explicitly requires it.
- Exclude or separately flag missing KPIs; do not silently score blanks as zero.
- Do not tie a score to payroll until the compensation policy is formally approved.

## 6. Budget and variance analysis

### Absolute variance
```excel
=Actual-Budget
```

### Cost-favourable variance (budget less actual)
```excel
=BudgetCost-ActualCost
```

### Growth and decline bridge
```excel
=MAX(CurrentPeriod-PriorPeriod,0)
=MAX(PriorPeriod-CurrentPeriod,0)
```

Variance reporting should identify price, volume, mix, timing and other drivers rather than presenting only a net difference. State whether positive is favourable for each metric.

## 7. Regression, correlation and forecasting

Possible Excel functions:
- CORREL / PEARSON for pairwise correlation.
- SLOPE, INTERCEPT, RSQ and LINEST for linear regression.
- FORECAST.LINEAR for a single linear-trend forecast.
- AVERAGE / AVERAGEIFS and moving averages for descriptive baselines.

Checklist:
- Plot the data and check outliers.
- Verify x/y alignment and missing values.
- Check trend and seasonality.
- Do not interpret correlation as causation.
- Back-test forecasts and report MAE/RMSE; use MAPE only where actual values are not zero or near zero.

## 8. Sensitivity, Goal Seek and investment project analysis

Typical project model drivers:
- Initial investment and phasing.
- Sales volume and pricing.
- Variable and fixed costs.
- Working capital.
- Tax and residual value.
- Discount rate and financing assumptions.

Core outputs:
```excel
=NPV(DiscountRate,FutureCashFlows)+InitialCashFlow
=IRR(AllCashFlows)
=XNPV(DiscountRate,CashFlows,Dates)
=XIRR(CashFlows,Dates)
```

Use Goal Seek to find one input required to achieve a target result. Use one- or two-variable Data Tables for defined sensitivity cases. Document whether scenarios are deterministic, weighted or probability-based.

## 9. Time-series analysis

- Use a consistent calendar grain (day/week/month/quarter).
- Separate actual, budget, forecast and one-off adjustments.
- Test trend, seasonality and structural breaks.
- Establish a naïve baseline and moving-average benchmark.
- Compare forecast errors over a holdout period.
- Present prediction assumptions and confidence limitations.

## 10. Strategy frameworks

These methods are mostly structured assessments, not single formulas:

- SWOT: internal strengths/weaknesses and external opportunities/threats.
- PEST: political, economic, social and technological factors (extend where the framework is customised).
- BCG matrix: relative market share and market growth; thresholds must be set for the chosen market and peer group.
- Cluster analysis: group observations based on selected features; standardise variables and inspect whether clusters are stable and interpretable.

Treat these as decision-support frameworks. Avoid turning subjective scores into apparently precise metrics without defined scoring rules.

## 11. Transport and operations optimisation

A classical transportation model allocates quantities from origins to destinations to minimise total cost subject to supply, demand and non-negativity constraints.

Objective:
```text
Minimise SUMPRODUCT(ShipmentMatrix, UnitCostMatrix)
```

Constraints:
- Shipments from each origin do not exceed available supply.
- Receipts at each destination meet demand (or an explicitly modelled shortfall).
- Shipment quantities cannot be negative.
- Add route capacity or prohibited-route constraints where necessary.

Excel Solver can solve small linear models. Validate units, balanced supply/demand, capacity and integer restrictions.

## 12. Payroll, timekeeping and employment measures

Payroll and statutory calculations depend on jurisdiction, employment contract and effective dates. Keep inputs, day-count basis, exclusions and policy assumptions visible.

A general labour force participation rate is:
```excel
=LabourForce/WorkingAgePopulation
```
Report as a percentage and state the official population/age definition used. For salary, leave, sick pay, pension or severance calculations, use the applicable legal method and do not transplant a formula from another jurisdiction.

## 13. Report design checklist

Every report should show:
- Purpose and intended audience.
- Period and currency.
- Data source and last refresh.
- Definitions and calculation logic.
- Filters and selection state.
- Actual, plan, variance and trend where relevant.
- Exceptions and action owner.
- Caveats and assumptions.

## Sources

- ExcelTable Analyses & Reports: https://exceltable.com/en/analyses-reports/
- ExcelTable sitemap: https://exceltable.com/en/sitemap/
- Selected source article notes: SOURCE-ARTICLE-NOTES.md
- Source topic index: COLLECTION-INDEX.md
