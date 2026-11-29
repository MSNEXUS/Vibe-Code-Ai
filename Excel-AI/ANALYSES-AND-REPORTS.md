# Excel AI — Analyses & Reports Playbook

Original analytical recipes inspired by the subject areas listed in ExcelTable.com's Analyses & Reports collection. These are independent explanations and formulas, not copied article text or workbook templates.

## 1. Financial statement analysis

Start with a consistent chart of accounts and time basis. Compare income statement, balance sheet and cash-flow measures across periods. Separate:
- Profitability: margin, return on assets, return on equity.
- Liquidity: current and quick ratios, absolute liquidity.
- Solvency: debt-to-equity, equity ratio, interest coverage.
- Efficiency: receivable/payable turnover, asset turnover, inventory turnover.

**Current ratio**
```excel
=CurrentAssets/CurrentLiabilities
```

**Quick ratio**
```excel
=(Cash+ShortTermInvestments+NetReceivables)/CurrentLiabilities
```

**Absolute liquidity**
```excel
=(Cash+CashEquivalents)/CurrentLiabilities
```

**Debt-to-equity**
```excel
=TotalDebt/TotalEquity
```

**Equity ratio / financial independence**
```excel
=TotalEquity/TotalAssets
```

Ratios have no universal interpretation independent of industry, accounting policy and business model. State the numerator and denominator precisely.

## 2. Profitability and returns

**Gross margin**
```excel
=(Revenue-COGS)/Revenue
```

**Operating margin**
```excel
=OperatingProfit/Revenue
```

**Return on sales**
```excel
=OperatingProfit/Revenue
```

**Return on assets**
```excel
=NetProfit/AVERAGE(BeginningTotalAssets,EndingTotalAssets)
```

**Return on equity**
```excel
=NetProfit/AVERAGE(BeginningEquity,EndingEquity)
```

Clarify whether profit is EBIT, operating profit or profit after tax. Use average balance-sheet balances when comparing a period flow with a stock measure, where appropriate.

## 3. Working-capital analysis

**Receivables turnover**
```excel
=CreditSales/AVERAGE(BeginningTradeReceivables,EndingTradeReceivables)
```

**Days sales outstanding**
```excel
=DaysInPeriod/ReceivablesTurnover
```

**Payables turnover**
```excel
=CreditPurchases/AVERAGE(BeginningTradePayables,EndingTradePayables)
```

**Days payable outstanding**
```excel
=DaysInPeriod/PayablesTurnover
```

**Receivables-to-payables ratio**
```excel
=TradeReceivables/TradePayables
```

**Ageing buckets**
```excel
=IFS([@[Days Overdue]]<=0,"Not overdue",
     [@[Days Overdue]]<=30,"1-30",
     [@[Days Overdue]]<=60,"31-60",
     [@[Days Overdue]]<=90,"61-90",
     TRUE,"90+")
```

Use credit sales and credit purchases where available. If only total sales/purchases are available, disclose the approximation.

## 4. KPI reporting

A KPI definition should include:
- Name and purpose.
- Formula and units.
- Owner.
- Target and tolerance.
- Reporting frequency.
- Data source and refresh date.
- Direction of improvement.
- Exception/action owner.

**Target achievement**
```excel
=IFERROR(Actual/Target,0)
```

**Variance**
```excel
=Actual-Target
```

**Variance percentage**
```excel
=IFERROR((Actual-Target)/ABS(Target),0)
```

For cost KPIs, lower may be better; for revenue KPIs, higher may be better. The dashboard must encode the correct direction instead of colouring every positive variance green.

## 5. ABC and XYZ analysis

ABC analysis ranks items by annual value contribution.

1. Calculate annual usage value = annual quantity × unit cost.
2. Sort descending.
3. Calculate cumulative value share.
4. Assign policy-defined classes, commonly A (highest cumulative contribution), B (middle), C (remaining).

Example cumulative share:
```excel
=SUM($C$2:C2)/SUM($C$2:$C$100)
```

XYZ analysis classifies demand variability. A common coefficient of variation is:
```excel
=STDEV.S(MonthlyDemand)/AVERAGE(MonthlyDemand)
```

Thresholds must be set by the organisation and should account for zero/near-zero average demand. XYZ labels are not universal; document the chosen thresholds.

## 6. Variance and factor analysis

**Budget variance**
```excel
=Actual-Budget
```

**Favourable/unfavourable cost variance**
```excel
=BudgetCost-ActualCost
```

**Price variance (quantity held constant)**
```excel
=(ActualPrice-StandardPrice)*ActualQuantity
```

**Quantity variance (standard price)**
```excel
=(ActualQuantity-StandardQuantity)*StandardPrice
```

For revenue, cost and volume, define favourable direction explicitly. Factor analysis should show the bridge from prior-period result to current-period result rather than only a percentage.

## 7. Sensitivity and scenario analysis

Build a base case, downside and upside. Identify key inputs, ranges and outputs. Use Excel Data Tables, Scenario Manager or Goal Seek for structured what-if analysis.

Typical sensitivities:
- Selling price.
- Sales volume.
- Direct material cost.
- Labour cost.
- Interest rate.
- Discount rate.
- Collection period.
- Project completion delay.

Use one-variable or two-variable sensitivity tables for controlled changes. Do not use them as probability estimates unless the input distributions and dependency assumptions are modelled.

## 8. Investment and project analysis

**Net present value**
```excel
=NPV(DiscountRate,FutureCashFlows)+InitialCashFlow
```

In Excel, NPV discounts the first cash flow as occurring one period from now. Add the time-zero investment separately. For irregular cash-flow dates, consider XNPV/XIRR.

**Internal rate of return**
```excel
=IRR(CashFlowRange)
```

**Break-even units**
```excel
=FixedCosts/(SellingPricePerUnit-VariableCostPerUnit)
```

**Margin of safety**
```excel
=(ActualSales-BreakEvenSales)/ActualSales
```

Check for multiple IRRs, non-conventional cash flows, capacity constraints and tax assumptions.

## 9. Forecasting and time-series reports

- Plot historical data before modelling.
- Separate trend and seasonality where possible.
- Compare naïve, moving-average and linear trend baselines.
- Measure forecast error (MAE, RMSE, MAPE where valid).
- Keep forecast assumptions visible.
- Back-test before operational use.

**Mean absolute error**
```excel
=AVERAGE(ABS(ActualRange-ForecastRange))
```

For older Excel versions, calculate row-level absolute errors in a helper column and average them.

## 10. Cluster analysis and segmentation

Use clustering to group similar records based on selected variables (for example, customer value, frequency and recency). Standardise features before distance-based clustering; otherwise variables with larger units dominate. Review cluster stability and explainability before acting on segments.

Excel may support manual segmentation, add-ins or external tools. Python libraries can run more scalable clustering, then write segment labels and metrics back into Excel.

## 11. Dashboard/report layout specification

Recommended report pages:
1. Executive overview: core KPIs, period comparison, key exceptions.
2. Profitability: revenue, gross profit, operating profit and margins.
3. Liquidity/solvency: ratios and trends.
4. Working capital: receivables, payables, inventory and ageing.
5. Variance: budget vs actual and drivers.
6. Forecast/scenarios: assumptions, forecast and sensitivity.
7. Detail: drill-down table with filters.

Every dashboard should display currency, period, source, last refresh, filters and relevant caveats.

## 12. Source topic map

The source collection includes topics such as financial analysis, liquidity, payables turnover, receivables/payables relationships, profitability ratios, financial independence, capital turnover, bankruptcy prediction, credit cost, financial modelling, time-series forecasting, sensitivity analysis, PEST, BCG matrix, factor/variance analysis, KPI and ABC/XYZ analysis. See [SOURCE-CATALOG.md](SOURCE-CATALOG.md) and the original site links.

Source: https://exceltable.com/en/analyses-reports/
