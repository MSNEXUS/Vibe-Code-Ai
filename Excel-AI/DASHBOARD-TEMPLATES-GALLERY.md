# Excel AI — Dashboard and Workbook Template Gallery

This gallery covers the public ExcelTable.com Templates collection (7 pages) and turns its visible examples into an independently written design catalogue and reusable workbook specifications.

Source collection: https://exceltable.com/en/templates/

**Reuse policy:** Article/template titles and source links are used to identify examples. Descriptions, design notes and workbook specifications here are original summaries. This repository does not mirror third-party workbook files, article text or images.

## 1. Template categories represented in the collection

### Personal finance and capital planning
Examples listed by the source include personal finance management, capital accumulation, weekly expense tracking, finance app dashboards and investment/capital development dashboards.

A reusable personal-finance workbook specification:
- Transactions table: date, account, payee, description, category, amount, currency, direction, payment method, cleared status.
- Budget table: period, category, planned amount, actual amount, variance, owner.
- Savings/debt table: opening balance, additions, repayments, interest, closing balance.
- Dashboard: income, spending, savings rate, debt balance, budget variance, expense mix, cash runway.
- Interactions: period selector, account/category slicers, drill-through to transactions.
- Controls: opening/closing cash reconciliation and transfer exclusion from income/expense metrics.

Source examples:
- https://exceltable.com/en/templates/
- https://exceltable.com/en/templates/excel-dashboard-for-effective-personal-finance-management
- https://exceltable.com/en/templates/page-3

### Sales, POS and CRM
Examples include sales-team performance, POS reports, CRM, advertising, sales funnel conversion, product quantity, sales project management and comparative sales dashboards.

Reusable workbook specification:
- FactSales: date, order ID, customer ID, salesperson, product, region, quantity, gross sales, discount, net sales, cost, gross profit.
- Dimensions: date/calendar, product, customer, region, salesperson, channel.
- KPIs: revenue, gross profit, margin, average order value, units, conversion, repeat purchase.
- Dashboards: sales overview, salesperson ranking, product/category mix, pipeline/funnel, period comparison.
- Interactions: date/region/product/channel slicers and detail drill-down.
- Validation: unique order line key, refunds/returns treatment, tax/discount definitions, currency consistency.

### Marketing and advertising
Examples include brand marketing strategy, advertising reports, Instagram metrics, ad-sales analysis and marketing KPI dashboards.

Reusable workbook specification:
- Campaign table: platform, campaign, objective, audience, start/end dates, spend, impressions, reach, clicks, leads, conversions, revenue.
- KPIs: CTR, CPC, CPM, CPL, conversion rate, ROAS and frequency.
- Report pages: campaign overview, funnel, channel comparison, creative performance, time trend.
- Controls: attribution window and model, currency, campaign status, duplicate event logic.
- Avoid combining platform-reported metrics with independently measured outcomes without labelling the source.

### Human resources and payroll
Examples include payroll dashboards, employee performance, payroll summaries and HR dashboards.

Reusable workbook specification:
- Employee dimension: anonymised employee ID, department, role, employment status, start/end dates.
- Payroll facts: period, gross pay, additions, deductions, employer cost, net pay, payment status.
- KPI: headcount, payroll cost, overtime, absence, turnover, time-to-fill and performance score.
- Dashboard: payroll trend, department cost, headcount movement, absence and workforce mix.
- Privacy: restrict names, salaries and health/absence details; do not commit real employee data to a public repository.
- Payroll/legal calculations must be jurisdiction- and policy-specific.

### Project management and Agile
Examples include project dashboards, sprint cycle, epic burndown, roadmap, task progress and tablet-friendly project views.

Reusable workbook specification:
- Projects: project ID, sponsor, owner, planned start/end, budget, status, priority.
- Tasks: task ID, project ID, sprint, owner, status, baseline start/finish, actual start/finish, effort, dependency.
- Metrics: completion %, open/closed tasks, cycle time, lead time, burnup/burndown, schedule variance, cost variance.
- Views: roadmap/Gantt, sprint board, burndown, milestone status, risk/issue register.
- Keep the status definitions and completed-work rules consistent across periods.

### Inventory, SKU and logistics
Examples include SKU availability, inventory management, logistics benchmarking, transport expenses and route analysis.

Reusable workbook specification:
- Item: SKU, description, category, unit, reorder point, supplier, lead time.
- Movement: date, document ID, SKU, location, movement type, quantity, unit cost.
- Snapshot: opening stock, receipts, issues, adjustments, closing stock.
- KPIs: stock on hand, stockout rate, inventory days, turnover, fill rate, freight cost per unit, on-time delivery.
- ABC classification by selected economic value; XYZ by demand variability.
- Controls: negative stock, duplicate document line and unit-of-measure conversions.

### Investment and portfolio tracking
Examples include investment trackers, portfolio allocation, cryptocurrency portfolio dashboards and return analysis.

Reusable workbook specification:
- Holdings: asset ID, asset class, quantity, acquisition cost, currency, acquisition date.
- Valuation: valuation date, market price, FX rate, market value, unrealised gain/loss.
- Cash flows: deposits, withdrawals, income, fees, taxes.
- Metrics: asset allocation, return, time-weighted return or money-weighted return as defined, volatility and drawdown.
- Explicitly identify whether returns include deposits/withdrawals, fees, taxes and FX changes.
- Investment dashboards are analytical tools, not recommendations.

### Financial stability and cash flow
Examples include company financial stability, cash-flow analysis and credit-impact dashboards.

Reusable workbook specification:
- Statements: period, account, opening balance, debit, credit, closing balance.
- P&L: revenue, direct costs, gross profit, operating costs, operating profit, finance costs, tax, net profit.
- Balance sheet: assets, liabilities, equity.
- Cash flow: operating, investing and financing movements.
- KPIs: current ratio, quick ratio, cash ratio, debt-to-equity, interest cover, working capital and cash runway.
- Reconciliation: statement totals and closing balances should tie to the source.

## 2. Dashboard design patterns

| Pattern | Best use | Key design principle |
|---|---|---|
| KPI strip | Executive overview | 4–7 decision-relevant measures, units and comparison |
| Trend panel | Time-series performance | Consistent period grain and clear axis |
| Ranking | Compare products/people/regions | Sort by value; show exact labels |
| Mix/share | Composition | Use bars for many categories; doughnut only for few |
| Funnel | Stage conversion | Preserve stage order and count/percentage definitions |
| Variance bridge | Explain change | Label positive/negative contribution consistently |
| Roadmap/Gantt | Planned versus actual dates | Baseline and actual dates must remain distinct |
| Scorecard | KPI status | Target, actual, variance, owner and action |
| Drill-down table | Trace dashboard to records | Filtered source rows, not manually retyped totals |

## 3. Recommended dashboard build order

1. Define the report question and audience.
2. Define metrics, units, time grain and source fields.
3. Create a clean fact table and dimensions.
4. Validate unique keys and totals.
5. Build a PivotTable or analytical model.
6. Add slicers/timeline controls.
7. Create the chart layer.
8. Add status, variance and exception context.
9. Test filter combinations and refresh behaviour.
10. Add a detail/drill-through page and a refresh timestamp.

## 4. ExcelTable source index

### Page 1 — Business Excel Dashboard Templates for Project Management
https://exceltable.com/en/templates/
- Personal finance template for an Excel dashboard developer
- Personal finance capital accumulation dashboard
- Effective personal finance management dashboard
- Customer loyalty dashboard
- KPI dashboard for project viability
- KPI dashboard for startup management
- Energy dashboard for bakery project management
- Payroll dashboards and payroll fund management
- CRM dashboard
- Epic burndown and Agile sprint dashboards
- Small-business sales dashboard
- Weekly personal-finance expense dashboard

### Page 2 — Business Dashboard Templates with PivotTables
https://exceltable.com/en/templates/page-2
- Brand marketing strategy dashboard
- Sales-team performance dashboard
- POS salesperson report dashboard
- Advertising report dashboard
- CRM dashboard
- Credit impact on margin
- Small-business credit usage analysis
- Bank selection dashboard for small business
- Business project dashboard
- Sales project management dashboard
- Payroll dashboard for small business
- Employee performance dashboard
- Payroll summary report
- Developer roadmap
- Premium packaging small-business dashboard
- Project dashboard with infographics
- ABC product-sales dashboard
- Investment tracker

### Page 3 — Data Visualisation Templates
https://exceltable.com/en/templates/page-3
- Investment tracker
- ABC analysis with infographic charts
- Financial stability portfolio infographic
- SKU availability dashboard
- Big Mac / Borscht pricing infographic
- Company financial stability dashboard
- Cryptocurrency portfolio dashboard
- HR dashboard
- KPI plan dashboard
- Logistics benchmarking
- Inventory management dashboard
- Niche-versus-mass-market sales comparison
- BI dashboard tools
- Cash-flow analysis report
- Five business dashboard templates
- KPI dashboard
- CRM dashboard

### Page 5 — Interactive Dashboards for Small Business
https://exceltable.com/en/templates/page-5
- Dashboard/report designer
- Advertising dashboard
- Three-dimensional dashboard menu
- Instagram metrics dashboard
- Advertising and sales dashboard
- Energy reporting dashboard
- Sales-funnel conversion dashboard
- Product quantity-sold dashboard

### Pagination limitations
The user supplied links for pages 1–7. Pages 4, 6 and 7 did not return full page content to the web reader in this research pass. Search indexing and other collection references were used only where clearly attributed. See SOURCES-AND-COVERAGE.md for status. The above page inventories are the pages directly/partially visible in this pass, not a claim that all 7 pages were fully downloaded.
