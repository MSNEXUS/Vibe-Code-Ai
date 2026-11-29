# Excel AI — Charts and Data Visualisation Playbook

Original chart-selection, design and implementation notes based on the public ExcelTable.com Data Charts collection (10 pages). Source chart/article titles are indexed with links where available; no source chart files or images are copied into this repository.

Source collection: https://exceltable.com/data-charts/

## 1. Start with the analytical question

| Question | Recommended chart | Avoid |
|---|---|---|
| How does a metric change over time? | Line chart | 3D line chart |
| Which categories are largest? | Sorted horizontal bar | Pie with many slices |
| What is the composition? | 100% stacked bar or small doughnut | Many tiny segments |
| How does a funnel convert? | Funnel or sorted stage bars | Reordering stages by value |
| How is plan versus actual progressing? | Bullet/progress bar or variance bridge | Gauge as the only metric |
| How do measures compare across dimensions? | Grouped bar or heatmap | Radar with too many axes |
| How do two variables relate? | Scatter/bubble | Dual-axis line without clear labels |
| What is the project timeline? | Gantt/roadmap | Treating tasks as uniformly spaced categories |
| How do many series compare over time? | Small multiples or interactive spaghetti line | Showing every series at once |
| Where are routes or locations? | Map | Using a map when geography adds no insight |

## 2. Interactive chart architecture

The ExcelTable examples repeatedly use PivotTables, slicers, filters, named ranges and dynamic formulas to control dashboard visuals. This approach can make an interactive dashboard without macros when the workbook is designed around a well-formed source table.

Reusable build sequence:
1. Convert source data to an Excel Table.
2. Build a PivotTable or Data Model measure.
3. Insert a PivotChart.
4. Add slicers for key dimensions and a Timeline for dates where relevant.
5. Connect slicers to all compatible PivotTables.
6. Use named ranges or formula-driven cells for selection controls where a slicer is not suitable.
7. Use a chart source range that expands with the table or PivotTable.
8. Test filter state, multi-selection, empty results and refresh.
9. Show source period and last refresh time.

For Python-backed Excel AI, compute the table and KPI values in Python/SQLite, then write a clean summary table to Excel. Native Excel slicers and charts can sit on top of that table; they should not become a second source of truth.

## 3. Chart recipes

### 3.1 Interactive chart switcher
Purpose: let a user select a metric and switch among bar, doughnut and radar views.
- Store metrics in a consistent long-form table: dimension, metric, value, period.
- Provide a metric selector and chart-type selector.
- Use a PivotTable plus slicers or named-range formulas to produce the selected series.
- Keep the chart title and unit linked to the current selection.
- Radar is appropriate only for a small number of comparable dimensions on a shared scale.

Source example: https://exceltable.com/data-charts/interactive-chart-management-in-excel-for-dashboards

### 3.2 Spaghetti line chart with series toggles
Purpose: compare many category/department series over time without overwhelming the chart.
- Date/period is the x-axis; each category is a series.
- Provide multi-select slicers or checkboxes to show/hide series.
- Keep a consistent time range and axis scale.
- Limit visible series and highlight selected focus.
- Consider small multiples when the series have different scales.

Source example: https://exceltable.com/data-charts/interactive-excel-spaghetti-chart-with-line-toggle

### 3.3 Weekly / intraday combined chart
Purpose: show daily totals alongside category-level intraday components.
- Build a matrix with each weekday as a group and each category/intraday segment as a component.
- Calculate the daily total separately.
- Use a combo chart with helper series for daily bars and intraday detail.
- Apply a consistent secondary-axis policy; remove axes that add no information.
- Use data labels selectively and disclose whether the bars show totals or components.

Source example: https://exceltable.com/data-charts/download-interactive-weekly-sales-chart

### 3.4 Burndown and sprint-cycle visuals
Purpose: compare remaining work to time and show sprint flow.
- Baseline: total committed work at sprint start.
- Actual series: remaining work by date.
- Ideal series: planned linear reduction (or approved non-linear plan).
- Use the same unit throughout (story points, hours or task count).
- Do not mix task counts with story points.
- Track scope additions separately so the chart distinguishes work completed from scope added.

Source examples:
- https://exceltable.com/data-charts/epic-task-burndown-chart-in-excel-for-dashboards
- https://exceltable.com/data-charts/task-progression-funnel-in-excel-for-backlog

### 3.5 Funnel chart
Purpose: expose drop-off across ordered stages.
- Use fixed process stage order.
- Display absolute volume and conversion percentage.
- Define the denominator for each conversion rate.
- Validate that later-stage volume cannot exceed earlier-stage volume unless the process permits re-entry or aggregation.
- Add stage ageing to distinguish volume from bottleneck duration.

### 3.6 Progress bar / progress doughnut / progress circle
Purpose: show completion against a defined target.
- Actual, target, remaining = MAX(Target-Actual,0).
- Cap the visual at 100% if overachievement is displayed separately.
- Show the exact percentage next to the graphic.
- Use a standard bar for accurate comparison; circular gauges are decorative summaries.
- Distinguish completion from quality or value delivered.

Example formulas:
```excel
=IFERROR(Actual/Target,0)
=MAX(Target-Actual,0)
=MIN(Actual/Target,1)
```

Source examples:
- https://exceltable.com/data-charts/page-4
- https://exceltable.com/data-charts/page-8
- https://exceltable.com/data-charts/page-9

### 3.7 Ranking and sorted horizontal bar
Purpose: compare many categories or entities.
- Sort descending by selected metric.
- Show exact value labels if space allows.
- Group small/other categories rather than producing too many bars.
- Keep filters stable so rank comparisons are meaningful.
- If rank is recalculated after filtering, label it as rank within the current selection.

### 3.8 Radar / polar chart
Purpose: compare profiles across a small set of dimensions.
- All axes must have comparable scale and direction.
- Use a small number of series.
- Normalise metrics where units differ.
- Avoid using the polygon area as a quantitative score.
- Provide a table alongside it for exact values.

### 3.9 Map and logistics route visualisation
Purpose: compare route performance spatially.
- Require location, route, driver/vehicle and period dimensions.
- Show distance, duration, cost, capacity and on-time service as separate measures.
- Do not distort the map scale or hide route filters.
- Include a non-map summary table because maps are not ideal for precise ranking.

### 3.10 Fan, bubble, doughnut and combo charts
- Fan chart: show multiple possible paths or uncertainty bands; label scenario assumptions.
- Bubble: encode a third variable in bubble area, not diameter; provide a legend.
- Doughnut: use for a small number of parts of a whole, with total and period stated.
- Combo: use when two measures have different units, but avoid misleading dual axes; direct labels and clear scale titles are mandatory.

## 4. Dashboard composition patterns found in the source collection

The pages and examples cover:
- KPI + chart composition for sales dashboards.
- Logistics maps and expense dashboards.
- Sprint-cycle, epic-burndown and backlog funnel views.
- Interactive chart switching and multi-select line series.
- Fan, cursor pie, line, ranking bar and sales funnel charts.
- Progress bars, speedometers, polar/radar and doughnut charts.
- Roadmaps and project task-manager menus.
- Portfolio, cash-flow and investment-return visualisations.
- Payroll fund and HR performance charts.
- Sales comparison, POS, SKU and inventory views.
- Animated infographic concepts and 3D-styled report blocks.

A visually complex chart should not be used just because it is available. The selected visual needs to answer a specific question more clearly than a standard bar or line chart.

## 5. Accessible source page index

### Page 1 — Business data charts
https://exceltable.com/data-charts/
Visible examples include logistics route map, epic task burndown, task progression funnel, logistics expense dashboard, sales dashboard composition and interactive chart management.

### Page 2 — Dynamic Excel chart templates
https://exceltable.com/data-charts/page-2
Search-indexed examples include radial chart with interactive filters and PivotTable controls, payroll-cost distribution, combo revenue forecast, team-satisfaction charts and final-stage sales-funnel visualisation.

### Page 3 — Chart tutorials and interactive visuals
https://exceltable.com/data-charts/page-3
Search-indexed examples include interactive chart management, spaghetti comparisons, dynamic Agile burndown, team engagement dashboards, logistics analysis, product cards, sprint-cycle visuals, donut charts, grouped bars, butterfly funnels, combo columns, radar charts and calendar heatmaps.

### Page 4 — Free charts for dashboards
https://exceltable.com/data-charts/page-4
Visible examples include fan chart, interactive cursor pie, small-business sales dashboard, progress coverage chart, interactive line chart and sales-funnel chart.

### Page 5 — Interactive report visualisation
https://exceltable.com/data-charts/page-5
Search-indexed examples include sprint cycle, burndown, income comparison, Agile project dashboard, spaghetti line chart with toggles, radar chart, Pivot stacked bar with data switching, interactive line chart, sales BI dashboard, investment-return mini dashboard, weekly sales, profit flow and ROI dashboards.

### Page 6 — Chart design and dashboard visuals
https://exceltable.com/data-charts/page-6
Search-indexed examples include budget/timeline progress bars, weekly sales-team dashboard, brand marketing strategy dashboard and sales performance reporting.

### Page 7 — Dashboard development charts
https://exceltable.com/data-charts/page-7
Directly visible examples include developer roadmap, 3D roadmap, luxury packaging small-business dashboard, animated infographic fish chart, polar chart, speedometer progress bar, exponential growth bars, task manager menu, interactive roadmap, project task manager, radar coverage, sales comparison, POS, market overlap, ABC dashboard, investment portfolio and 3D stacked-bar infographics.

### Page 8 — Business data charts
https://exceltable.com/data-charts/page-8
Search-indexed examples include GETPIVOTDATA-based charts, CONCATENATE/INDEX/MATCH-driven chart controls, progress doughnut, three-band progress bar, weekly line chart and doughnut/bubble chart.

### Page 9 — Chart templates for reports
https://exceltable.com/data-charts/page-9
Search-indexed examples include interactive weekly sales, weekly line charts, doughnut/bubble visuals and progress-circle charts.

### Page 10
https://exceltable.com/data-charts/page-10
The page was supplied by the user but did not return content in the research fetch. Its specific article list is not asserted here.

## 6. Sources and limits

The source landing page and several pages were opened directly. Search-indexed page summaries supplied title/description data for some pages whose direct page fetch returned cache misses or HTTP 406. Page 10 could not be fetched. Individual article pages and downloadable workbook files have not all been inspected.

See SOURCES-AND-COVERAGE.md for access limitations and reuse policy.
