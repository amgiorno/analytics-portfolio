# Operations BI Dashboard — Tableau / Power BI Style

An interactive business-intelligence dashboard by **Anne Giorno**, built as a self-contained web page so anyone can open it without a Tableau or Power BI license. The design and logic mirror how I build in Tableau and Power BI.

**Live concepts demonstrated:** slicer-style filters (location, channel, category), KPI cards, calculated measures (average order value, labor %), monthly trend and location comparison charts, a location scorecard, and conditional formatting that flags labor cost over the 30% target.

## Business questions
- Which locations and channels drive sales?
- Is labor cost staying within target as sales grow?
- How do category and channel mix change the average order?

## Data
Fully synthetic Jan–Jun 2026 operations data for four locations (288 aggregated rows; $755,375 sales, 61,518 orders). No employer or customer data.

## How Tableau / Power BI skills transfer
| This page | Tableau | Power BI |
|---|---|---|
| Dropdown filters | Dashboard filter actions | Slicers |
| KPI cards | BANs / KPI sheets | Card visuals |
| Avg order, labor % | Calculated fields | DAX measures |
| Scorecard flags | Conditional formatting | Conditional formatting |
| Trend + bar views | Line / bar worksheets | Line / column visuals |

## Run it
Open `index.html` in any browser. Change the filters — every KPI, chart, and table recalculates.

Anne Giorno · Bristol, TN · [LinkedIn](https://www.linkedin.com/in/agiorno) · [GitHub](https://github.com/amgiorno)
