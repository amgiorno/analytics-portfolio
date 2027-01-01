# R Statistical Analysis — What Drives Daily Sales?

A base-R statistical analysis by **Anne Giorno** using fully synthetic daily operations data (180 days).

## Questions
1. Do promotion days sell more than non-promotion days?
2. How much do weekends and staffing levels contribute to daily sales?

## Methods
Descriptive statistics, Welch two-sample t-test, and multiple linear regression (`lm`) in base R — no extra packages required.

## Run it
```bash
Rscript analysis.R
```
Outputs the summary, t-test, regression table, R-squared, and `sales_by_day.png`.

## Key findings
See [results.md](results.md). In short: promotion and weekend days sell more, staffing is positively associated with sales, and the model explains about 68% of daily variation. Synthetic data — association, not causation.

Anne Giorno · Bristol, TN · [LinkedIn](https://www.linkedin.com/in/agiorno) · [GitHub](https://github.com/amgiorno)
