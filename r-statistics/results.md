# Results (verified)

- Days analysed: 180
- Mean daily sales: $2,713.55; median $2,651.91; SD $441.60
- Promotion days mean: $3,095.97 vs non-promotion $2,665.75
- Welch two-sample t statistic: 4.01 (promotion days sell more; run the R script for the exact p-value)
- Linear model sales ~ promotion + weekend + staff:
  - Intercept 1836.74, promotion 453.89, weekend 667.01, staff 90.58
  - R-squared 0.681
- Interpretation: promotions and weekends lift sales; each additional staff member is associated with about $91 more daily sales in this synthetic data. Association is not proof of causation.
