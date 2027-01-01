# Operations sales analysis in R — Anne Giorno
# Synthetic daily sales data. Run: Rscript analysis.R

sales_data <- read.csv("daily_sales.csv")

cat("Summary of daily sales:\n")
print(summary(sales_data$sales))
cat("Standard deviation:", sd(sales_data$sales), "\n\n")

# Do promotion days sell more?
promo <- sales_data$sales[sales_data$promotion == 1]
non_promo <- sales_data$sales[sales_data$promotion == 0]
cat("Mean promotion-day sales:", mean(promo), "\n")
cat("Mean non-promotion sales:", mean(non_promo), "\n")
print(t.test(promo, non_promo))  # Welch two-sample t-test

# What drives daily sales?
model <- lm(sales ~ promotion + weekend + staff, data = sales_data)
print(summary(model))
cat("R-squared:", summary(model)$r.squared, "\n")

# Simple visual check
png("sales_by_day.png", width = 900, height = 500)
plot(sales_data$day, sales_data$sales, type = "l", col = "#2e75b6",
     main = "Daily Sales (synthetic)", xlab = "Day", ylab = "Sales ($)")
abline(h = mean(sales_data$sales), col = "#c00000", lty = 2)
dev.off()
