############################################################
# Exploratory Data Analysis (EDA) with mtcars
# Companion script for mtcars_EDA_Handout.qmd
#
# Workflow:
# 1. Ask a question
# 2. Inspect structure and quality
# 3. Summarize distributions
# 4. Visualize groups and relationships
# 5. Interpret patterns with limitations
############################################################

# ----------------------------------------------------------
# 1. Prepare the working dataset
# ----------------------------------------------------------

# mtcars is built into R, so no file or package installation is required.
data(mtcars)

# Keep the original data unchanged and correct the analysis types in a copy.
# Numeric codes for cyl, vs, am, gear, and carb represent categories.
cars <- mtcars
cars$cyl <- factor(cars$cyl)
cars$am <- factor(cars$am, levels = c(0, 1),
                  labels = c("Automatic", "Manual"))
cars$vs <- factor(cars$vs, levels = c(0, 1),
                  labels = c("V-shaped", "Straight"))
cars$gear <- factor(cars$gear)
cars$carb <- factor(cars$carb)

# Main question:
# Which vehicle characteristics are associated with fuel economy,
# and how confident can we be in the observed patterns?

# ----------------------------------------------------------
# 2. Inspect the table
# ----------------------------------------------------------

# dim() reports rows (observations) and columns (variables).
print(dim(cars))

# head() and tail() reveal the layout without printing all rows.
print(head(cars, 5))
print(tail(cars, 3))
print(names(cars))
str(cars)

# The official documentation explains units and source.
# Uncomment this line in an interactive R session:
# ?mtcars

# Basic checks: missing values and complete duplicate rows.
missing_by_column <- colSums(is.na(cars))
duplicate_rows <- sum(duplicated(cars))

print(missing_by_column)
cat("Duplicate rows:", duplicate_rows, "\n")

# Fail explicitly if the expected teaching dataset has changed.
stopifnot(
  nrow(cars) == 32,
  ncol(cars) == 11,
  all(missing_by_column == 0),
  duplicate_rows == 0
)

# ----------------------------------------------------------
# 3. Summarize numeric variables
# ----------------------------------------------------------

numeric_variables <- c("mpg", "hp", "wt", "disp", "drat", "qsec")
print(summary(cars[numeric_variables]))

# The median is the midpoint. Q1 and Q3 bound the middle half of the MPG values.
mpg_summary <- c(
  minimum = min(cars$mpg),
  q1 = unname(quantile(cars$mpg, 0.25)),
  median = median(cars$mpg),
  mean = mean(cars$mpg),
  q3 = unname(quantile(cars$mpg, 0.75)),
  maximum = max(cars$mpg),
  standard_deviation = sd(cars$mpg)
)
print(round(mpg_summary, 2))

# Assertions connect the implementation to the values discussed in the handout.
stopifnot(
  isTRUE(all.equal(round(mean(cars$mpg), 2), 20.09)),
  isTRUE(all.equal(round(sd(cars$mpg), 2), 6.03))
)

# ----------------------------------------------------------
# 4. Summarize categorical variables
# ----------------------------------------------------------

categorical_variables <- c("cyl", "am", "gear", "vs", "carb")
category_counts <- lapply(cars[categorical_variables], table)
print(category_counts)

# Proportions support comparison, while counts retain sample-size context.
cat("\nCylinder percentages:\n")
print(round(prop.table(table(cars$cyl)) * 100, 1))
cat("\nTransmission percentages:\n")
print(round(prop.table(table(cars$am)) * 100, 1))

# ----------------------------------------------------------
# 5. Examine numeric distributions
# ----------------------------------------------------------

# A histogram shows the shape of a numeric variable.
hist(
  cars$mpg,
  breaks = 8,
  col = "steelblue",
  border = "white",
  main = "Distribution of MPG",
  xlab = "Miles per gallon",
  ylab = "Number of cars"
)
abline(v = mean(cars$mpg), col = "darkred", lwd = 2, lty = 2)
legend("topright", "Mean", col = "darkred", lty = 2, lwd = 2, bty = "n")

# A boxplot summarizes spread and flags possible unusual observations.
# Such observations require investigation; they are not automatically errors.
boxplot(
  cars$mpg,
  horizontal = TRUE,
  col = "lightblue",
  main = "Boxplot of MPG",
  xlab = "Miles per gallon"
)

# Use a bar chart, not a histogram, for category counts.
barplot(
  table(cars$cyl),
  col = c("lightgreen", "gold", "salmon"),
  main = "Cars by Number of Cylinders",
  xlab = "Cylinders",
  ylab = "Count"
)

# ----------------------------------------------------------
# 6. Compare a numeric outcome across categories
# ----------------------------------------------------------

boxplot(
  mpg ~ cyl,
  data = cars,
  col = c("lightgreen", "gold", "salmon"),
  main = "MPG by Cylinder Count",
  xlab = "Cylinders",
  ylab = "Miles per gallon"
)

# Read the mean beside n. The 11 four-cylinder cars average 26.66 MPG,
# and the 14 eight-cylinder cars average 15.10 MPG.
mpg_by_cyl <- aggregate(
  mpg ~ cyl,
  data = cars,
  FUN = function(x) {
    c(n = length(x), mean = mean(x), median = median(x), sd = sd(x))
  }
)
print(mpg_by_cyl)

boxplot(
  mpg ~ am,
  data = cars,
  col = c("lightblue", "lightyellow"),
  main = "MPG by Transmission",
  xlab = "Transmission",
  ylab = "Miles per gallon"
)

mpg_by_transmission <- aggregate(
  mpg ~ am,
  data = cars,
  FUN = function(x) {
    c(n = length(x), mean = mean(x), median = median(x), sd = sd(x))
  }
)
print(mpg_by_transmission)

# The 13 manuals average 24.39 MPG. The 19 automatics average 17.15 MPG.
# Compare their mean weights to see one design difference between the groups.
print(aggregate(wt ~ am, data = cars, FUN = mean))

# ----------------------------------------------------------
# 7. Explore relationships between numeric variables
# ----------------------------------------------------------

plot(
  cars$wt, cars$mpg,
  pch = 19,
  col = "steelblue",
  main = "MPG vs Weight",
  xlab = "Weight (1,000 lbs)",
  ylab = "Miles per gallon"
)
weight_fit <- lm(mpg ~ wt, data = cars)
abline(weight_fit, col = "darkred", lwd = 2)

plot(
  cars$hp, cars$mpg,
  pch = 19,
  col = "coral",
  main = "MPG vs Horsepower",
  xlab = "Gross horsepower",
  ylab = "Miles per gallon"
)
power_fit <- lm(mpg ~ hp, data = cars)
abline(power_fit, col = "darkred", lwd = 2)

# Each coefficient comes from a separate line. Multiply the horsepower slope
# by 50 to express the fitted MPG change over a 50 hp difference.
print(round(c(mpg_per_1000_lb = unname(coef(weight_fit)["wt"]),
              mpg_per_50_hp = 50 * unname(coef(power_fit)["hp"])), 2))

# Correlation describes linear association, not causation or nonlinear shape.
correlation_matrix <- cor(cars[numeric_variables])
print(round(correlation_matrix, 2))

stopifnot(
  isTRUE(all.equal(round(cor(cars$mpg, cars$wt), 2), -0.87)),
  isTRUE(all.equal(round(cor(cars$mpg, cars$hp), 2), -0.78))
)

# ----------------------------------------------------------
# 8. Filter rows and aggregate groups
# ----------------------------------------------------------

# Keep cars strictly above 20 MPG. The same variable selects rows
# and supplies the mean, so the filtered average rises by construction.
efficient <- cars[
  cars$mpg > 20,
  c("mpg", "cyl", "hp", "wt")
]
print(efficient)
cat("\nCars with MPG greater than 20:", nrow(efficient), "\n")

print(round(rbind(
  all_cars = c(n = nrow(cars), mean_mpg = mean(cars$mpg)),
  above_20 = c(n = nrow(efficient), mean_mpg = mean(efficient$mpg))
), 2))

# This cylinder summary uses the full data frame, so all 32 cars contribute.
mean_mpg_by_cyl <- aggregate(mpg ~ cyl, data = cars, FUN = mean)
mean_mpg_by_cyl$mpg <- round(mean_mpg_by_cyl$mpg, 2)
print(mean_mpg_by_cyl)

# ----------------------------------------------------------
# 9. Guided mini-lab checks
# ----------------------------------------------------------

# Example 4: count high-horsepower cars and report their mean MPG.
high_power <- cars[cars$hp > 200, c("mpg", "hp", "wt", "cyl")]
cat("\nCars with horsepower above 200:", nrow(high_power), "\n")
if (nrow(high_power) > 0) {
  cat("Their mean MPG:", round(mean(high_power$mpg), 2), "\n")
} else {
  warning("No cars meet the horsepower threshold.")
}

# Compare medians as a useful follow-up to the mean comparison.
median_mpg_by_transmission <- aggregate(
  mpg ~ am, data = cars, FUN = median
)
print(median_mpg_by_transmission)

# ----------------------------------------------------------
# 10. Practice tasks
# ----------------------------------------------------------

# 1. Draw hist(cars$wt). Is the distribution skewed?
# 2. Draw boxplot(hp ~ cyl, data = cars). Which group varies most?
# 3. Compute cor(cars$hp, cars$wt) and plot(cars$wt, cars$hp).
# 4. Change the horsepower threshold and explain how the subset changes.
# 5. Write one interpretation with: pattern, evidence, limitation,
#    and next question.

cat("\nEDA complete. Summaries and correlations were verified.\n")
