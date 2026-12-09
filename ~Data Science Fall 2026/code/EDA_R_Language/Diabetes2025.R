############################################################
# DATA SCIENCE BASICS WITH R – ENHANCED COMMENTARY
# Dataset: Pima.tr2 (MASS package)
#
# Learning Objectives:
# 1. Inspect a medical measurement dataset
# 2. Distinguish predictors from the outcome variable
# 3. Count and report missing values
# 4. Compare numeric features across outcome groups
# 5. Explore associations before classification modeling
#
# Important:
# This dataset is for teaching EDA. It is not a diagnostic
# tool and does not represent a population-wide diabetes test.
############################################################


# ==========================================================
# 1. Load the Dataset
# ==========================================================

# MASS is a recommended R package and normally ships with R.
library(MASS)
data(Pima.tr2)

# Work on a copy and give the variables descriptive labels.
diabetes <- Pima.tr2
names(diabetes) <- c(
  "Pregnancies", "Glucose", "BloodPressure", "SkinThickness",
  "BMI", "DiabetesPedigree", "Age", "Diabetes"
)

# Each row represents one woman in the Pima teaching subset.
# View(diabetes)  # Optional in an interactive R session.


# ==========================================================
# 2. Inspect Shape, Preview, and Structure
# ==========================================================

# The dataset has 300 observations and 8 variables.
print(dim(diabetes))
print(head(diabetes, 5))
print(tail(diabetes, 3))
str(diabetes)

# Check the official documentation for source and variable definitions.
# ?Pima.tr2


# ==========================================================
# 3. Check Data Quality
# ==========================================================

# Missing values are not zeros and must be reported explicitly.
missing_by_column <- colSums(is.na(diabetes))
missing_percent <- 100 * colMeans(is.na(diabetes))

print(missing_by_column)
print(round(missing_percent, 1))

# Verify the expected teaching dataset shape and response levels.
stopifnot(
  nrow(diabetes) == 300,
  ncol(diabetes) == 8,
  identical(levels(diabetes$Diabetes), c("No", "Yes"))
)


# ==========================================================
# 4. Outcome Balance
# ==========================================================

# The outcome has two classes: No and Yes.
print(table(diabetes$Diabetes))
print(round(prop.table(table(diabetes$Diabetes)) * 100, 1))

# There are 194 "No" and 106 "Yes" observations.
# The majority-class rate is 194 / 300, or about 64.7%.
print(round(max(table(diabetes$Diabetes)) / nrow(diabetes), 3))


# ==========================================================
# 5. Summarize Numeric Predictors
# ==========================================================

predictors <- diabetes[c(
  "Pregnancies", "Glucose", "BloodPressure", "SkinThickness",
  "BMI", "DiabetesPedigree", "Age"
)]

print(summary(predictors))

glucose_summary <- c(
  minimum = min(diabetes$Glucose),
  q1 = unname(quantile(diabetes$Glucose, 0.25)),
  median = median(diabetes$Glucose),
  mean = mean(diabetes$Glucose),
  q3 = unname(quantile(diabetes$Glucose, 0.75)),
  maximum = max(diabetes$Glucose),
  standard_deviation = sd(diabetes$Glucose)
)
print(round(glucose_summary, 2))


# ==========================================================
# 6. Single-Variable Distributions
# ==========================================================

hist(
  diabetes$Glucose,
  breaks = 12,
  col = "steelblue",
  border = "white",
  main = "Distribution of Plasma Glucose",
  xlab = "Plasma glucose concentration",
  ylab = "Number of women"
)

hist(
  diabetes$BMI,
  breaks = 12,
  col = "darkseagreen",
  border = "white",
  main = "Distribution of BMI",
  xlab = "Body mass index",
  ylab = "Number of women"
)

# Age is numeric, while Diabetes is categorical.
boxplot(
  Age ~ Diabetes,
  data = diabetes,
  col = c("lightblue", "salmon"),
  main = "Age by Diabetes Class",
  xlab = "Diabetes class",
  ylab = "Age (years)"
)


# ==========================================================
# 7. Compare Predictors Across Outcome Groups
# ==========================================================

# Calculate available-case means within each outcome class. Each predictor
# uses all of its non-missing values in that group.
group_means <- data.frame(
  Predictor = names(predictors),
  No = sapply(split(predictors, diabetes$Diabetes), function(group) {
    sapply(group, mean, na.rm = TRUE)
  })[, "No"],
  Yes = sapply(split(predictors, diabetes$Diabetes), function(group) {
    sapply(group, mean, na.rm = TRUE)
  })[, "Yes"]
)
group_means[c("No", "Yes")] <- round(group_means[c("No", "Yes")], 2)
print(group_means)


# ==========================================================
# 8. Explore Relationships
# ==========================================================

plot(
  diabetes$BMI, diabetes$Glucose,
  pch = 19,
  col = c("steelblue", "firebrick")[diabetes$Diabetes],
  main = "Glucose vs BMI by Diabetes Class",
  xlab = "Body mass index",
  ylab = "Plasma glucose concentration"
)
legend(
  "topleft",
  legend = levels(diabetes$Diabetes),
  col = c("steelblue", "firebrick"),
  pch = 19,
  bty = "n",
  title = "Diabetes"
)

plot(
  diabetes$Age, diabetes$Glucose,
  pch = 19,
  col = c("steelblue", "firebrick")[diabetes$Diabetes],
  main = "Glucose vs Age by Diabetes Class",
  xlab = "Age (years)",
  ylab = "Plasma glucose concentration"
)
legend(
  "topleft",
  legend = levels(diabetes$Diabetes),
  col = c("steelblue", "firebrick"),
  pch = 19,
  bty = "n",
  title = "Diabetes"
)

# Use pairwise complete observations because different variables contain
# missing values. Each correlation pair may therefore use a different n.
correlation_matrix <- cor(predictors, use = "pairwise.complete.obs")
print(round(correlation_matrix, 2))


# ==========================================================
# 9. Filter and Summarize
# ==========================================================

# Select women whose BMI is at least 30, after excluding missing BMI.
# This is a descriptive EDA rule, not a diagnosis.
high_bmi <- diabetes[
  !is.na(diabetes$BMI) & diabetes$BMI >= 30,
  c("BMI", "Glucose", "Age", "Diabetes")
]

print(nrow(high_bmi))
print(table(high_bmi$Diabetes))
print(round(prop.table(table(high_bmi$Diabetes)) * 100, 1))

# Compare the outcome proportion in the full and filtered samples.
outcome_comparison <- rbind(
  all_rows = c(
    n = nrow(diabetes),
    yes_count = sum(diabetes$Diabetes == "Yes"),
    yes_percent = 100 * mean(diabetes$Diabetes == "Yes")
  ),
  bmi_at_least_30 = c(
    n = nrow(high_bmi),
    yes_count = sum(high_bmi$Diabetes == "Yes"),
    yes_percent = 100 * mean(high_bmi$Diabetes == "Yes")
  )
)
print(round(outcome_comparison, 1))

# Summarize glucose by outcome in the filtered sample.
print(aggregate(Glucose ~ Diabetes, data = high_bmi, FUN = function(x) {
  c(n = length(x), mean = mean(x), median = median(x))
}))


# ==========================================================
# 10. Practice and Interpretation
# ==========================================================

# 1. Draw a histogram of Age.
# 2. Which predictor has the largest missing percentage?
# 3. Compare BMI distributions by Diabetes class with boxplots.
# 4. Count rows with Glucose >= 140 and report the outcome classes.
# 5. Explain why a group difference is not proof of a causal effect.
# 6. Fit a classification model only after reserving test data.

cat("\nEDA complete. Missingness and outcome balance were verified.\n")

