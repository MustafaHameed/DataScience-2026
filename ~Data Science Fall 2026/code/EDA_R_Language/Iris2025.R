############################################################
# DATA SCIENCE BASICS WITH R – ENHANCED COMMENTARY
# Dataset: iris (Built-in R dataset)
#
# Learning Objectives:
# 1. Understand the structure of a dataset
# 2. Perform basic Exploratory Data Analysis (EDA)
# 3. Visualize data using histograms and scatter plots
# 4. Apply filtering, subsetting, and aggregation
#
# Context:
# These steps represent the FIRST phase of any
# data science or machine learning workflow.
############################################################


# ==========================================================
# 1. Viewing the Dataset
# ==========================================================

# View() opens the dataset in a spreadsheet-like format.
# Each row represents one iris flower; each column is a
# measurement or its species label.
# Note: View() does NOT modify the data.
# View(iris)  # Optional in an interactive R session.


# ==========================================================
# 2. Checking Dataset Dimensions
# ==========================================================

# dim() returns the number of rows and columns.
# iris contains 150 observations and 5 variables:
# four numeric measurements and one categorical Species.
print(dim(iris))


# ==========================================================
# 3. Previewing Data Values
# ==========================================================

# head() displays the first 6 observations.
print(head(iris))

# Show only the first 3 observations.
print(head(iris, n = 3))

# tail() displays the last 6 observations.
print(tail(iris))


# ==========================================================
# 4. Understanding Dataset Documentation
# ==========================================================

# ?iris opens the official R documentation.
# Measurements are in centimeters (cm).
# Species has three classes: setosa, versicolor, virginica.
# ?iris


# ==========================================================
# 5. Inspecting Dataset Structure
# ==========================================================

# str() reveals variable names, types, and sample values.
# Species is a factor, while the four measurements are numeric.
# Checking types matters before statistical analysis or modeling.
str(iris)
# Columns are checked separately. Species counts describe class balance.
print(colSums(is.na(iris)))
print(table(iris$Species))
print(round(prop.table(table(iris$Species)) * 100, 1))


# ==========================================================
# 6. Summary Statistics
# ==========================================================

# summary() reports min, quartiles, median, mean, and max
# for numeric columns, plus class counts for Species.
# Use this to assess spread, central tendency, and balance.
print(summary(iris))


# ==========================================================
# 7. Histogram: Distribution of Sepal Length
# ==========================================================

# A histogram displays the frequency of numeric measurements.
# Here we examine how sepal lengths are distributed.
hist(iris$Sepal.Length, breaks = 10,
     col  = "steelblue",
     main = "Histogram of Sepal Length",
     xlab = "Sepal Length (cm)",
     ylab = "Frequency")


# ==========================================================
# 8. Histogram: Distribution of Petal Length
# ==========================================================

# This histogram pools the species. Compare its peaks with the grouped
# boxplot to see which species contribute to the low and high values.
hist(iris$Petal.Length, breaks = 12,
     col  = "steelblue",
     main = "Histogram of Petal Length",
     xlab = "Petal Length (cm)",
     ylab = "Frequency")


# Group summaries make the overlap visible in numbers as well as plots.
boxplot(Petal.Length ~ Species, data = iris, col = "lightblue",
        xlab = "Species", ylab = "Petal length (cm)")
print(aggregate(Petal.Length ~ Species, iris, function(x) {
  c(n = length(x), median = median(x), min = min(x), max = max(x))
}))
# Setosa ends at 1.9 cm. Versicolor and virginica overlap from 4.5 to 5.1 cm.

# ==========================================================
# 9. Scatter Plot: Petal Length vs Petal Width
# ==========================================================

# Scatter plots reveal relationships between two variables.
# Each point represents a flower.
# A rising trend suggests a positive association.
plot(iris$Petal.Length, iris$Petal.Width,
     col  = as.integer(iris$Species),
     main = "Scatter Plot of Petal Length vs Petal Width",
     xlab = "Petal Length (cm)",
     ylab = "Petal Width (cm)",
     pch  = 19)

legend("topleft", legend = levels(iris$Species),
       col = seq_along(levels(iris$Species)), pch = 19, bty = "n")

# The pooled correlation combines trends inside and between species.
# Compare 0.96 overall with 0.33, 0.79, and 0.32 within groups.
petal_correlation <- function(flowers) {
  cor(flowers$Petal.Length, flowers$Petal.Width)
}
print(round(c(overall = petal_correlation(iris),
              sapply(split(iris, iris$Species), petal_correlation)), 2))


# ==========================================================
# 10. Scatter Plot: Sepal Length vs Sepal Width
# ==========================================================

# Compare the two sepal measurements.
# Color points by species to reveal potential class patterns.
plot(iris$Sepal.Length, iris$Sepal.Width,
     col  = as.integer(iris$Species),
     main = "Scatter Plot of Sepal Length vs Sepal Width",
     xlab = "Sepal Length (cm)",
     ylab = "Sepal Width (cm)",
     pch  = 19)
legend("topright", legend = levels(iris$Species),
       col = seq_along(levels(iris$Species)),
       pch = 19, bty = "n")


# ==========================================================
# 11. Data Subsetting: Long-Petal Flowers
# ==========================================================

# Logical indexing selects observations with Petal.Length > 4.
# Retain Species and Petal.Length for focused analysis.
# The strict cutoff excludes a flower measured at exactly 4 cm.
iris1 <- iris[iris$Petal.Length > 4,
             c("Species", "Petal.Length")]

# The 84 selected flowers include 34 versicolor and 50 virginica.
print(nrow(iris1))
print(table(iris1$Species))
print(head(iris1))


# ==========================================================
# 12. Aggregation: Mean Petal Length by Species
# ==========================================================

# aggregate() calculates group-wise statistics.
# Petal.Length ~ Species means average petal length
# for each species in the filtered dataset.
# Only species represented after filtering appear.
iris2 <- aggregate(Petal.Length ~ Species,
                   data = iris1,
                   FUN = mean)

# Versicolor rises from 4.26 cm across its full group to 4.52 cm here.
# All virginica flowers qualify, so their mean stays at 5.55 cm.
print(iris2)


# ==========================================================
# 13. Post-Aggregation Filtering
# ==========================================================

# Keep species whose mean petal length exceeds 5 cm
# among the previously selected long-petal flowers.
# This demonstrates filtering AFTER aggregation.
iris3 <- subset(iris2, Petal.Length > 5)

# Only virginica has a selected-group mean above 5 cm.
print(iris3)


############################################################
# END OF ENHANCED SCRIPT
#
# Key Takeaway:
# This workflow demonstrates dataset inspection,
# visualization, subsetting, and grouped summaries
# before applying machine learning classification models.
############################################################
