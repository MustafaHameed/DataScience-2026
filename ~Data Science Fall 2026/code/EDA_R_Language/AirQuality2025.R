############################################################
# DATA SCIENCE BASICS WITH R – ENHANCED COMMENTARY
# Dataset: airquality (Built-in R dataset)
#
# Learning Objectives:
# 1. Understand the structure of a dataset
# 2. Perform basic Exploratory Data Analysis (EDA)
# 3. Visualize data using histograms and scatter plots
# 4. Apply filtering, subsetting, and aggregation
# 5. Handle missing values (NA) correctly
#
# Context:
# These steps represent the FIRST phase of a data
# science or machine learning workflow.
############################################################


# ==========================================================
# 1. Viewing the Dataset
# ==========================================================

# airquality contains daily air quality measurements in
# New York, May through September 1973.
# Each row represents one day; columns contain measurements
# and the month/day of observation.
# View() opens the data in RStudio's spreadsheet-style viewer.
# Note: View() does NOT modify the dataset.
data("airquality")
# View(airquality)  # Optional in an interactive R session.


# ==========================================================
# 2. Checking Dataset Dimensions
# ==========================================================

# dim() returns the number of rows and columns.
# airquality has 153 observations and 6 variables.
print(dim(airquality))


# ==========================================================
# 3. Previewing Data Values
# ==========================================================

# head() displays the first 6 rows by default.
print(head(airquality))

# Show only the first 3 observations.
print(head(airquality, n = 3))

# tail() displays the final 6 observations.
print(tail(airquality))


# ==========================================================
# 4. Understanding Dataset Documentation
# ==========================================================

# ?airquality opens the official dataset help page.
# Important variables include:
# - Ozone: mean ozone concentration (parts per billion)
# - Solar.R: solar radiation (Langleys)
# - Wind: average wind speed (miles per hour)
# - Temp: maximum daily temperature (degrees Fahrenheit)
# - Month: month number (5 through 9)
# - Day: day of the month
# Check the documentation before interpreting units.
# ?airquality


# ==========================================================
# 5. Inspecting Dataset Structure
# ==========================================================

# str() displays variable names, types, and sample values.
# Some Ozone and Solar.R observations are missing (NA).
str(airquality)

# Count missing observations in each column.
print(colSums(is.na(airquality)))
print(round(100 * colMeans(is.na(airquality)), 1))


# ==========================================================
# 6. Summary Statistics
# ==========================================================

# summary() shows min, quartiles, median, mean, max,
# and the number of missing values for numeric columns.
print(summary(airquality))

# Compute the center and spread from the 116 days with recorded ozone.
# The mean of 42.13 ppb exceeds the median of 31.50 ppb, consistent with
# the long upper tail in the next histogram.
print(round(c(mean = mean(airquality$Ozone, na.rm = TRUE),
              median = median(airquality$Ozone, na.rm = TRUE),
              sd = sd(airquality$Ozone, na.rm = TRUE)), 2))


# ==========================================================
# 7. Histogram: Distribution of Ozone
# ==========================================================

# A histogram shows how frequently ozone levels occur.
# hist() automatically excludes missing Ozone values.
# Questions:
# - Are ozone levels concentrated at lower values?
# - Are there unusually high ozone measurements?
hist(airquality$Ozone, breaks = 12,
     col  = "steelblue",
     main = "Histogram of Ozone",
     xlab = "Ozone (ppb)",
     ylab = "Frequency")


# ==========================================================
# 8. Histogram: Distribution of Temperature
# ==========================================================

# Examine the distribution of maximum daily temperatures.
# Temperature is measured in degrees Fahrenheit.
hist(airquality$Temp, breaks = 10,
     col  = "steelblue",
     main = "Histogram of Daily Temperature",
     xlab = "Temperature (degrees F)",
     ylab = "Number of Days")


# ==========================================================
# 9. Scatter Plot: Temperature vs Ozone
# ==========================================================

# Each point represents a day with both measurements.
# plot() omits observations with missing plotted values.
# A rising pattern may indicate a positive association.
plot(airquality$Temp, airquality$Ozone,
     col  = "steelblue",
     main = "Scatter Plot of Temperature vs Ozone",
     xlab = "Temperature (degrees F)",
     ylab = "Ozone (ppb)",
     pch  = 19)

temp_fit <- lm(Ozone ~ Temp, data = airquality, na.action = na.omit)
abline(temp_fit, col = "darkred", lwd = 2)
# The fitted line rises 2.43 ppb per degree F over the 116 measured days.
# Days at similar temperatures can still have quite different ozone values.
print(coef(temp_fit)["Temp"])


# ==========================================================
# 10. Scatter Plot: Wind vs Ozone
# ==========================================================

# Explore whether ozone measurements vary with wind speed.
# Missing Ozone values are excluded from the plot.
plot(airquality$Wind, airquality$Ozone,
     col  = "steelblue",
     main = "Scatter Plot of Wind vs Ozone",
     xlab = "Wind Speed (mph)",
     ylab = "Ozone (ppb)",
     pch  = 19)

wind_fit <- lm(Ozone ~ Wind, data = airquality, na.action = na.omit)
abline(wind_fit, col = "darkred", lwd = 2)
# The separate wind line falls 5.55 ppb per mph, also using 116 days.
print(coef(wind_fit)["Wind"])
print(c(temp_days = nobs(temp_fit), wind_days = nobs(wind_fit)))

# The matrix uses the same 111 complete days for all four variables.
weather <- airquality[c("Ozone", "Solar.R", "Wind", "Temp")]
print(sum(complete.cases(weather)))
print(round(cor(weather, use = "complete.obs"), 2))

# Each ozone mean uses recorded ozone for its month. Wind and temperature
# use all days. June's ozone mean is based on just 9 of 30 days.
month_name <- factor(airquality$Month, levels = 5:9, labels = month.name[5:9])
boxplot(airquality$Ozone ~ month_name, col = "lightblue",
        xlab = "Month", ylab = "Ozone (ppb)")
monthly <- do.call(rbind, lapply(split(airquality, month_name), function(days) {
  data.frame(
    days = nrow(days),
    ozone_n = sum(!is.na(days$Ozone)),
    ozone_mean = mean(days$Ozone, na.rm = TRUE),
    wind_mean = mean(days$Wind),
    temp_mean = mean(days$Temp)
  )
}))
print(round(monthly, 2))


# ==========================================================
# 11. Data Subsetting: High-Ozone Days
# ==========================================================

# Select days with Ozone > 50 ppb.
# Keep Month and Ozone for the next aggregation step.
# !is.na() explicitly removes missing ozone measurements.
aq1 <- airquality[!is.na(airquality$Ozone) &
                  airquality$Ozone > 50,
                  c("Month", "Ozone")]

# 34 of the 116 recorded ozone days satisfy this cutoff.
print(nrow(aq1))
print(head(aq1, 8))


# ==========================================================
# 12. Aggregation: Mean Ozone by Month
# ==========================================================

# aggregate() computes group-wise statistics.
# Ozone ~ Month means calculate mean Ozone for each month.
# IMPORTANT: The input is aq1, so these are averages
# ONLY for high-ozone days (Ozone > 50), not all days.
aq2 <- aggregate(Ozone ~ Month,
                 data = aq1,
                 FUN = mean)

# Read each mean beside its count. May's 115 ppb comes from one day.
aq2$n <- as.integer(table(aq1$Month)[as.character(aq2$Month)])
print(aq2)


# ==========================================================
# 13. Post-Aggregation Filtering
# ==========================================================

# Keep months where the average Ozone on high-ozone
# days exceeds 70 ppb.
# This demonstrates filtering AFTER aggregation.
aq3 <- subset(aq2, Ozone > 70)

# All five months pass this second filter.
print(aq3)


############################################################
# END OF ENHANCED SCRIPT
#
# Key Takeaway:
# This workflow demonstrates dataset inspection,
# missing-value awareness, visualization, filtering,
# and group-wise analysis before predictive modeling.
############################################################
