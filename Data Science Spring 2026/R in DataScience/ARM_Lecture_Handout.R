# Association Rule Mining (ARM): lecture companion script
# This file reproduces ARM_Lecture_Handout.qmd using the same 10 transactions.

# ------------------------------------------------------------
# 1. Setup
# ------------------------------------------------------------

# Install these packages once, then comment out the installation line.
# install.packages("arules")

if (!requireNamespace("arules", quietly = TRUE)) {
  stop("Package 'arules' is required. Run install.packages('arules') first.")
}

library(arules)

# ------------------------------------------------------------
# 2. Create and inspect the transaction data
# ------------------------------------------------------------

# A transaction is one basket. Each character vector contains the unique
# products present in that basket; quantities and duplicates are not modeled.
baskets <- list(
  T1  = c("laptop", "mouse", "keyboard"),
  T2  = c("laptop", "mouse"),
  T3  = c("laptop", "keyboard", "USB hub"),
  T4  = c("mouse", "keyboard", "mousepad"),
  T5  = c("laptop", "mouse", "keyboard", "USB hub"),
  T6  = c("mouse", "mousepad"),
  T7  = c("laptop", "mouse", "keyboard", "webcam"),
  T8  = c("keyboard", "headset"),
  T9  = c("laptop", "mouse", "keyboard", "mousepad"),
  T10 = c("laptop", "keyboard")
)

# arules expects a transactions object rather than an ordinary R list.
transactions <- as(baskets, "transactions")

cat("Transactions:", length(transactions), "\n")
cat("Unique items:", length(itemLabels(transactions)), "\n")
inspect(transactions)

# Single-item support provides a baseline before mining itemsets.
item_support <- sort(itemFrequency(transactions, type = "relative"),
                     decreasing = TRUE)
print(round(item_support, 3))

# ------------------------------------------------------------
# 3. Compute a rule by hand in R
# ------------------------------------------------------------

# This helper mirrors the mathematical definition "contains every item".
contains <- function(basket, items) {
  all(items %in% basket)
}

# Return all important counts and measures for {lhs} -> {rhs}.
# This makes the calculation reusable for other rules and lab exercises.
calculate_rule <- function(data, lhs, rhs) {
  if (length(data) == 0L) {
    stop("At least one transaction is required.")
  }
  if (length(lhs) == 0L || length(rhs) == 0L) {
    stop("Both lhs and rhs must contain at least one item.")
  }
  if (length(intersect(lhs, rhs)) > 0L) {
    stop("lhs and rhs cannot contain the same item.")
  }

  n <- length(data)
  n_lhs <- sum(vapply(data, contains, logical(1), items = lhs))
  n_rhs <- sum(vapply(data, contains, logical(1), items = rhs))
  n_both <- sum(vapply(data, contains, logical(1),
                       items = c(lhs, rhs)))

  if (n_lhs == 0L) {
    stop("The lhs itemset does not occur in the data.")
  }
  if (n_rhs == 0L) {
    stop("The rhs itemset does not occur in the data.")
  }

  support <- n_both / n
  confidence <- n_both / n_lhs
  lhs_coverage <- n_lhs / n
  rhs_support <- n_rhs / n
  lift <- confidence / rhs_support
  # A perfect rule has no observed violations, so conviction is Inf.
  conviction <- if (confidence == 1) {
    Inf
  } else {
    (1 - rhs_support) / (1 - confidence)
  }

  data.frame(
    lhs = paste(lhs, collapse = ", "),
    rhs = paste(rhs, collapse = ", "),
    lhs_count = n_lhs,
    rhs_count = n_rhs,
    both_count = n_both,
    support = support,
    confidence = confidence,
    coverage = lhs_coverage,
    lift = lift,
    conviction = conviction
  )
}

# Worked example 1: common but not informative.
rule1 <- calculate_rule(
  baskets,
  lhs = c("laptop", "mouse"),
  rhs = "keyboard"
)
print(rule1)

# Stop if the manual implementation no longer matches the handout.
stopifnot(
  isTRUE(all.equal(rule1$support, 0.40)),
  isTRUE(all.equal(rule1$confidence, 0.80)),
  isTRUE(all.equal(rule1$lift, 1.00)),
  isTRUE(all.equal(rule1$conviction, 1.00))
)

# Worked example 2: useful positive association.
rule2 <- calculate_rule(baskets, lhs = "mouse", rhs = "mousepad")
print(rule2)
stopifnot(
  isTRUE(all.equal(round(rule2$support, 3), 0.300)),
  isTRUE(all.equal(round(rule2$confidence, 3), 0.429)),
  isTRUE(all.equal(round(rule2$lift, 3), 1.429)),
  isTRUE(all.equal(round(rule2$conviction, 3), 1.225))
)

# Practice check from the handout.
rule3 <- calculate_rule(baskets, lhs = "keyboard", rhs = "laptop")
print(rule3)
stopifnot(
  isTRUE(all.equal(rule3$support, 0.60)),
  isTRUE(all.equal(rule3$confidence, 0.75)),
  isTRUE(all.equal(round(rule3$lift, 3), 1.071))
)

# ------------------------------------------------------------
# 4. Find frequent itemsets with Apriori
# ------------------------------------------------------------

# A support of 0.20 means at least 2 of 10 transactions.
frequent_sets <- apriori(
  transactions,
  parameter = list(
    supp = 0.20,
    target = "frequent itemsets"
  )
)

cat("\nFrequent itemsets:\n")
inspect(head(sort(frequent_sets, by = "support", decreasing = TRUE), 15))

# ------------------------------------------------------------
# 5. Generate and rank association rules
# ------------------------------------------------------------

rules <- apriori(
  transactions,
  parameter = list(
    supp = 0.20,  # Complete itemset appears in at least 2 baskets.
    conf = 0.50,  # Rule is correct in at least half of LHS baskets.
    minlen = 2    # Require an antecedent and a consequent.
  )
)

ranked_rules <- sort(rules, by = "lift", decreasing = TRUE)
cat("\nTop rules by lift:\n")
inspect(head(ranked_rules, 10))

# ------------------------------------------------------------
# 6. Filter rules by a specific question
# ------------------------------------------------------------

# Question: What basket contents lead specifically from mouse to mousepad?
# Adding size(lhs) == 1 prevents rules with extra antecedent items.
mousepad_rules <- subset(
  rules,
  subset = lhs %in% "mouse" &
    rhs %in% "mousepad" &
    size(lhs) == 1
)

cat("\nExact rule {mouse} -> {mousepad}:\n")
inspect(mousepad_rules)

# Question: Which rules recommend mouse?
mouse_rhs_rules <- subset(
  rules,
  subset = rhs %in% "mouse"
)
inspect(head(sort(mouse_rhs_rules, by = "lift", decreasing = TRUE), 10))

# ------------------------------------------------------------
# 7. Compare thresholds
# ------------------------------------------------------------

# Lower support finds more patterns because each itemset may occur less often.
rules_low_support <- apriori(
  transactions,
  parameter = list(supp = 0.10, conf = 0.50, minlen = 2)
)

# Higher confidence retains only rules that fire correctly more often.
rules_high_confidence <- apriori(
  transactions,
  parameter = list(supp = 0.20, conf = 0.80, minlen = 2)
)

cat("\nRule counts under different thresholds:\n")
print(data.frame(
  scenario = c("Baseline", "Lower support", "Higher confidence"),
  minimum_support = c(0.20, 0.10, 0.20),
  minimum_confidence = c(0.50, 0.50, 0.80),
  rule_count = c(
    length(rules),
    length(rules_low_support),
    length(rules_high_confidence)
  )
))

# ------------------------------------------------------------
# 8. Optional visualization
# ------------------------------------------------------------

# arulesViz builds on ggplot2 and helps compare many rules at once.
# Install it only once if the visualization section is needed:
# install.packages("arulesViz")

if (requireNamespace("arulesViz", quietly = TRUE)) {
  library(arulesViz)

  # Each point is a rule; look for useful lift with practical support.
  plot(
    ranked_rules,
    method = "scatterplot",
    measure = c("support", "confidence"),
    shading = "lift",
    main = "ARM rules: support, confidence, and lift"
  )
} else {
  message(
    "arulesViz is not installed; install.packages('arulesViz') ",
    "to draw the optional rule scatterplot."
  )
}

cat("\nARM analysis complete. Hand calculations were verified.\n")
