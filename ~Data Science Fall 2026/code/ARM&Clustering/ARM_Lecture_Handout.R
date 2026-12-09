# Association Rule Mining | Fall 2026 lecture companion

# One transaction is one basket. Repeated items do not create extra occurrences.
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

contains <- function(basket, items) {
  all(items %in% basket)
}

# This function mirrors the paper count table.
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
  n_both <- sum(vapply(data, contains, logical(1), items = c(lhs, rhs)))

  if (n_lhs == 0L || n_rhs == 0L) {
    stop("Both sides of the rule must occur in the data.")
  }

  confidence <- n_both / n_lhs
  baseline <- n_rhs / n

  data.frame(
    lhs = paste(lhs, collapse = ", "),
    rhs = paste(rhs, collapse = ", "),
    total = n,
    lhs_count = n_lhs,
    rhs_count = n_rhs,
    both_count = n_both,
    support = n_both / n,
    confidence = confidence,
    baseline = baseline,
    coverage = n_lhs / n,
    lift = confidence / baseline
  )
}

mouse_rule <- calculate_rule(baskets, lhs = "mouse", rhs = "mousepad")
keyboard_rule_by_hand <- calculate_rule(
  baskets,
  lhs = c("laptop", "mouse"),
  rhs = "keyboard"
)

cat("\n1. Match the paper counts\n")
print(mouse_rule)
print(keyboard_rule_by_hand)

stopifnot(
  mouse_rule$total == 10L,
  mouse_rule$lhs_count == 7L,
  mouse_rule$rhs_count == 3L,
  mouse_rule$both_count == 3L,
  isTRUE(all.equal(mouse_rule$confidence, 3 / 7)),
  isTRUE(all.equal(mouse_rule$lift, 10 / 7))
)
stopifnot(
  keyboard_rule_by_hand$both_count == 4L,
  keyboard_rule_by_hand$support == 0.40,
  keyboard_rule_by_hand$confidence == 0.80,
  keyboard_rule_by_hand$lift == 1.00
)

if (!requireNamespace("arules", quietly = TRUE)) {
  stop(
    "Package 'arules' is required for pages 4-5. ",
    "Run install.packages('arules') and rerun this script."
  )
}

library(arules)

transactions <- as(baskets, "transactions")

mine_rules <- function(min_support, min_confidence) {
  suppressWarnings(apriori(
    transactions,
    parameter = list(
      supp = min_support,
      conf = min_confidence,
      minlen = 2
    ),
    control = list(verbose = FALSE)
  ))
}

find_mousepad_rule <- function(rules) {
  subset(
    rules,
    subset = lhs %in% "mouse" &
      rhs %in% "mousepad" &
      size(lhs) == 1
  )
}

cat("\n2. Prune at 20% support\n")
itemsets_20 <- apriori(
  transactions,
  parameter = list(supp = 0.20, target = "frequent itemsets"),
  control = list(verbose = FALSE)
)
cat("Frequent itemsets:", length(itemsets_20), "\n")
cat("Items that fail the 20% cutoff: webcam, headset\n")

cat("\n3. Match the mined keyboard rule to the hand calculation\n")
rules_20_50 <- mine_rules(0.20, 0.50)
mined_keyboard_rule <- subset(
  rules_20_50,
  subset = lhs %in% "laptop" &
    lhs %in% "mouse" &
    rhs %in% "keyboard" &
    size(lhs) == 2
)
metrics <- quality(mined_keyboard_rule)
stopifnot(
  length(mined_keyboard_rule) == 1L,
  metrics$count == keyboard_rule_by_hand$both_count,
  metrics$support == keyboard_rule_by_hand$support,
  metrics$confidence == keyboard_rule_by_hand$confidence,
  metrics$coverage == keyboard_rule_by_hand$coverage,
  metrics$lift == keyboard_rule_by_hand$lift
)
inspect(mined_keyboard_rule)

cat("\n4. Change confidence only\n")
rules_20_40 <- mine_rules(0.20, 0.40)
mousepad_at_threshold <- c(
  "50% confidence" = length(find_mousepad_rule(rules_20_50)),
  "40% confidence" = length(find_mousepad_rule(rules_20_40))
)
print(mousepad_at_threshold)
stopifnot(identical(unname(mousepad_at_threshold), c(0L, 1L)))

cat("\n5. Change support only\n")
rules_10_50 <- mine_rules(0.10, 0.50)
threshold_results <- data.frame(
  scenario = c("20% support / 50% confidence",
               "10% support / 50% confidence"),
  rule_count = c(length(rules_20_50), length(rules_10_50))
)
print(threshold_results, row.names = FALSE)

cat("\nInterpretation reminder: inspect rule counts, support and lift together.\n")
cat("The hand calculations and mined outputs agree.\n")
