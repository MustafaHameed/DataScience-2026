# Clustering | Fall 2026 lecture companion

# The same conceptual data appear in the handout. Each row is one customer.
customers <- data.frame(
  customer = paste0("C", seq_len(15)),
  weekly_visits = c(
    1, 2, 1, 2, 3,
    4, 5, 5, 4, 6,
    1, 2, 2, 1, 3
  ),
  average_spend = c(
    12, 18, 10, 22, 16,
    105, 118, 110, 98, 125,
    210, 225, 205, 195, 230
  )
)
rownames(customers) <- customers$customer
features <- customers[c("weekly_visits", "average_spend")]

if (nrow(features) != 15L || anyNA(features)) {
  stop("The teaching example must contain 15 complete customer rows.")
}

# Standardization gives each feature a comparable role in Euclidean distance.
scaled_features <- scale(features)

average_silhouette <- function(data, clustering) {
  distances <- as.matrix(dist(data))
  assignments <- as.integer(clustering)
  cluster_ids <- unique(assignments)
  scores <- numeric(length(assignments))

  for (i in seq_along(assignments)) {
    own <- assignments == assignments[i]
    own[i] <- FALSE

    if (!any(own)) {
      scores[i] <- 0
      next
    }

    a <- mean(distances[i, own])
    other_means <- vapply(
      setdiff(cluster_ids, assignments[i]),
      function(cluster_id) mean(distances[i, assignments == cluster_id]),
      numeric(1)
    )
    b <- min(other_means)
    scores[i] <- (b - a) / max(a, b)
  }

  mean(scores)
}

fit_kmeans <- function(k) {
  set.seed(2026)
  kmeans(scaled_features, centers = k, nstart = 25)
}

cat("\n1. Compare candidate values of k\n")
models <- lapply(2:4, fit_kmeans)
diagnostics <- data.frame(
  k = 2:4,
  within_cluster_compactness = vapply(
    models, function(model) model$tot.withinss, numeric(1)
  ),
  average_silhouette = vapply(
    models,
    function(model) average_silhouette(scaled_features, model$cluster),
    numeric(1)
  )
)
print(diagnostics, row.names = FALSE)

cat("\n2. Select k = 3 for this visible teaching example\n")
model <- models[[2]]
customers$cluster <- factor(model$cluster)
cluster_profile <- aggregate(
  customers[c("weekly_visits", "average_spend")],
  by = list(cluster = customers$cluster),
  FUN = mean
)
cluster_profile$size <- table(customers$cluster)
print(cluster_profile, row.names = FALSE)

cat("\n3. Show assignments without treating numbers as semantic labels\n")
print(customers[c("customer", "weekly_visits", "average_spend", "cluster")],
      row.names = FALSE)

cat("\n4. Compare with hierarchical clustering\n")
hierarchical <- hclust(dist(scaled_features), method = "average")
hierarchical_groups <- cutree(hierarchical, k = 3)
print(table(kmeans = model$cluster, hierarchical = hierarchical_groups))
plot(
  hierarchical,
  labels = customers$customer,
  main = "Hierarchical clustering at three groups",
  xlab = "",
  sub = ""
)

cat("\n5. Compare the chosen scaled model with raw-unit k-means\n")
set.seed(2026)
raw_model <- kmeans(features, centers = 3, nstart = 25)
cat("Agreement between raw and standardized partitions:\n")
print(table(standardized = model$cluster, raw_units = raw_model$cluster))

cat("\nInterpretation reminder:\n")
cat("Use diagnostics, stability, profiles, domain meaning, and purpose together.\n")
