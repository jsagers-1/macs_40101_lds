## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
# load in necessary libaries
library(statnet)
library(igraph)
library(intergraph)
library(network)
library(readxl)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#load in marriage matrix
lds_data <- read_excel("lds_wives_adj_mat_FINAL.xlsx")


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#check the data type
class(lds_data)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#remove the name column, create row names, and fill in blank cells
lds_mat <- as.matrix(lds_data[, -1])    
rownames(lds_mat) <- lds_data[[1]]    
lds_mat[is.na(lds_mat)] <- 0            


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# assign row and column names
rownames(lds_mat) <- 1:nrow(lds_mat)
colnames(lds_mat) <- 1:ncol(lds_mat)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#load in node and edge attribute files respectively
lds_attributes <- read_excel("lds_node_attributes.xlsx")
lds_edge <- read_excel("lds_edge_attributes.xlsx")


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#check node attributes
lds_attributes


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#check edge attributes
lds_edge


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#convert into an igraph object
lds_igraph <- graph_from_adjacency_matrix(adjmatrix = lds_mat, 
                                                 mode = "undirected")


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#inspect
lds_igraph


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#number of nodes
vcount(lds_igraph)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#number of edges
ecount(lds_igraph)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#add in node attributes
lds_igraph <- set_vertex_attr(graph = lds_igraph, 
                                     name = "name",
                                     value = lds_attributes$name)

lds_igraph <- set_vertex_attr(graph = lds_igraph, 
                                     name = "gender",
                                     value = lds_attributes$gender)

lds_igraph <- set_vertex_attr(graph = lds_igraph, 
                                     name = "prophet",
                                     value = lds_attributes$prophet)

lds_igraph <- set_vertex_attr(graph = lds_igraph, 
                                     name = "first_presidency",
                                     value = lds_attributes$first_presidency)

lds_igraph <- set_vertex_attr(graph = lds_igraph,
                              name = "birth_year",
                              value = lds_attributes$birth_year)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# find the igraph edge that matches each row (husband_id -- wife_id)
eids <- get_edge_ids(lds_igraph,
                     vp = c(rbind(lds_edge$husband_id, lds_edge$wife_id)))

# add in edge attribute
stopifnot(all(eids > 0), !anyDuplicated(eids), length(eids) == ecount(lds_igraph))

lds_igraph <- set_edge_attr(graph = lds_igraph,
                            name = "marriage_year",
                            index = eids,
                            value = lds_edge$marriage_year)

lds_igraph <- set_edge_attr(graph = lds_igraph,
                            name = "wife_age",
                            index = eids,
                            value = lds_edge$wife_age)

lds_igraph <- set_edge_attr(graph = lds_igraph,
                            name = "husband_age",
                            index = eids,
                            value = lds_edge$husband_age)

lds_igraph <- set_edge_attr(graph = lds_igraph,
                            name = "wife_marriage_no",
                            index = eids,
                            value = lds_edge$wife_marriage_no)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
edge_density(lds_igraph, loops = FALSE)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#let's run some CUG tests to help decipher a baseline.
# set the reproducible seed to my birthday
set.seed(19)

#ensure it's the matrix not igraph class
cug_density <- cug.test(dat = lds_mat, FUN = "gden", cmode = "size")
cug_density

#plot the histogram amid our network
plot(cug_density)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#Let's look at Joseph Smith and Brigham Young
lds_degrees <- igraph::degree(lds_igraph, mode = "all", loops = FALSE)
lds_degrees[1]


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# Let's select the first one for fun too
lds_degrees[2]


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#let's look at all
igraph::degree(lds_igraph, mode = 'all')


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# degree distribution
lds_deg <- igraph::degree(lds_igraph, mode = "all", loops = FALSE)

table(lds_deg)      

#proportions in a tabular format
prop.table(table(lds_deg))    


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# average degree with a custom function
avg_degree <- function(g) {
  mean(igraph::degree(g, mode = "all", loops = FALSE))
}

avg_degree(lds_igraph)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
gender <- V(lds_igraph)$gender

#assign female to one
is_wife <- gender == "1"    

par(mfrow = c(1, 2))
hist(lds_deg[!is_wife], col = "blue", border = "white",
     breaks = seq(-0.5, max(lds_deg) + 0.5, 1),
     xlab = "Degree", main = "Husbands")
hist(lds_deg[is_wife], col = "darkred", border = "white",
     breaks = seq(-0.5, max(lds_deg) + 0.5, 1),
     xlab = "Degree", main = "Wives")
par(mfrow = c(1, 1))


## --------------------------------------------------------------------------------------------------------------------------------------------------------
igraph::diameter(lds_igraph, directed = FALSE, unconnected = TRUE, weights = NULL)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#average path length among only ones that reach
d <- distances(lds_igraph)
dl <- d[lower.tri(d)]
mean(dl[is.finite(dl)])  


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#Let's examine the distance between Joseph Smith and Brigham Young because they are both prominent prophets
igraph::distances(lds_igraph, v =1, to = 2)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
d <- degree(lds_igraph)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#sort to see the most 'central' node
sort(degree(lds_igraph), decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
dn <- igraph::degree(lds_igraph, normalized = TRUE)
sort(dn, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#create a table to display my scores
d_compare <- data.frame(d, dn)
show(d_compare)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
b <- igraph::betweenness(lds_igraph)
sort(b, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
# normalize
bn <- igraph::betweenness(lds_igraph, normalized = TRUE)
sort(bn, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#show the table with the calculation and its normalizaiton
between <- data.frame(b, bn)
show(between)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
c <- igraph::closeness(lds_igraph)
sort(c, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
# normalize the closeness measure
cn <- igraph::closeness(lds_igraph, normalized = TRUE)
sort(cn, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#create a table to display my scores
close_compare <- data.frame(c, cn)
show(close_compare)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
eig <- igraph::eigen_centrality(lds_igraph)$vector
sort(eig, decreasing = TRUE)


## ----message=FALSE, warning=FALSE, results = 'hide'------------------------------------------------------------------------------------------------------
#show eigen table
eigen <- data.frame(eig)
show(eigen)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
all_centr <- data.frame(dn, cn, bn, eig)
plot(all_centr)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
cor(all_centr)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
ranks <- sapply(all_centr, function(x) rank(-x, ties.method = "min"))
rownames(ranks) <- rownames(all_centr)

ranks[order(ranks[, "bn"]), ]


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#how much is each measure dominated by one node
data.frame(
  measure = c("degree", "closeness", "betweenness", "eigenvector"),
  centralization = c(igraph::centr_degree(lds_igraph)$centralization,
                     igraph::centr_clo(lds_igraph)$centralization,
                     igraph::centr_betw(lds_igraph)$centralization,
                     igraph::centr_eigen(lds_igraph)$centralization))


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#nondirected
assortativity(lds_igraph,
              values = V(lds_igraph)$birth_year,
              directed = FALSE)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
#age assortativity
birth_decade <- floor(V(lds_igraph)$birth_year / 10) * 10

assortativity_nominal(lds_igraph,
                      types = as.integer(factor(birth_decade)),
                      directed = FALSE)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
assortativity_degree(lds_igraph, directed = FALSE)


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# assign status labels using three tiers
men_idx <- which(V(lds_igraph)$gender == 0)

status <- ifelse(V(lds_igraph)$prophet[men_idx] == 1, "Prophet",
          ifelse(V(lds_igraph)$first_presidency[men_idx] == 1, "First Presidency", "Apostle"))

men_df <- data.frame(
  name   = V(lds_igraph)$name[men_idx],
  status = factor(status, levels = c("Prophet", "First Presidency", "Apostle")),
  # number of wives
  wives  = degree(lds_igraph, v = men_idx),
  # average degree of each wife
  avg_wife_degree = knn(lds_igraph, vids = men_idx)$knn
)

men_df$connected_wives <- sapply(men_idx, function(v) {
  sum(degree(lds_igraph, v = neighbors(lds_igraph, v)) >= 2)
})
men_df$share_connected <- men_df$connected_wives / men_df$wives

men_df[order(men_df$status, -men_df$wives), ]


## --------------------------------------------------------------------------------------------------------------------------------------------------------
# group summaries
aggregate(cbind(avg_wife_degree, connected_wives, share_connected) ~ status,
          data = men_df, FUN = mean)

# permutation test on the share of wives who were also married to another leader
set.seed(19)
obs_diff2 <- with(men_df, mean(share_connected[status == "Prophet"]) -
                          mean(share_connected[status != "Prophet"]))

perm_diff2 <- replicate(5000, {
  s <- sample(men_df$status)
  mean(men_df$share_connected[s == "Prophet"]) - mean(men_df$share_connected[s != "Prophet"])
})

obs_diff2
mean(perm_diff2 >= obs_diff2)   # p-value

boxplot(share_connected ~ status, data = men_df, col = c("goldenrod", "steelblue", "grey80"),
        main = "Share of Wives Also Married to Another Leader, by Status",
        ylab = "Share of wives with 2+ husbands in network")
stripchart(share_connected ~ status, data = men_df, vertical = TRUE, add = TRUE,
           pch = 19, method = "jitter")


## ----fig.width = 15, fig.height = 12---------------------------------------------------------------------------------------------------------------------
#start with the most basic visualization
plot(lds_igraph)


## ----fig.width = 15, fig.height = 12---------------------------------------------------------------------------------------------------------------------
#initial view without labels
#set seed as my birthday
set.seed(19)
lds_layout <- layout_with_fr(lds_igraph, niter = 3000)

is_man <- V(lds_igraph)$gender == 0

node_colors <- ifelse(is_man, "steelblue", "pink")
node_sizes  <- 1.2 + sqrt(degree(lds_igraph)) * 1.3

par(mar = c(0, 0, 2, 0))
plot(lds_igraph,
     layout = lds_layout,
     margin = -0.05,
     # nodes
     vertex.size = node_sizes,
     vertex.color = node_colors,
     vertex.frame.color = "grey30",
     # edges
     edge.color = "#080808",
     edge.width = 0.7,
     edge.curved = 0.1,
     # no name labels
     vertex.label = NA,
     main = "LDS Polygamist Marriages (among the Ecclesiastical Elite in 1847)\n(Fruchterman-Reingold Layout)")

#attribute legend
legend("bottomleft",
       legend = c("Men", "Women"),
       pt.bg = c("steelblue", "pink"),
       pch = 21, pt.cex = c(2.5, 1.5), cex = 1.3, bty = "n")


## ----fig.width = 15, fig.height = 12---------------------------------------------------------------------------------------------------------------------
#set seed
set.seed(19)
g <- lds_igraph

is_man     <- V(g)$gender == 0
is_prophet <- V(g)$prophet == 1
is_fp      <- V(g)$first_presidency == 1 & !is_prophet

# man on earliest marriage edge
el      <- ends(g, E(g), names = FALSE)
husband <- ifelse(is_man[el[, 1]], el[, 1], el[, 2])
wife    <- ifelse(is_man[el[, 1]], el[, 2], el[, 1])
mno     <- E(g)$wife_marriage_no
mno[is.na(mno)] <- 99
home <- tapply(seq_along(wife), wife, function(ix) husband[ix][which.min(mno[ix])])

# place men in a specific order
men_order <- c("John Taylor", "Wilford Woodruff", "Willard Richards", "Brigham Young",
               "Joseph Smith", "Heber C. Kimball", "Orson Hyde", "Amasa Lyman",
               "Ezra T. Benson", "George A. Smith", "Parley P. Pratt", "Orson Pratt",
               "Lyman Wight")
men_ids <- match(men_order, V(g)$name)
men_ids <- c(men_ids[!is.na(men_ids)], setdiff(which(is_man), men_ids)) 

# Block the wive's nodes under the husband's nodes
s      <- 1      
gap    <- 2      
min_w  <- 7      #
lay    <- matrix(NA_real_, vcount(g), 2)
x_left <- 0
for (m in men_ids) {
  w_ids <- as.integer(names(home)[home == m])
  n     <- length(w_ids)
  ncol  <- max(3, ceiling(sqrt(n * 1.6)))
  width <- max(ncol * s, min_w)
  pad   <- (width - ncol * s) / 2
  if (n > 0) {
    k <- seq_len(n) - 1
    lay[w_ids, 1] <- x_left + pad + (k %% ncol + 0.5) * s
    lay[w_ids, 2] <- -(k %/% ncol) * s
  }
  lay[m, 1] <- x_left + width / 2
  lay[m, 2] <- if (is_prophet[m]) 9 else if (is_fp[m]) 6.5 else 4
  x_left <- x_left + width + gap
}

# normalize coordinates
half_x <- diff(range(lay[, 1])) / 2
mid_x  <- mean(range(lay[, 1]))
lay[, 1] <- (lay[, 1] - mid_x) / half_x
min_y  <- min(lay[, 2]); span_y <- diff(range(lay[, 2]))
lay[, 2] <- (lay[, 2] - min_y) / span_y * 2 - 1
s_norm <- s / half_x                         # wife spacing in plot units

# adjust sizing
wife_size <- 0.42 * s_norm * 200
men_size  <- wife_size * 1.4 + sqrt(degree(g)) * wife_size * 0.35
node_sizes <- ifelse(is_man, men_size, wife_size)

role <- ifelse(is_prophet, "Prophet",
        ifelse(is_fp, "First Presidency",
        ifelse(is_man, "Apostle", "Wife")))
role_palette <- c("Prophet" = "goldenrod", "First Presidency" = "steelblue",
                  "Apostle" = "#7B5EA7", "Wife" = "pink")

# include whtie outlined text
halo_text <- function(x, y, labels, cex = 1, font = 1, r = 0.003, n = 16) {
  for (a in seq(0, 2 * pi, length.out = n + 1)[-1])
    text(x + r * cos(a), y + r * 3 * sin(a), labels, cex = cex, font = font, col = "white", family = "sans")
  text(x, y, labels, cex = cex, font = font, col = "black", family = "sans")
}

par(mar = c(0, 0, 2, 0))
plot(g,
     layout = lay, rescale = FALSE, asp = 0,
     xlim = c(-1.16, 1.02), ylim = c(-1.05, 1.12),
     vertex.size = node_sizes,
     vertex.color = unname(role_palette[role]),
     vertex.frame.color = "grey30",
     vertex.label = NA,
     edge.color = adjustcolor("grey20", alpha.f = 0.45),
     edge.width = 0.7,
     edge.curved = 0,
     main = "LDS Polygamist Marriages by Hierarchical Rank (1847 Elite)")

# men's names above their nodes
halo_text(lay[is_man, 1], lay[is_man, 2] + 0.09, V(g)$name[is_man], cex = 1, font = 2)

# row labels on the left
text(-1.16, c(1, (6.5 - min_y) / span_y * 2 - 1, (4 - min_y) / span_y * 2 - 1),
     c("Prophets", "First Presidency", "Apostles"),
     adj = 0, font = 3, cex = 1, col = "grey35", family = "sans")
text(-1.16, -0.2, "Wives", adj = 0, font = 3, cex = 1, col = "grey35", family = "sans")

legend("topright", bty = "n", cex = 1.1,
       legend = names(role_palette), pt.bg = role_palette,
       pch = 21, pt.cex = c(2.2, 2.2, 2.2, 1.4))


## ----fig.width = 15, fig.height = 12---------------------------------------------------------------------------------------------------------------------
##add in labels to the visualizationn
set.seed(19)
lds_layout <- layout_with_fr(lds_igraph, niter = 3000)

# rescale the layout ourselves so we know where each node sits on the plot
lay <- norm_coords(lds_layout, xmin = -1, xmax = 1, ymin = -1, ymax = 1)

is_man    <- V(lds_igraph)$gender == 0
is_bridge <- degree(lds_igraph) >= 2 & !is_man

node_colors <- ifelse(is_man, "steelblue", "pink")
node_sizes  <- 1.2 + sqrt(degree(lds_igraph)) * 1.3

# helper: text with a white outline (halo)
halo_text <- function(x, y, labels, cex = 1, font = 1, col = "black",
                      halo = "white", r = 0.006, n = 16) {
  angles <- seq(0, 2 * pi, length.out = n + 1)[-1]
  for (a in angles) {
    text(x + r * cos(a), y + r * sin(a), labels,
         cex = cex, font = font, col = halo, family = "sans")
  }
  text(x, y, labels, cex = cex, font = font, col = col, family = "sans")
}

# edge colors by the wife's marriage number
marriage_palette <- c("1" = "grey60",    # first marriage
                      "2" = "purple",   # second marriage
                      "3" = "#B22222")   # third marriage
marriage_no <- E(lds_igraph)$wife_marriage_no
edge_colors <- unname(marriage_palette[as.character(marriage_no)])
edge_widths <- ifelse(marriage_no == 1, 1, 2.5)   # thicker lines for remarriages, matches the legend

par(mar = c(0, 0, 2, 0))
plot(lds_igraph,
     layout = lay,
     rescale = FALSE,
     xlim = c(-1.05, 1.05), ylim = c(-1.05, 1.05),
     # nodes
     vertex.size = node_sizes,
     vertex.color = node_colors,
     vertex.frame.color = "grey30",
     # edges
     edge.color = edge_colors,
     edge.width = edge_widths,
     edge.curved = 0.2,
     # labels drawn separately below
     vertex.label = NA,
     main = "LDS Plural Marriages (limited to the Ecclesiastical Elite in 1847)\n(Fruchterman-Reingold Layout)")

# ---- women married to 2+ leaders: regular weight, just above their node
halo_text(lay[is_bridge, 1], lay[is_bridge, 2] + 0.03,
          V(lds_igraph)$name[is_bridge], cex = 0.8, font = 1)

# ---- men: bold, centered on their node, drawn last so they sit on top
halo_text(lay[is_man, 1], lay[is_man, 2],
          V(lds_igraph)$name[is_man], cex = 1, font = 2, r = 0.008)

#attribute legend
legend("bottomleft",
       legend = c("Men", "Women"),
       pt.bg = c("steelblue", "pink"),
       pch = 21, pt.cex = c(2.5, 1.5), cex = 1.3, bty = "n")

# edge legend
legend("bottomright",
       legend = c("1st marriage", "2nd marriage", "3rd marriage"),
       col = marriage_palette,
       lwd = c(1, 2.5, 2.5), cex = 1.2, bty = "n",
       title = "Wife's marriage number")  

