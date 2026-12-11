# figsync tutorial: two toy figures for the demo deck, made from simulated data.
#
# Run on the server from the folder that holds figures/ (the same folder figsync uses):
#   cd /flyhostel_data/analysis/scripts
#   Rscript /path/to/make_demo_figures.R            # first version of the figures
#   Rscript /path/to/make_demo_figures.R v2         # "new data": figsync update picks the change up
#
# It writes, under figures/figsync_demo/:
#   sleep_by_zt.svg + .rds      line plot, resizable (figsync redraws it from the .rds at the size of its box)
#   sleep_by_zt_svgonly.svg     the same plot without an .rds: figsync can only scale it, so its text scales too
#   sleep_amount.svg + .rds     boxplot with "n = x" labels (to try figsync set -TextScale)
suppressPackageStartupMessages({library(data.table); library(ggplot2); library(ggprism)})
# the svg files get the same look figsync gives the .rds (theme_set() is not saved in an .rds; figsync sets theme_prism)
theme_set(theme_prism(base_size = 12) + theme(text = element_text(face = "plain"), axis.title = element_text(face = "plain"),
                                              plot.title = element_text(face = "plain")))

version <- commandArgs(trailingOnly = TRUE)[1]
if (is.na(version)) version <- "v1"
set.seed(if (version == "v1") 1 else 2)
out <- "figures/figsync_demo"
dir.create(out, recursive = TRUE, showWarnings = FALSE)

# ---- 1. fraction of flies asleep across the day, by group size ----
zt <- seq(0, 23.5, by = 0.5)
groups <- c(1, 6, 12)
d <- CJ(group = groups, zt = zt, fly = 1:10)
d[, p := plogis(-1 + 2.2 * cos(2 * pi * (zt - 18) / 24) + 0.04 * group + (zt >= 12) * 0.6)]
d[, asleep := rbinom(.N, 20, p) / 20]
s <- d[, .(mean = mean(asleep), se = sd(asleep) / sqrt(.N)), by = .(group, zt)]
s[, group_label := factor(paste(group, ifelse(group == 1, "fly", "flies")), levels = paste(groups, c("fly", "flies", "flies")))]

gg_zt <- ggplot(s, aes(zt, mean, colour = group_label, fill = group_label)) +
  annotate("rect", xmin = 12, xmax = 24, ymin = -Inf, ymax = Inf, fill = "grey85") +
  geom_ribbon(aes(ymin = mean - se, ymax = mean + se), colour = NA, alpha = 0.25) +
  geom_line(linewidth = 0.8) +
  scale_x_continuous("ZT (h)", breaks = seq(0, 24, 6), limits = c(0, 24), expand = c(0, 0)) +
  scale_y_continuous("Fraction asleep", limits = c(0, 1)) +
  scale_colour_manual(NULL, values = c("#1b9e77", "#d95f02", "#7570b3"), aesthetics = c("colour", "fill")) +
  labs(title = paste("Simulated data,", version))

ggsave(file.path(out, "sleep_by_zt.svg"), gg_zt, width = 160, height = 80, units = "mm")
saveRDS(gg_zt, file.path(out, "sleep_by_zt.rds"))
ggsave(file.path(out, "sleep_by_zt_svgonly.svg"), gg_zt, width = 160, height = 80, units = "mm")

# ---- 2. total sleep per fly, with "n = x" labels ----
a <- d[, .(sleep_h = sum(asleep) * 0.5), by = .(group, fly)]
a[, group_label := factor(paste(group, ifelse(group == 1, "fly", "flies")), levels = levels(s$group_label))]
# labels are computed into the data (not with a function inside aes()), so the .rds redraws on its own
n_lab <- a[, .(label = paste("n =", .N)), by = group_label][, y := max(a$sleep_h) + 0.3]

gg_amount <- ggplot(a, aes(group_label, sleep_h, fill = group_label)) +
  geom_boxplot(outlier.shape = NA, alpha = 0.6, width = 0.6) +
  geom_jitter(width = 0.12, size = 1.2) +
  geom_text(data = n_lab, aes(group_label, y, label = label), size = 3, inherit.aes = FALSE) +
  scale_fill_manual(values = c("#1b9e77", "#d95f02", "#7570b3"), guide = "none") +
  labs(x = NULL, y = "Sleep (h / day)")

ggsave(file.path(out, "sleep_amount.svg"), gg_amount, width = 80, height = 80, units = "mm")
saveRDS(gg_amount, file.path(out, "sleep_amount.rds"))

cat("Wrote", version, "figures to", normalizePath(out), "\n")
