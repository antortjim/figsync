# Render figures at the exact size of their box on a slide, so their text keeps its point size (used by figsync.ps1 on
# the laptop, which reads the boxes from the PowerPoint file and swaps the images in).
#
# Usage (from scripts/):
#   Rscript tools/slide_figure.R check  <jobs.tsv>            prints, for every job, the source used and its mtime
#   Rscript tools/slide_figure.R render <jobs.tsv> <out_dir>   writes <out_dir>/<id>.png and <out_dir>/results.tsv
# jobs.tsv columns: id, figure (path under figures/ without extension, e.g. synchrony_wt/coupling_lag0),
#   width_mm, height_mm, font (pt; NA = keep the figure's own sizes), dpi, trim_top (fraction of the image cut from the
#   top, svg/png only; 0 = none), theme (optional, for .rds: the figure scripts set their theme with theme_set(), which
#   is not saved in the .rds. prism = theme_prism() with plain text, as paper/setup.R FIGURE_THEME (default);
#   prism_bold = theme_prism() as is (bold titles); none = ggplot's default)
# Source, first found: figures/<figure>.rds, figures/<figure>.svg.rds (ggplot/patchwork: re-rendered at the box size, so
# text keeps its size), else figures/<figure>.svg, else .png (only scaled to fit the box: text scales with it).
# To make a figure fully resizable, save its ggplot next to it: saveRDS(gg, "figures/<topic>/<name>.rds")
suppressPackageStartupMessages({library(data.table); library(ggplot2); library(patchwork); library(ggprism)})
invisible(requireNamespace("ggtext", quietly = TRUE))  # element_markdown in saved themes
args <- commandArgs(trailingOnly = TRUE)
mode <- args[1]; jobs <- fread(args[2], colClasses = list(character = c("id", "figure")))
FIG <- "figures"
if (mode == "render") dir.create(args[3], recursive = TRUE, showWarnings = FALSE)
if (!"theme" %in% names(jobs)) jobs[, theme := "prism"]
jobs[is.na(theme) | theme == "", theme := "prism"]
HAS_GGTEXT <- requireNamespace("ggtext", quietly = TRUE)
# strip labels and titles as markdown (e.g. <i>tim</i>), as paper/setup.R FIGURE_THEME draws them
md_text <- function(size, face = NULL) if (HAS_GGTEXT) ggtext::element_markdown(size = size, face = face) else element_text(size = size, face = face)
set_font <- function(gg, size) {  # force one size on every text element (the plot's own sizes included)
  el <- element_text(size = size); md <- md_text(size)
  th <- theme(text = el, axis.text = el, axis.title = el, strip.text = md, strip.text.x = md, strip.text.y = md, legend.text = el, legend.title = el,
              plot.title = md, plot.subtitle = el, plot.caption = el)
  tryCatch(gg & th, error = function(e) gg & theme(text = el))
}

find_source <- function(figure) {
  for (ext in c(".rds", ".svg.rds", ".svg", ".png")) {
    f <- file.path(FIG, paste0(figure, ext))
    if (file.exists(f)) return(list(path = f, kind = if (grepl("rds$", ext)) "rds" else sub(".", "", ext, fixed = TRUE)))
  }
  list(path = NA_character_, kind = "missing")
}
find_raster <- function(figure) {
  for (ext in c(".svg", ".png")) { f <- file.path(FIG, paste0(figure, ext)); if (file.exists(f)) return(list(path = f, kind = sub(".", "", ext, fixed = TRUE))) }
  NULL
}
svg_size_pt <- function(path) {  # natural size of an svg (svglite writes width='..pt')
  head <- paste(readLines(path, n = 5, warn = FALSE), collapse = " ")
  num <- function(a) { m <- regmatches(head, regexpr(paste0(a, "=[\"']([0-9.]+)(pt|px|mm)?"), head))
    v <- as.numeric(gsub("[^0-9.]", "", sub(".*=", "", m))); if (grepl("mm", m)) v * 72 / 25.4 else v }
  c(num("width"), num("height"))
}

res <- list()
for (i in seq_len(nrow(jobs))) {
  j <- jobs[i]; src <- find_source(j$figure)
  row <- data.table(id = j$id, figure = j$figure, kind = src$kind, source = src$path,
                    mtime = if (is.na(src$path)) NA_character_ else format(file.mtime(src$path), "%Y-%m-%dT%H:%M:%S"),
                    status = if (src$kind == "missing") "error: figure not found" else "ok", note = "")
  if (mode == "render" && src$kind != "missing") {
    out <- file.path(args[3], paste0(j$id, ".png"))
    dpi <- if (is.na(j$dpi)) 300 else j$dpi
    render_raster <- function(src) {
      img <- if (src$kind == "svg") {
        # rasterize so that the image fits the box at the requested dpi (keeps its aspect)
        sz <- svg_size_pt(src$path); box <- c(j$width_mm, j$height_mm) / 25.4 * 72
        export_dpi <- min(box / sz) * dpi  # inkscape: output px = size in inches (pt / 72) x export dpi
        tmp <- tempfile(fileext = ".png")
        system2("inkscape", c(shQuote(src$path), "--export-type=png", paste0("--export-dpi=", round(export_dpi, 1)),
                              "--export-background=white", "--export-background-opacity=1",
                              paste0("--export-filename=", shQuote(tmp))), stdout = FALSE, stderr = FALSE)
        magick::image_read(tmp)
      } else magick::image_read(src$path)
      if (!is.na(j$trim_top) && j$trim_top > 0) {
        info <- magick::image_info(img)
        img <- magick::image_crop(img, sprintf("%dx%d+0+%d", info$width, round(info$height * (1 - j$trim_top)), round(info$height * j$trim_top)))
      }
      magick::image_write(img, out, format = "png")
    }
    row$status <- tryCatch({
      if (src$kind == "rds") {
        rds_ok <- tryCatch({
          gg <- readRDS(src$path)
          base <- if (is.na(j$font)) 12 else j$font
          plain <- element_text(size = base, face = "plain")
          theme_set(switch(j$theme,
            prism = theme_prism(base_size = base) + theme(text = plain, axis.text = plain, axis.title = plain, strip.text = md_text(base, "plain"), strip.text.x = md_text(base, "plain"), strip.text.y = md_text(base, "plain"), plot.title = md_text(base, "plain")),
            prism_bold = theme_prism(base_size = base) + theme(text = element_text(size = base)),
            theme_gray(base_size = base)))
          if (!is.na(j$font)) gg <- set_font(gg, j$font)
          ggsave(out, gg, width = j$width_mm, height = j$height_mm, units = "mm", dpi = dpi, bg = "white")
          TRUE
        }, error = function(e) conditionMessage(e))
        if (!isTRUE(rds_ok)) {  # the .rds cannot be redrawn on its own (e.g. it needs its script's variables)
          fb <- find_raster(j$figure)
          if (is.null(fb)) stop(rds_ok)
          render_raster(fb)
          row$kind <- fb$kind; row$source <- fb$path
          row$note <- paste("rds failed, used", fb$kind, ":", gsub("[\t\n]+", " ", substr(rds_ok, 1, 150)))
        }
      } else render_raster(src)
      "ok"
    }, error = function(e) paste("error:", gsub("[\t\n]+", " ", conditionMessage(e))))
  }
  res[[i]] <- row
}
res <- rbindlist(res)
if (mode == "render") fwrite(res, file.path(args[3], "results.tsv"), sep = "\t") else fwrite(res, "", sep = "\t")
