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
#   prism_bold = theme_prism() as is (bold titles); none = ggplot's default; image = the svg/png even when there is an .rds), text_scale (optional, .rds only: every text
#   of the plot, annotations such as n = x included, times this factor; 1 = as is)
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
if (!"text_scale" %in% names(jobs)) jobs[, text_scale := 1]
jobs[is.na(text_scale), text_scale := 1]
jobs[is.na(theme) | theme == "", theme := "prism"]
HAS_GGTEXT <- requireNamespace("ggtext", quietly = TRUE)
# strip labels and titles as markdown (e.g. <i>tim</i>), as paper/setup.R FIGURE_THEME draws them
md_text <- function(size, face = NULL) if (HAS_GGTEXT) ggtext::element_markdown(size = size, face = face) else element_text(size = size, face = face)
set_font <- function(gg, size) {  # force one size on every text element (the plot's own sizes included), except hidden ones
  el <- element_text(size = size); md <- md_text(size)
  th <- theme(text = el, axis.text = el, axis.title = el, strip.text = md, strip.text.x = md, strip.text.y = md, legend.text = el, legend.title = el,
              plot.title = md, plot.subtitle = el, plot.caption = el)
  # theme elements a plot hides (element_blank, e.g. facet strips) stay hidden
  one <- function(p) {
    hidden <- names(Filter(function(e) inherits(e, "element_blank"), p$theme))
    p <- p + th
    if (length(hidden)) p <- p + do.call(theme, setNames(rep(list(element_blank()), length(hidden)), hidden))
    p
  }
  walk <- function(p) {
    if (inherits(p, "patchwork")) p$patches$plots <- lapply(p$patches$plots, function(q) if (inherits(q, "ggplot")) walk(q) else q)
    one(p)
  }
  tryCatch(walk(gg), error = function(e) tryCatch(gg & th, error = function(e) gg & theme(text = el)))
}

# every text of a ggplot/patchwork larger by s: theme texts with an absolute size (relative ones follow their parent), the
# theme's geom fontsize (default of geom_text/label), text layers with their own size, geom_signif/bracket label sizes and the
# grobs of annotation_custom. Points, lines and spacing stay as they are.
scale_text <- function(gg, s) {
  if (is.na(s) || s == 1) return(gg)
  done <- list()  # layers can be shared between plots (one list of layers added to several): scale each once
  # the plot's own element where it has one (an element of another class, e.g. a markdown one of the default theme,
  # cannot be merged into it), else the default theme's; NULL sizes take the default's absolute size
  absolute <- function(v) is.numeric(v) && !inherits(v, "rel")
  theme_mods <- function(p) {
    own <- p$theme; dflt <- theme_get()
    mods <- list()
    for (n in union(names(own), names(dflt))) {
      e <- own[[n]]; d <- dflt[[n]]
      if (is.null(e)) e <- d
      if (inherits(e, "element_text")) {
        size <- if (absolute(e$size)) e$size else if (is.null(e$size) && inherits(d, "element_text") && absolute(d$size)) d$size else NA
        if (!is.na(size)) { e$size <- size * s; mods[[n]] <- e }
      } else if (inherits(e, "element_geom")) {
        size <- if (is.numeric(e$fontsize)) e$fontsize else if (inherits(d, "element_geom") && is.numeric(d$fontsize)) d$fontsize else NA
        if (!is.na(size)) { e$fontsize <- size * s; mods[[n]] <- e }
      }
    }
    do.call(theme, mods)
  }
  scale_grob <- function(g) { g$gp$cex <- (if (is.null(g$gp$cex)) 1 else g$gp$cex) * s; g }
  scale_layers <- function(p) {
    for (l in p$layers) {
      if (any(vapply(done, identical, TRUE, l))) next
      done[[length(done) + 1]] <<- l
      geom <- class(l$geom)[1]
      if (grepl("Text|Label", geom) && is.numeric(l$aes_params$size)) l$aes_params$size <- l$aes_params$size * s
      for (k in c("textsize", "label.size")) if (is.numeric(l$geom_params[[k]]) && !(k == "label.size" && grepl("Label", geom)))
        l$geom_params[[k]] <- l$geom_params[[k]] * s
      if (is.numeric(l$stat_params$textsize)) l$stat_params$textsize <- l$stat_params$textsize * s
      if (geom == "GeomCustomAnn" && inherits(l$geom_params$grob, "grob")) l$geom_params$grob <- scale_grob(l$geom_params$grob)
    }
    p
  }
  walk <- function(p) {
    if (inherits(p, "patchwork")) p$patches$plots <- lapply(p$patches$plots, function(q) if (inherits(q, "ggplot")) walk(q) else q)
    if (inherits(p, "ggplot")) p <- scale_layers(p) + theme_mods(p)
    p
  }
  walk(gg)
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
  if (identical(j$theme, "image") && src$kind == "rds") { fb <- find_raster(j$figure); if (!is.null(fb)) src <- fb }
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
        draw <- function(markdown) {
          gg <- readRDS(src$path)
          base <- if (is.na(j$font)) 12 else j$font
          plain <- element_text(size = base, face = "plain")
          label <- if (markdown) md_text(base, "plain") else plain
          theme_set(switch(j$theme,
            prism = theme_prism(base_size = base) + theme(text = plain, axis.text = plain, axis.title = plain, strip.text = label, strip.text.x = label, strip.text.y = label, plot.title = label),
            prism_bold = theme_prism(base_size = base) + theme(text = element_text(size = base)),
            theme_gray(base_size = base)))
          if (!is.na(j$font)) gg <- set_font(gg, j$font)
          gg <- scale_text(gg, j$text_scale)
          ggsave(out, gg, width = j$width_mm, height = j$height_mm, units = "mm", dpi = dpi, bg = "white")
          TRUE
        }
        # markdown strips and titles by default; a plot whose own strips or titles are plain text cannot merge with them
        rds_ok <- tryCatch(draw(TRUE), error = function(e) {
          if (grepl("merge", conditionMessage(e))) tryCatch(draw(FALSE), error = function(e2) conditionMessage(e2)) else conditionMessage(e)
        })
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
