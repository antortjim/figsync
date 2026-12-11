# figsync

Keep the figures of a PowerPoint deck in sync with R/ggplot figures on a remote server, re-rendered at the exact size of
their box on the slide.

Scaling an image in PowerPoint scales its text with it. figsync instead redraws each figure on the server at the
physical size of its box, so the text keeps its real point size however large or small the box is, and swaps the new
image into the same place.

## Workflow

1. Drag a figure's box to the size and shape you want (stretching it is fine: it gets redrawn).
2. Run `figsync update`.
3. Save the deck (when the deck is open in PowerPoint, figsync changes it in the window and leaves saving to you).

Figures remade on the server (new data, edited script) are picked up by the next `figsync update` as well.

## Commands

The deck is the presentation open in PowerPoint, or the file given with `-Pptx <file>` (then figsync saves it itself).

| Command | What it does |
|---|---|
| `figsync update [-Slide 3,7] [-Force]` | Redraw the figures whose box, settings or server source changed (`-Force`: all) |
| `figsync list` | Show each figure, whether it is drawn from `.rds` or svg, and whether it is up to date |
| `figsync set -Font 10` | Change the font size of the figures selected in PowerPoint, then update (`-NoFont`: back to the figure's own sizes) |
| `figsync set -TextScale 1.2` | Every text of the selected `.rds` figures, annotations such as n = x included, 1.2 times larger (points and lines unchanged; `1`: as is) |
| `figsync set -Theme prism_bold` | Theme for `.rds` figures: `prism` (default, plain text), `prism_bold`, `none` (ggplot default); `image`: show the svg/png as it is even when there is an `.rds` |
| `figsync set -Dpi 600` / `-TrimTop 0.1` | Resolution; fraction cut from the top of svg/png figures |
| `figsync set -Figure topic/new_name` | Point the selected picture at another server figure (replaces what it shows, in the same box) |
| `figsync add -Figure topic/name [-Font 12]` | Insert a new figure on the current slide, tagged and drawn |
| `figsync tag -Figure topic/name` | Link a picture already on a slide to a server figure |
| `figsync info` | Show the server figure and settings of the selected picture(s) |

Figure names are paths under the server's `figures/` folder, without extension.

`set`, `tag` and `info` act on the pictures selected in PowerPoint, or, with `-From topic/name`, on every picture
currently linked to that figure, or, with `-All`, on every linked picture (limit both with `-Slide`):

```
figsync set -From synchrony_wt/coupling_lags -Figure synchrony_wt/coupling_lags_ZT6-11
figsync set -All -TextScale 1.2
```

## How it works

- Each figure picture carries hidden PowerPoint shape tags: the server figure, font size, theme, dpi, trim, and the
  state it was last drawn in (box size, settings, source modification time). They travel with the `.pptx`.
- `update` reads every tagged picture's box, asks the server which source each figure has and when it was last
  modified, and sends the ones that changed to `server/slide_figure.R` in one batch over ssh/scp.
- `slide_figure.R` uses, in order: `figures/<name>.rds` or `<name>.svg.rds` (a saved ggplot/patchwork object, redrawn
  with `ggsave` at the box size), else `<name>.svg` (rasterized with Inkscape to fit the box), else `<name>.png`.
  If an `.rds` cannot be redrawn on its own, it falls back to the svg/png and says why.
- The new image replaces the old one in the same box, z-order, name and tags. svg/png figures keep their own aspect
  ratio and are fitted inside the box; `.rds` figures fill it exactly.

### Making a figure fully resizable

Save the plot object next to the figure in the script that makes it:

```r
ggsave("figures/topic/name.svg", gg, width = 200, height = 80, units = "mm")
saveRDS(gg, "figures/topic/name.rds")
```

Two things to keep in mind:

- The saved plot must redraw without its script: compute labels and helper columns into the plot's data instead of
  calling script functions or variables inside `aes()`.
- Themes set with `theme_set()` are not saved in the `.rds`; `slide_figure.R` sets `theme_prism()` (plain text by
  default) before drawing. Themes added to the plot itself (`gg + theme_classic()`) are kept.

## Setup

**Server:** R with `data.table`, `ggplot2`, `patchwork`, `ggprism`, `magick` (and `ggtext` if your themes use
`element_markdown`), plus Inkscape for svg figures. Copy `server/slide_figure.R` to `tools/slide_figure.R` in the
folder that contains `figures/`.

**Windows laptop:** put the folder in `C:\GBW_MyDownloads\figsync` and double-click `install.cmd`. It checks
PowerPoint and OpenSSH, sets up key-based ssh login, checks the server side, writes `figsync.config` and adds `figsync`
to your PATH. No admin rights are needed. Step by step: [INSTALL.md](INSTALL.md). To learn the tool:
[tutorial/TUTORIAL.md](tutorial/TUTORIAL.md).

Manual setup: PowerPoint, Windows PowerShell 5.1, and OpenSSH (`ssh`/`scp`) with key-based login to the server.
Put your settings in `figsync.config` next to `figsync.ps1` (one `Name = value` per line), or edit the defaults at the
top of `figsync.ps1`:

```powershell
$RemoteHost = "cv3"                                  # ssh host (alias in ~/.ssh/config)
$RemoteScripts = "/flyhostel_data/analysis/scripts"  # folder with figures/ and tools/slide_figure.R
$RemoteR = "~/mambaforge/envs/R42/bin/Rscript"       # Rscript on the server
$DefaultDpi = 300
```

Run it with `figsync.cmd update` (the wrapper calls PowerShell with `-ExecutionPolicy Bypass`), or
`.\figsync.ps1 update` from PowerShell. Group Policy software restriction rules can block scripts in some folders;
keep the tool in a folder where scripts are allowed to run.
