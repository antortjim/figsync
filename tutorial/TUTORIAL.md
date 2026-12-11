# figsync in 15 minutes

**The problem:** you paste an R figure into a slide and resize it, and its text shrinks or grows with it. Axis labels
end up at 6 pt on one slide and 20 pt on the next.

**What figsync does:** it asks the server to redraw the figure at the exact size of its box on the slide, so the text
keeps its real point size. You draw the box, and figsync fills it.

You need figsync installed ([INSTALL.md](../INSTALL.md)) and the laptop on the KU Leuven network or VPN.

## 0. Make the demo figures (once)

The demo uses three toy figures made from simulated data by [make_demo_figures.R](make_demo_figures.R). Put them in
the `figures/` folder that figsync uses on the server (the folder you gave the installer). In PowerShell, replace
`<folder>` with that folder:

```
scp C:\GBW_MyDownloads\figsync\tutorial\make_demo_figures.R cv3:/tmp/
ssh cv3 "cd <folder> && ~/mambaforge/envs/R42/bin/Rscript /tmp/make_demo_figures.R"
```

The first line only copies the R script to `/tmp` on cv3, as a temporary place to run it from. The figures go where
the `cd` points: the script writes to the relative path `figures/figsync_demo/`, so they end up in
`<folder>/figures/figsync_demo/`, which is where figsync looks (see [How figsync finds a figure](#how-figsync-finds-a-figure)).

This makes `figures/figsync_demo/` with:

| Figure | Files | Purpose |
|---|---|---|
| `figsync_demo/sleep_by_zt` | `.svg` + `.rds` | line plot. The `.rds` (the saved ggplot) lets figsync redraw it at any size |
| `figsync_demo/sleep_by_zt_svgonly` | `.svg` only | the same plot without an `.rds`, for comparison |
| `figsync_demo/sleep_amount` | `.svg` + `.rds` | boxplot with small `n = 10` labels |

Then open [figsync_demo.pptx](figsync_demo.pptx) in PowerPoint. If it is missing, make it with
`.\make_demo_deck.ps1` from this folder. Keep a PowerShell window open next to PowerPoint.

## 1. Add a figure

Go to slide 2 in PowerPoint and run:

```
figsync add -Figure figsync_demo/sleep_by_zt
```

A box appears and fills with the figure, drawn at the box's size. Every figsync picture remembers which server
figure it shows, in hidden tags that are saved in the `.pptx`.

To link a picture that is already on a slide, select it and run `figsync tag -Figure topic/name`, then
`figsync update`.

### How figsync finds a figure

figsync does not search for figures. It has one server and one folder in its settings, and it builds the path from
them:

1. **Server and folder.** `figsync.config`, next to `figsync.ps1` and written by `install.cmd`, says where to look:

   ```
   RemoteHost = cv3
   RemoteScripts = /flyhostel_data/analysis/scripts
   RemoteR = ~/mambaforge/envs/R42/bin/Rscript
   ```

   `cv3` is an ssh alias. Windows' ssh looks it up in `C:\Users\<you>\.ssh\config` (address and user name) and logs in
   with your key, so no password is asked.

2. **The picture remembers its figure.** `add` stores `figsync_demo/sleep_by_zt` in a hidden tag on the picture. The
   name is only a path relative to the folder: it never says which server.

3. **figsync asks the server.** It writes a job list (figure name, box size in mm, font, dpi), copies it to a
   temporary folder `/tmp/figsync_xxxx/` on cv3, and runs:

   ```
   ssh cv3 "cd /flyhostel_data/analysis/scripts && Rscript tools/slide_figure.R check /tmp/figsync_xxxx/jobs.tsv"
   ```

4. **The server script picks the file.** `tools/slide_figure.R` puts `figures/` in front of the name and takes the
   first file that exists. The path is relative to the folder of the `cd`:

   ```
   figures/figsync_demo/sleep_by_zt.rds        <- the saved ggplot: redrawn at the box size
   figures/figsync_demo/sleep_by_zt.svg.rds
   figures/figsync_demo/sleep_by_zt.svg        <- otherwise the image, only scaled
   figures/figsync_demo/sleep_by_zt.png
   ```

   It also reports the file's modification time, which is how `update` notices new data.

5. **Draw and swap.** The same script, in `render` mode, draws a PNG at the box size. figsync copies it back to the
   laptop, puts it in the box with the same tags, and deletes the temporary folder on cv3.

`/tmp` only holds these temporary jobs and images, never your figures. A figure must be at
`<RemoteScripts>/figures/<name>.rds` (or `.svg`/`.png`) on `<RemoteHost>`. To use another project folder or server,
change `figsync.config`, or run `install.cmd` again. That folder needs its own `tools/slide_figure.R`, which the
installer offers to copy there.

## 2. Resize: the text keeps its size

On slide 3, add both versions of the plot:

```
figsync add -Figure figsync_demo/sleep_by_zt
figsync add -Figure figsync_demo/sleep_by_zt_svgonly
```

Make the two boxes **small and the same size**, side by side, then run:

```
figsync update
```

- **Left (`.rds`):** redrawn at the new size. The text stays 12 pt and the plot fills the box.
- **Right (svg only):** figsync can only scale the image, so its text shrinks with it, and it keeps its own shape
  inside the box.

Stretch the left box into a wide, flat strip and run `figsync update` again: it still fills the box.

> **How to get the left behaviour for your own figures:** in your R script, save the plot object next to the svg:
>
> ```r
> ggsave("figures/topic/name.svg", gg, width = 160, height = 80, units = "mm")
> saveRDS(gg, "figures/topic/name.rds")
> ```
>
> Compute labels into the plot's data rather than calling functions inside `aes()`, so the `.rds` redraws without
> your script.

## 3. Font and text size

On slide 4, add the boxplot and make its box roughly square:

```
figsync add -Figure figsync_demo/sleep_amount
figsync update
```

Select the picture in PowerPoint, then try:

```
figsync set -Font 16          # every text 16 pt
figsync set -NoFont           # back to the figure's own sizes
figsync set -TextScale 1.8    # everything 1.8x larger, n = 10 labels included; points and lines unchanged
figsync info                  # what the selected picture shows and its settings
```

`set` changes the picture's settings and redraws it right away. Without a selection, use
`-From figsync_demo/sleep_amount` (every picture showing that figure) or `-All`.

## 4. New data on the server

Remake the figures as if the data had changed (`v2` changes the random data and the title):

```
ssh cv3 "cd <folder> && ~/mambaforge/envs/R42/bin/Rscript /tmp/make_demo_figures.R v2"
figsync list
figsync update
```

`list` marks every demo figure `needs update`. `update` redraws them all, in their boxes and with their own
settings, and the titles now read *Simulated data, v2*.

## 5. Save

Press **Ctrl+S** in PowerPoint. figsync changes the deck in the open window but never saves it for you.

## Cheat sheet

| Command | What it does |
|---|---|
| `figsync list` | every figure in the deck, and whether it is up to date |
| `figsync update` | redraw what changed (box, settings or server file). `-Slide 3,7`: only those slides. `-Force`: all |
| `figsync add -Figure topic/name` | new figure on the current slide |
| `figsync tag -Figure topic/name` | link the selected picture to a server figure |
| `figsync set -Font 10` / `-TextScale 1.2` / `-Theme prism_bold` / `-Dpi 600` | change the selected figure(s) and redraw |
| `figsync set -Figure topic/other` | show another server figure in the same box |
| `figsync info` | settings of the selected picture(s) |

Figure names are paths under `figures/` without extension. The full reference is in [README.md](../README.md).

## Clean up

```
ssh cv3 "rm -r <folder>/figures/figsync_demo"
```
