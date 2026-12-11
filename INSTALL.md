# Installing figsync on a Windows laptop

About 5 minutes. Works on KU Leuven managed laptops without admin rights.

## What you need

- **PowerPoint** (desktop version, part of the KU Leuven Office install).
- **Windows PowerShell** and the **OpenSSH client** (`ssh`): both come with Windows 10/11. The installer checks for them.
- **An account on the analysis server** (e.g. `cv3`) and its password. You type it only once, during the install.
- **The laptop on the KU Leuven network or VPN**, so it can reach the server.
- On the server: **R** with `data.table`, `ggplot2`, `patchwork`, `ggprism` and `magick`, plus Inkscape for svg-only
  figures. These are already on `cv3`.

There is no `.exe` to install, so you do not need the AdminTool. The exception is a laptop that lacks the OpenSSH
client (step 3 below).

## Steps

1. **Copy the figsync folder to `C:\GBW_MyDownloads\figsync`.** If you got a zip, right-click it, choose
   *Extract All...*, and extract it into `C:\GBW_MyDownloads`. KU Leuven laptops let scripts run from
   `C:\GBW_MyDownloads` but may block them in other folders (Downloads, Desktop, OneDrive).

2. **Double-click `install.cmd`** in that folder. Most questions show a default in `[brackets]`: press Enter to keep
   it.

   | Question | What to answer |
   |---|---|
   | Short name for the server | `cv3` |
   | Address (IP) of cv3 | ask the person who gave you figsync (no default) |
   | Your user name on cv3 | your login on the server (no default) |
   | Password (asked by ssh, only once) | your server password. The installer copies an ssh key to the server, so you never type it again. |
   | Folder | the folder on the server that contains your `figures/` folder, e.g. `/flyhostel_data/analysis/scripts` |
   | Rscript on cv3 | keep the default unless you use another R |

   The installer also:
   - creates an ssh key in `C:\Users\<you>\.ssh` if you have none. Keep that folder private.
   - copies `server/slide_figure.R` to `<folder>/tools/` on the server if it is missing or out of date (it asks first).
   - adds the figsync folder to your PATH, so the `figsync` command works in any **new** PowerShell window.

   You can run it again at any time to change settings. They are stored in `figsync.config` (plain text, editable).

3. **If the installer says `ssh not found`**, Windows needs its OpenSSH client turned on, which takes admin rights:
   1. On the Desktop, open the **AdminTool** to get admin credentials.
   2. Go to **Settings > System > Optional features > View features**, search for **OpenSSH Client**, and add it.
   3. Double-click `install.cmd` again.

4. **Check that it works.** Open a deck in PowerPoint, open a **new** PowerShell window, and run:

   ```
   figsync list
   ```

   A deck with no figsync figures yet prints `No tagged figures (use figsync add / tag)`, which means everything works.
   Next, follow the [tutorial](tutorial/TUTORIAL.md).

## If something goes wrong

| Message | Fix |
|---|---|
| `... cannot be loaded because running scripts is disabled` / blocked by group policy | Use `figsync.cmd` (not `figsync.ps1`) and keep the folder in `C:\GBW_MyDownloads`. |
| `ssh cv3 failed` / asked for a password | Connect to the KU Leuven network or VPN. Run `install.cmd` again to redo the key. |
| `figsync` is not recognized | Open a **new** PowerShell window after installing, or run `C:\GBW_MyDownloads\figsync\figsync.cmd`. |
| `No presentation open in PowerPoint` | Open the deck first, or pass `-Pptx file.pptx`. |
| `NOT FOUND` in `figsync list` | The figure name must be the path under `figures/` without extension, e.g. `topic/name`. Check the folder in `figsync.config`. |
