# Pinginator
Bulk Ping checker and reporting

Pinginator is a Windows desktop tool for checking which devices on a network answer a ping. Give it a list of IP addresses or hostnames, typed in, from a text/CSV file, or straight from an Excel IP map. It pings them **one at a time**, waiting an adjustable delay between each one so it never floods the network. When it finishes, you get a clear report of what is and isn't accessible. It can also color-code the IP cells in your Excel IP map to match.

---

## Contents
- [Features](#features)
- [Quick start](#quick-start)
- [Using Pinginator](#using-pinginator)
- [Working with Excel IP map workbooks](#working-with-excel-ip-map-workbooks)
- [How a target is checked](#how-a-target-is-checked)
- [How long will a scan take?](#how-long-will-a-scan-take)
- [Reports](#reports)
- [Troubleshooting](#troubleshooting)
- [For developers](#for-developers)
- [License](#license)

---

## Features
- **Gentle on the network:** strictly one ping at a time, with a delay between pings (default **5 seconds**, adjustable even mid-scan).
- **IP addresses and hostnames:** IPv4, IPv6 and DNS names; typos are caught before the scan starts.
- **One automatic retry:** a device is only marked *Not Accessible* if it fails twice.
- **Optional looping:** repeat the whole list up to a set number of times (default 5) to catch devices that drop in and out.
- **Pause, resume and stop** at any time. Stop is immediate, even in the middle of a delay.
- **Reports** in Excel (`.xlsx`, default), CSV, HTML or plain text, exportable at any point.
- **Excel IP map support:** load targets from selected sheets of an IP map workbook and, if you choose, update the IP cells' green/yellow/red colors and the legend to match the results without disturbing anything else in the file.

---

## Quick start

### Easiest: the ready-made .exe (no Python needed)
1. Download **`Pinginator-<version>.zip`** from the [latest release](https://github.com/Kia-Dragon/Pinginator/releases/latest), or use the copy a colleague sent you.
2. Unzip it, for example to your Desktop. Don't run it from inside the zip.
3. Double-click **`Pinginator.exe`**. It takes a few seconds to open.
4. If Windows shows **"Windows protected your PC"**, click **More info → Run anyway**. This happens once, because the program isn't signed by a software publisher. If your company laptop blocks it outright, ask IT to allow `Pinginator.exe`.

The zip also contains `Quick Start.txt` (a one-page guide) and `example_targets.txt`. The .exe keeps its settings in `%APPDATA%\Pinginator\settings.json`, and reports default to `Documents\Pinginator Reports`.

### From source (Python)
The steps below are for running from the Python source code, for example to change it.

### 1. Install Python (one time)
Install **Python 3.10 or newer** from [python.org](https://www.python.org/downloads/windows/).
On the first installer screen, tick **"Add python.exe to PATH"**.

### 2. Get Pinginator
Either clone it:
```
git clone https://github.com/Kia-Dragon/Pinginator.git
```
or click **Code → Download ZIP** on this page and unzip it somewhere such as `C:\Dev\Pinginator`.

### 3. Install the one dependency (one time)
Open a terminal in the Pinginator folder and run:
```
python -m pip install -r requirements.txt
```
This installs `openpyxl`, which is used for Excel files. Everything else ships with Python.

### 4. Run it
Double-click **`run_pinginator.bat`**, or from a terminal in the folder run:
```
python -m pinginator
```

> **Try it out:** click **Load File…**, open `samples\example_targets.txt`, set the delay to 1 second and click **Start**. You should see two targets succeed (green), one time out and one fail its DNS lookup (red).

---

## Using Pinginator

```
┌─ Pinginator ───────────────────────────────────────────────────────────────────┐
│ Targets: IP addresses or hostnames            │ Settings                       │
│ ┌────────────────────────────────────────────┐│  Delay between pings: [ 5  ] s │
│ │ 192.168.1.10     # Boiler PLC              ││  Ping timeout:      [1000] ms  │
│ │ 192.168.1.11     # Chiller PLC             ││  ☐ Loop continuously           │
│ │ hmi-01.local     # Line 3 HMI              ││     Max loops:      [ 5  ]     │
│ └────────────────────────────────────────────┘│                                │
│ [Load File…] [Clear]  # text = description    │ [▶ Start] [⏸ Pause] [■ Stop]   │
├─ Results ──────────────────────────────────────────────────────────────────────┤
│ # │Loop│ Target       │ Description  │ Resolved IP  │ Status    │Att│ ms│ Time │
│ 1 │ 1  │ 192.168.1.10 │ Boiler PLC   │ 192.168.1.10 │ Reachable │ 1 │ 3 │ …    │
│ 2 │ 1  │ 192.168.1.11 │ Chiller PLC  │ 192.168.1.11 │ Timed Out │ 2 │ — │ …    │
├────────────────────────────────────────────────────────────────────────────────┤
│ [████░░░░] Loop 1 / 1 · Target 2 / 3 · Next ping in 4 s                        │
│ ✔ Accessible: 1   ✖ Not accessible: 1   ~ Intermittent: 0                      │
│            Format: [XLSX ▾] [Export Report…] [Update Workbook Colors…] [Clear] │
└────────────────────────────────────────────────────────────────────────────────┘
```

### 1. Enter the targets
Type or paste into the **Targets** box, **one per line**, or click **Load File…**:

| Source | How it's read |
|---|---|
| Typed / pasted | One target per line |
| `.txt` file | One target per line |
| `.csv` file | First non-empty column of each row; a header row such as "IP Address" is skipped automatically |
| `.xlsx` workbook | IP columns from the sheets you pick; see [Excel IP map workbooks](#working-with-excel-ip-map-workbooks) |

Rules:
- Text after `#` is the target's **description**. It appears in the results table and in reports: `192.168.1.10  # Boiler PLC`.
- A line on its own such as `# === Boiler Room ===` starts a **group**. Every target below it, up to the next `# === … ===` line, is tagged with that name in a **Sheet** column. Workbook loads add these headings automatically, one per sheet, and you can type your own too. Other lines starting with `#` are just notes and are ignored.
- Blank lines are ignored and **duplicates are removed** automatically; the first line's description is kept.
- Entries that can't be pinged, such as `10.0.0.256`, `my host`, ranges like `10.0.0.0/24`, or ports like `10.0.0.1:80`, are listed when you press **Start**. You can fix them, or skip them and continue.

### 2. Choose the settings

| Setting | Default | Range | What it does |
|---|---|---|---|
| **Delay between pings** | 5 s | 0–3600 s | Wait between one ping and the next, and between loops. **Can be changed during a scan**; the countdown updates immediately. |
| **Ping timeout** | 1000 ms | 100–60000 ms | How long each ping waits for a reply. |
| **Loop continuously** | Off | — | Off = one pass through the list. On = repeat the list. |
| **Max loops** | 5 | 1–9999 | Number of passes when looping is on. |

Pinginator remembers your settings for next time.

### 3. Run the scan
- **▶ Start** begins at the top of the list.
- **⏸ Pause** pauses after the current ping finishes, and **▶ Resume** carries on. The delay countdown freezes while paused.
- **■ Stop** ends the scan immediately. Everything collected so far is kept.

The status bar shows where you are, for example `Loop 2 / 5 · Target 14 / 40 · Next ping in 7 s`. Results appear in the table as they come in:

| Row color | Meaning |
|---|---|
| 🟩 Green | Replied on the first try |
| 🟨 Yellow | Replied, but only on the retry: worth keeping an eye on |
| 🟥 Red | No reply after the retry, or the hostname couldn't be resolved |

Columns: **#**, **Loop**, **Target**, **Sheet** (only shown when the list has `# === … ===` groups), **Description**, **Resolved IP**, **Status**, **Attempts**, **Time (ms)** and **Timestamp**. The Timestamp column takes any extra width when you enlarge the window. Drag a column border to resize it, or click a column heading to sort by it.

### 4. Export a report
Pick a format (**XLSX** is the default) and click **Export Report…**. You can export mid-scan, after a Stop, or at the end. Reports are saved to the `reports\` folder unless you choose somewhere else. See [Reports](#reports).

---

## Working with Excel IP map workbooks

Pinginator understands IP map workbooks laid out like this: one sheet per equipment type or area, with a header row naming the IP column(s) and a color legend.

```
   A                 B              C            ...   M        N
1  Site Chiller PLC IP Map V1.2
3  DATA HALL 1 - VLAN 40
4  PLC IP Address    Description    PLC Name           (legend)
5  10.0.40.21        Chiller 1      CH-1-PLC           [green]  Reachable
6  10.0.40.22        Chiller 2      CH-2-PLC           [yellow] Intermittent Ping
7  10.0.40.23        Chiller 3      CH-3-PLC           [red]    No Response
8  10.0.40.24        Chiller 4      CH-4-PLC           [white]  Not tested yet
```

- **IP columns** are found from a header within the first 15 rows that contains **"IP"** as a word, for example "PLC IP Address", "Field Server IP", "Main IP" or "IP Address". A sheet can have several IP columns, such as side-by-side blocks for different areas.
- Only cells **below the header that contain just an IP address** are used, so titles, notes and the legend are ignored.
- Tabs without an IP column, such as a **Rev Log** (revision history), are skipped when loading targets. They show as "0 IPs" in the sheet picker. A revision-log tab only gets a new row when you update colors and leave that option ticked (see [Revision log entry](#revision-log-entry)).
- Formatting on other cells (for example white-filled description columns) is left alone. An IP cell that is white or has no fill counts as "not tested".
- The **legend** is found from its text. The colored cell immediately to the left of each label defines that color: "Reachable" = green, "Intermittent Ping" = yellow, "No Response" = red.
- Cells in an IP column that hold something other than a plain IP ("see note", "TBD", "10.0.0.5 (spare)") are never colored. The preview lists them so you can fix them if they should be pinged.
- **Older legends** ("Pings correctly" / "Ping not conducted successfully", with or without "Not tested yet") are recognized too, and are upgraded the next time you update colors. See [Legend upgrade](#legend-upgrade).

### Load targets from a workbook
1. Click **Load File…** and choose the `.xlsx` file.
2. A sheet picker lists every sheet with its IP count. Tick the sheets you want.
3. The IPs load into the Targets box, grouped by sheet, each labeled with its cell and description:
   ```
   # === Chillers ===
   10.0.40.21       # A5 Chiller 1
   10.0.40.22       # A6 Chiller 2
   ```
   In the results and reports, these show as **Sheet** = `Chillers` and **Description** = `Chiller 1`. The cell reference (`A5`) is only shown in the Targets box.

### Update the workbook's colors (optional)
Colors are **never changed automatically**. After a scan:

1. Click **Update Workbook Colors…** and choose the workbook. It defaults to the one you loaded from.
2. A **preview** shows exactly what will change, sheet by sheet (for example *Chillers: 3 red → green, 1 green → yellow*), plus a list of every affected cell and why it changes.
3. Choose how to save, then click **Apply**, or **Cancel** to leave everything as it was.

**Color rules:**

| Scan result | IP cell becomes |
|---|---|
| Replied on the first try, every check | 🟩 Green: "Reachable" |
| Replied, but needed the retry at least once, or missed some loops | 🟨 Yellow: "Intermittent Ping" |
| Never replied (timed out, unreachable, no reply) | 🟥 Light red: "No Response" |
| Only **General Failure**, **Transmit Failed** or **Error**: a problem on this PC, not the device | **Left exactly as it is** |
| In the workbook but **not pinged in this run** | **Left exactly as it is** |

The last two rules mean you can test one sheet today and another tomorrow without wiping earlier results, and that a laptop dropping off the network can't paint good devices red. Yellow means the same here as a yellow row in the results table: the device answers, but not reliably.

**Warnings before Apply.** The preview shows a red ⚠ warning, and **Apply** asks again, when:
- most pings in the run failed because of a problem on this PC, or
- **nothing replied at all** (5 or more workbook IPs pinged). This is usually a disconnected VPN or the wrong VLAN rather than every device being down.

**Cells that are "other color".** A cell filled with a color that isn't in the legend (for example blue, painted by hand) shows as *other color* in the preview. If its IP was pinged, Pinginator replaces that color with green, yellow or red. If you use your own colors for notes, keep them out of the IP column.

<a id="legend-upgrade"></a>
**Legend upgrade.** The current legend is **Reachable** (green), **Intermittent Ping** (yellow), **No Response** (light red `FFC7CE`) and **Not tested yet** (no fill). Older legends are brought up to date by the same update:
- **Legend that says "Timed Out"** (workbooks from V1.2): only that label is renamed to "No Response". Cell colors are not touched.
- **Older two- or three-row legend** ("Pings correctly" / "Ping not conducted successfully"):
  - The legend is rewritten in place as the four rows above, keeping its borders and fonts. A "Not tested yet" row is added where it was missing.
  - IP cells that were **yellow under the old legend** turn **red**, because that is what they meant. If the same scan pinged one of those IPs, the scan result wins.

You don't need a scan for this: click **Update Workbook Colors…** with no results and the preview offers just the legend upgrade. If any cell where the new legend rows go isn't empty, Pinginator lists those cells and makes no change.

<a id="revision-log-entry"></a>
**Revision log entry.** If the workbook has a revision-log tab (a tab with no IPs whose header row has a **Date** column and a **What was changed** / Description column, plus an optional **Ver** column), the preview offers *Add an entry to the 'Rev Log' tab*. It is ticked by default; untick it to leave the log alone. The entry goes in the first empty row below the last entry:

| Ver | Date | What was changed |
|---|---|---|
| Same as the latest entry | Today | e.g. *Ping colors updated by Pinginator: 16 → green, 1 → yellow, 6 → red* |

The counts are IP cells that changed color because of the scan. A legend upgrade is noted too, for example *legend updated to Reachable / Intermittent Ping / No Response / Not tested yet on 9 tab(s) (166 old yellow → red)*. The new row copies the previous entry's formatting (number and date formats, borders). Pinginator doesn't bump the version number; edit it afterwards if this update deserves a new version.

**Saving.** You choose each time:
- **Save as a new copy** (the default): `<workbook name>_pinged_<date>.xlsx` in the same folder, or any name and location you pick.
- **Overwrite the original:** a backup `<workbook name>.bak.xlsx` is saved first. An existing backup is never overwritten; a timestamped name is used instead.

**What's protected.** Only the fill color of the affected IP cells changes. Values, fonts, borders, cell comments, column widths, printer settings and the rest of the file are left untouched. Apart from that, only the legend cells (during a legend upgrade) and the new revision-log row change. The colors are copied from the workbook's own legend, so they match exactly; a workbook without a legend gets standard green, yellow and light red. Before the file is put in place, Pinginator re-opens the result and checks it. It won't write if:
- the workbook is open in Excel (close it first),
- the workbook changed since the preview was made (open the preview again), or
- any check fails. In that case the original stays as it was.

> Matching is by IP address. If you pinged a device by **hostname**, it won't be matched to a workbook cell.

---

## How a target is checked

```mermaid
flowchart LR
    A[Target] --> B{Hostname?}
    B -- yes --> C[DNS lookup]
    C -- fails --> X[Not Accessible<br/>DNS Failed, 0 attempts]
    C -- ok --> D[Ping]
    B -- no --> D
    D -- reply --> OK[Reachable<br/>1 attempt]
    D -- no reply --> E[Wait 2 s, ping again]
    E -- reply --> OK2[Reachable<br/>2 attempts]
    E -- no reply --> F[Not Accessible<br/>Timed Out / Unreachable, 2 attempts]
```

- Pinginator uses Windows' own `ping.exe`, so **no administrator rights are needed**.
- A target only counts as reachable on a **genuine echo reply**. Windows sometimes reports success for *"Destination host unreachable"* replies sent by a router; Pinginator correctly treats those as failures.
- When looping, each target ends up in one of three categories:
  - **Accessible:** replied every time it was checked
  - **Intermittent:** replied some of the time
  - **Not Accessible:** never replied

---

## How long will a scan take?
Most of the time is the delay you choose. Roughly:

```
total time ≈ (targets × loops − 1) × delay  +  (failed checks × about 4 s)
```

Each failed check costs about 4 s with the default 1000 ms timeout: the first ping, the 2 s retry wait, then the retry ping.

| Example | Approximate time |
|---|---|
| 40 targets, 5 s delay, 1 pass, all reachable | ~3 minutes |
| 40 targets, 5 s delay, 5 loops | ~17 minutes |
| 300 targets, 5 s delay, 1 pass | ~25 minutes |
| 300 targets, 10 s delay, 1 pass | ~50 minutes |

The status bar always shows the current position and countdown.

---

## Reports

| Format | Contents |
|---|---|
| **XLSX** (default) | **Summary** sheet (run details, totals, % accessible), **Per Target** sheet (one color-coded, filterable row per target with replies, average/min/max response time and last status) and **Raw Log** sheet (every ping, with its loop and time; only included when the scan ran more than one loop, since for a single pass it would repeat Per Target) |
| **CSV** | Raw log, one row per ping. Opens in Excel. |
| **HTML** | Styled page with a summary, separate **Not Accessible**, **Intermittent** and **Accessible** sections, and a collapsible raw log |
| **TXT** | Plain-text summary followed by the lists |

Every report lists each target's **Description**, and its **Sheet** when the list used `# === … ===` groups (for example, when it was loaded from a workbook). Every report also records when the scan ran, whether it completed or was stopped, the delay(s) used, timeout, retries and loop count.

The on-screen table shows the most recent 5,000 rows to stay responsive; **reports always include every result.**

---

## Troubleshooting

| Problem | What to do |
|---|---|
| Double-clicking `run_pinginator.bat` does nothing | Run `python -m pinginator` in a terminal in the Pinginator folder to see the error. Usually Python isn't on the PATH; reinstall it with "Add python.exe to PATH" ticked. |
| "XLSX export needs the 'openpyxl' package" | Run `python -m pip install -r requirements.txt`. |
| Everything comes back *Not Accessible* | Check that your PC is on the right network/VLAN or VPN, and try `ping <address>` in a terminal. Some devices and firewalls block ping entirely. When updating a workbook, the preview warns "Nothing replied in this run": don't apply until you've checked the connection. |
| Status *General Failure* or *Transmit Failed* | This PC couldn't send the ping: network adapter down, Wi-Fi/VPN dropped, or no route to that subnet. Fix the connection and scan again. These results never change a workbook cell. |
| A device is up but shows red (*No Response*) | Its firewall may block ping (ICMP). Ping can't tell this apart from a device that's off. Check it another way, such as its web page or the BMS, and note it in the workbook. |
| A cell shows yellow but the device answered | It answered only on the retry, or missed some loops. Yellow means "answers, but not reliably". Check cabling, switch port errors or network load. |
| "Cells in IP columns that aren't plain IPs" in the preview | Those cells hold text such as "see note" or an IP with extra words, so they can't be pinged or colored. Put just the IP address in the cell if it should be tested. |
| *DNS Failed* for a hostname | The name doesn't resolve from this PC. Try the IP address instead. |
| "…appears to be open in Excel" | Close the workbook in Excel and try again. If Excel is already closed, delete the hidden `~$<workbook name>` file in the same folder. |
| "…has changed since the preview was made" | The file was edited or synced after the preview opened. Click **Update Workbook Colors…** again. |
| "Permission denied" when saving | The file is open in Excel, or OneDrive/SharePoint is busy syncing it. Close it or wait a moment, then try again. |
| "The legend can't be updated because these cells… aren't empty" | Something is typed in the rows just below the old legend, where the new rows go. Move or clear the listed cells and try again. |
| A workbook IP wasn't recolored | It wasn't pinged in this run, it was pinged by hostname, or it only got PC-side errors. The preview lists IPs "not pinged", "not found in this workbook" and "problem on this PC". |

Pinginator remembers your settings: the .exe in `%APPDATA%\Pinginator\settings.json`, and the source version in `settings.json` in its folder. Delete that file to return to the defaults.

---

## For developers

### Project layout
```
pinginator\
  __main__.py            Entry point (python -m pinginator)
  gui.py                 Main Tkinter window
  dialogs.py             Workbook sheet picker and color-update preview dialogs
  scanner.py             Background worker: sequential pings, delay, loops, pause/stop
  pinger.py              One ping + retry + DNS resolution, ping.exe output parsing
  targets.py             Target list parsing/validation; .txt/.csv loading
  report.py              XLSX / CSV / HTML / TXT reports
  workbook_map.py        Finds IP cells and the color legend in an IP map workbook (read only)
  workbook_colorizer.py  Previews and applies IP cell colors (+ legend, Rev Log entry) to a workbook
  settings.py            settings.json load/save; default folders (source vs .exe)
  models.py              Shared data classes
packaging\
  build.py               PyInstaller build + release zip
  pinginator_launcher.py .exe entry point (+ hidden --self-test)
  make_icon.py           Draws pinginator.ico
  Quick Start.txt        One-page guide shipped in the zip
tests\                   Unit tests (unittest)
samples\                 example_targets.txt
run_pinginator.bat       Double-click launcher (no console window)
build_exe.bat            Builds dist\Pinginator.exe and the zip
```

### How it works
- **Threads:** the scan runs on a background thread so the window stays responsive. It sends progress messages through a queue, which the GUI polls every 100 ms; only the GUI thread touches widgets. Delays and the retry wait use an interruptible wait, which is why Stop is instant and why a new delay applies to a countdown already in progress.
- **Pinging:** `ping.exe -n 1 -w <timeout>` runs once per attempt, and success is decided from the output text rather than the exit code (see above).
- **Workbook colors:** an `.xlsx` is a zip of XML files. Re-saving the whole workbook through a library would reset comment layouts and drop printer settings, so Pinginator instead:
  - changes only the style reference of each affected cell,
  - adds any new cell styles to the end of `styles.xml`, and
  - copies every other part of the file unchanged.

  The result is written to a temporary file and verified before it replaces anything: same parts, unchanged parts identical, every target cell the right color, and the same number of comments.

### Running the tests
```
python -m unittest discover -s tests -t . -v
```
The tests use generated sample data and workbooks only; they never ping real devices or touch real workbooks.

### Building the .exe
Double-click **`build_exe.bat`** (Python is needed on the build PC only). It:
1. creates a separate build environment in `build\venv` and installs [PyInstaller](https://pyinstaller.org) and openpyxl into it, so your normal Python is untouched;
2. builds **`dist\Pinginator.exe`**: one file, no console window, about 14 MB, with the icon and version details (right-click → Properties → Details);
3. packs **`dist\Pinginator-<version>.zip`** with the .exe, `Quick Start.txt` and `example_targets.txt`. That zip is what you hand out.

The version number comes from `pinginator\__init__.py`; bump it before building a new release. `build\` and `dist\` are git-ignored, so the .exe is never committed. Publish it as a GitHub Release instead.

To check a build without clicking through the window, run:
```
dist\Pinginator.exe --self-test C:\Temp\pt [path\to\a\copy\of\an\IP map.xlsx]
```
It pings `127.0.0.1`, a test address and an invalid hostname, writes all four report formats, optionally updates a copy of the workbook, opens and closes the window hidden, and writes `self_test.txt` in that folder ending in `ALL PASSED` or `FAILED`.

> The single-file .exe unpacks itself to a temporary folder each time it starts, which is why it takes a few seconds to open. Some antivirus products are suspicious of unsigned single-file programs. Windows Defender reports no threats for this build, but a corporate code-signing certificate is the real fix if your IT department blocks it.

---

## License
Released under [CC0 1.0 Universal](LICENSE) (public domain dedication).
