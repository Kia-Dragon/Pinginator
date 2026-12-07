# Pinginator
Bulk Ping checker and reporting

Pinginator pings a list of IP addresses and hostnames **one at a time**, with an adjustable delay between pings so the network is never flooded, and produces a report of what is and isn't accessible.

## Getting it
```
git clone https://github.com/Kia-Dragon/Pinginator.git
cd Pinginator
python -m pip install -r requirements.txt
```

## Requirements
- Windows with Python 3.10 or newer (Tkinter is included with Python)
- `openpyxl`, needed only for `.xlsx` reports:
  ```
  python -m pip install -r requirements.txt
  ```

## Running
- Double-click **`run_pinginator.bat`**, or
- From this folder: `python -m pinginator`

## Using it
1. Enter targets in the **Targets** box, one per line, or use **Load File…** (`.txt`, or a `.csv` where the first column holds the targets; a header row is skipped automatically).
   - IP addresses (IPv4/IPv6) and hostnames are both accepted.
   - Text after `#` is a comment. Duplicates are removed.
   - Invalid entries (typos, spaces, CIDR ranges, ports) are listed before the scan starts, so you can fix them or skip them.
2. Settings:
   - **Delay between pings**: default **10 s**, range 0–3600. It **can be changed during a scan** and takes effect immediately.
   - **Ping timeout**: how long each ping waits for a reply (default 1000 ms).
   - **Loop continuously** + **Max loops**: default 5, range 1–9999. Unticked = single pass. The delay also applies between loops.
3. **Start / Pause / Stop.** Stop takes effect immediately, even in the middle of a delay.
4. Choose a format (**XLSX** by default, or CSV, HTML, TXT) and click **Export Report…**. You can export at any time, including mid-scan or after a Stop.

## How results are decided
- Each target is resolved (hostnames via DNS) and pinged once. If there is no reply, Pinginator waits 2 s and **retries once**. It is marked *Not Accessible* only if both attempts fail.
- The **Attempts** column shows 1 or 2 (0 = DNS lookup failed, so no ping was sent). Successful replies that needed the retry are highlighted yellow.
- Success means a real echo reply. Windows `ping.exe` sometimes returns "success" for *Destination host unreachable*; Pinginator correctly treats that as a failure.
- Report categories (per target):
  - **Accessible**: replied every time it was checked
  - **Intermittent**: replied some of the time (only possible when looping)
  - **Not Accessible**: never replied

## Reports
| Format | Contents |
|---|---|
| XLSX | *Summary*, *Per Target* (color-coded, filterable) and *Raw Log* (every ping) sheets |
| CSV  | Raw log, one row per ping |
| HTML | Styled summary, Accessible / Intermittent / Not Accessible sections, collapsible raw log |
| TXT  | Plain-text summary and lists |

Reports are saved to `reports\` by default. Settings (delay, timeout, loops, format, folders, window size) are remembered in `settings.json`.

The results table shows the most recent 5,000 rows; reports always include every result.

## Tests
```
python -m unittest discover -s tests -t . -v
```

## Project layout
```
pinginator\
  gui.py       Tkinter window
  scanner.py   Background worker: sequential pings, delay, loops, pause/stop
  pinger.py    Ping + retry + DNS resolution (no GUI code)
  targets.py   Target list parsing and validation
  report.py    XLSX / CSV / HTML / TXT export
  settings.py  settings.json load/save
  models.py    Shared data classes
tests\         Unit tests
samples\       example_targets.txt
```

## License
Released under [CC0 1.0 Universal](LICENSE) (public domain dedication).
