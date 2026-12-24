# Weighbridge

Extracts quarry ticket numbers and weighbridge check data (Kayıt, İrsaliye, weights)
from scanned PDFs into an Excel workbook, and splits received checks into one PDF per name.

## One-time setup (Windows)

1. **Install uv** (manages Python and all libraries). Open PowerShell and run:

   ```powershell
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

2. **Install Git**: <https://git-scm.com/download/win> (default options are fine).

3. **Install Tesseract OCR**: <https://github.com/UB-Mannheim/tesseract/wiki>.
   Keep the default location `C:\Program Files\Tesseract-OCR`.

4. **Get the code** (close and reopen PowerShell first so `uv` and `git` are found):

   ```powershell
   cd $HOME
   git clone https://github.com/ebashirli/weighbridge.git weighbridge
   cd weighbridge
   uv sync
   ```

5. **Create the data folder** `Documents\weighbridge\scans` and put the scanned PDFs there.

6. **Desktop shortcuts**: in the `weighbridge` folder, right-click `read.bat` →
   *Show more options* → *Send to* → *Desktop (create shortcut)*. Do the same for `split.bat`.

## Daily use

| Shortcut    | What it does |
|-------------|--------------|
| `read.bat`  | Reads every PDF in `Documents\weighbridge\scans` and writes `results-YYYY-MM-DD.xlsx` to `Documents\weighbridge`. |
| `split.bat` | For every row of the *daily* sheet of `check-split.xlsx`, finds the Kayıt no's check page in the *Results* sheet and puts it into `Documents\weighbridge\bills\<column N> - <pages>.pdf`, in daily-sheet order. Every file named in the daily sheet is rebuilt from scratch; other files are left alone. Any problem (Kayıt not in Results, no check page, missing scan, empty name) stops split before a PDF changes. |
| `merge.bat` | Asks for a folder, joins daily PDFs `<name> - YYYYMMDD - <pages>.pdf` with the same name into `<name> - <first>-<last> - <total pages>.pdf` and moves the daily files to its `daily` subfolder. Running again appends new daily files. |
| `train.bat` | Rebuilds the digit model `src/weighbridge/digit_templates.npz` (maintainer only; commit the result). |

The window stays open when the program ends — if something goes wrong, the error is shown there.

### Folder rules

- Folders named `only bills`: every page is a weighbridge check.
- Any other folder: odd pages are quarry tickets, each followed by its weighbridge check on
  the next page. Such PDFs must have an even page count; the program waits until they are fixed.

## Updating

```powershell
cd $HOME\weighbridge
git pull
```

## Command line

```powershell
uv run read  [INPUT_DIR] [--out OUTPUT_DIR] [--workers N]
uv run split [--results WORKBOOK] [--input-dir DIR] [--out OUTPUT_DIR]
uv run train [INPUT_DIR]
```

Defaults: input `Documents\weighbridge\scans`, output `Documents\weighbridge`
(the real Documents folder, including OneDrive redirection).
