import FreeSimpleGUI as sg
import threading
import inspect
import time
import re
import pandas as pd
import tempfile
import os
import sys

from brazoria import BR_download_files
from san_patricio import SP_download_files
from webb import WB_download_files
from winkler import WK_download_files
from harris_goose_creek import HA_GC_download_files
from webb_notices import WB_NO_download_files
from harris import HA_download_files
from reeves_notices import RV_download_files
from reeves_bills import RV_B_download_files
from jefferson import JF_download_files

from east_baton_rouge_bills import EBR_B_download_files


# ── Pattern helpers ────────────────────────────────────────────────────────────

def parse_pattern(pattern: str):
    """'SDA-DSADA-DASDAA' → ('-', [3, 5, 6])"""
    delimiters = re.findall(r'[^a-zA-Z0-9]+', pattern)
    if not delimiters:
        return None, [len(pattern)]
    delimiter = delimiters[0]
    segments = re.split(re.escape(delimiter), pattern)
    lengths = [len(s) for s in segments]
    return delimiter, lengths


def format_account(account, pattern: str) -> str:
    if not pattern or not pattern.strip():
        return str(account)
    delimiter, lengths = parse_pattern(pattern)
    s = str(account)
    parts = []
    idx = 0
    for length in lengths:
        parts.append(s[idx:idx + length])
        idx += length
    if idx < len(s):
        parts[-1] += s[idx:]
    return delimiter.join(parts) if delimiter else "".join(parts)


def apply_pattern_to_file(county_file: str, pattern: str) -> str:
    """
    Lee el Excel, aplica el pattern a la columna de cuentas,
    guarda un archivo temporal y devuelve su path.
    Si no hay pattern o no encuentra la columna, devuelve el archivo original.
    """
    if not pattern or not pattern.strip():
        return county_file

    # dtype=str keeps the leading zeros. All the sheets, because some counties read theirs by name
    try:
        sheets = pd.read_excel(county_file, engine="calamine", sheet_name=None, dtype=str)
    except Exception:
        sheets = pd.read_excel(county_file, sheet_name=None, dtype=str)

    applied = False
    for df in sheets.values():
        col = next((c for c in df.columns if "collector account" in str(c).lower()), None)
        if col is not None:
            df[col] = df[col].apply(
                lambda s: format_account(s.strip(), pattern.strip()) if pd.notnull(s) and s.strip() else None
            )
            applied = True

    if not applied:
        print("⚠ 'Collector Account' column not found — pattern not applied")
        return county_file

    tmp = tempfile.NamedTemporaryFile(
        suffix=".xlsx", prefix="_pbar_tmp_", delete=False
    )
    tmp.close()
    with pd.ExcelWriter(tmp.name) as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
    return tmp.name


# ── Maps por state → type (Bills / Notices) ─────────────────────────────────────
# Agregar un nuevo state es agregar una entrada acá, con sus propios
# diccionarios de Bills/Notices. Si un state no tiene Notices, se puede
# dejar el diccionario vacío ({}).

MAPS = {
    'TX': {
        'Bills': {
            'Brazoria': BR_download_files,
            'Harris': HA_download_files,
            'Harris Goose Creek': HA_GC_download_files,
            'Jefferson': JF_download_files,
            'San Patricio': SP_download_files,
            'Webb': WB_download_files,
            'Winkler': WK_download_files,
            'Reeves': RV_B_download_files,
        },
        'Notices': {
            'Webb Notices': WB_NO_download_files,
            'Reeves Notices': RV_download_files,
        },
    },
    'LA': {
        'Bills': {
            'East Baton Rouge': EBR_B_download_files,
        },
        'Notices': {},
    },
}


# ── Progress ───────────────────────────────────────────────────────────────────

# Every module prints one of these lines per account
PROGRESS_LINES = {
    "✓ Downloaded": "downloaded",
    "✔ PDF already exists": "existing",
    "✘ Not found": "missing",
}

# Same rules the modules use to read the accounts, to know the total before starting
COUNTY_SHEETS = {'Harris': 'HARRIS COUNTY', 'Harris Goose Creek': 'GOOSE CREEK'}
COUNTIES_BY_COMPANY = ('East Baton Rouge', 'Jefferson')


class ProgressWriter:
    """Passes the text to the console and reports each finished account."""

    def __init__(self, console, on_account):
        self.console = console
        self.on_account = on_account

    def write(self, text):
        self.console.write(text)
        for prefix, result in PROGRESS_LINES.items():
            if text.startswith(prefix):
                self.on_account(result)

    def flush(self):
        self.console.flush()


def count_accounts(file, county):
    """Accounts the module is going to process. None if the file can't be read (the module shows the error)."""
    options = {'sheet_name': COUNTY_SHEETS.get(county, 0), 'dtype': str}
    try:
        try:
            df = pd.read_excel(file, engine="calamine", **options)
        except Exception:
            df = pd.read_excel(file, **options)

        col = next(c for c in df.columns if "collector account" in str(c).lower())
        keys = [col]
        if county in COUNTIES_BY_COMPANY:
            keys += [c for c in df.columns
                     if any(k in str(c).lower() for k in ("company code", "booking ru", "company name"))]

        df = df[keys].apply(lambda c: c.str.strip())
        df = df[df[col].notna() & (df[col] != "")]
        return len(df.drop_duplicates())
    except Exception:
        return None


# ── GUI ────────────────────────────────────────────────────────────────────────

sg.theme('Reddit')

frame_layout = [[sg.Multiline("", size=(100, 20), autoscroll=True, reroute_stdout=True, reroute_stderr=True)]]

layout = [

        [sg.Text("Select county file:   "),
        sg.Input(key="-COUNTYFILE-", readonly=True, size=(55,5)),
        sg.FileBrowse()],

        [sg.Text("Select output folder:"),
        sg.Input(key="-OUTPUT-", readonly=True, size=(55,5)),
        sg.FolderBrowse()],

        [sg.Text("State:  "),
        sg.Combo(list(MAPS.keys()), size=(10, 7), key='-STATE-', default_value='TX', readonly=True, enable_events=True)],

        [sg.Text("Type:   "),
        sg.Radio('Bills', "TYPE", default=True, key='-BILLS-', enable_events=True),
        sg.Radio('Notices', "TYPE", key='-NOTICES-', enable_events=True)],

        [sg.Text("Select county"),
        sg.Combo(list(MAPS['TX']['Bills'].keys()), size=(17, 7), key='-COUNTY-', default_value='', readonly=True, pad=(5,5))],

        [sg.Text("Insert account pattern"),
        sg.Input(key="-PATTERN-", readonly=False, size=(25,5))],

        [sg.Text("Tax year (optional)"),
        sg.Input(key="-TAXYEAR-", readonly=False, size=(8,5)),
        sg.Text("empty = as always", text_color="gray")],

        [sg.Frame("Output console", frame_layout)],

        [sg.ProgressBar(100, orientation='h', size=(40, 16), key='-BAR-', expand_x=True)],

        [sg.Text("", key='-PROGRESSTEXT-', expand_x=True)],

        [sg.Button("Run")],

        [sg.Text('', pad=(5, 5))],

        [sg.Button("Exit")]]


window = sg.Window('PBAR', layout, resizable=True, size = (700,760), finalize=True)

sys.stdout = ProgressWriter(sys.stdout, lambda result: window.write_event_value('-ACCOUNT-', result))


running = False
progress = {}


def current_type(values):
    return 'Bills' if values['-BILLS-'] else 'Notices'


def refresh_county_list(window, values):
    state = values['-STATE-']
    type_ = current_type(values)
    counties = list(MAPS[state][type_].keys())
    window['-COUNTY-'].update(values=counties, value='')


def show_progress(window, prefix=""):
    done = sum(progress[r] for r in PROGRESS_LINES.values())
    total = progress['total']
    if total is not None and done > total:
        total = done

    text = f"{done}/{total}" if total is not None else f"{done}"
    text += f"   ✓ {progress['downloaded']} downloaded   ✔ {progress['existing']} already existed   ✘ {progress['missing']} missing"

    # The PDFs that already existed take no time, so they don't count for the estimate
    worked = progress['downloaded'] + progress['missing']
    if not prefix and total is not None and worked >= 3 and done < total:
        left = int((time.time() - progress['start']) / worked * (total - done))
        text += f"   ~{left // 60}m {left % 60}s left"

    window['-PROGRESSTEXT-'].update(prefix + text)
    window['-BAR-'].update(current_count=done if total else 0, max=total or 100)


def start_run(window, run):
    global running
    running = True
    progress.update(total=None, downloaded=0, existing=0, missing=0, start=time.time())
    show_progress(window, "Starting...   ")
    threading.Thread(target=run_process, args=run, daemon=True).start()


def accepts_tax_year(download_fn):
    return "tax_year" in inspect.signature(download_fn).parameters


def run_process(download_fn, county, county_file, output_folder, pattern, tax_year):
    start_time = time.time()
    tmp_file = None
    finished = False

    try:
        print(f"Starting process for {county}")

        processed_file = apply_pattern_to_file(county_file, pattern)
        if processed_file != county_file:
            tmp_file = processed_file

        window.write_event_value('-TOTAL-', count_accounts(processed_file, county))

        options = {}
        if tax_year:
            if accepts_tax_year(download_fn):
                options['tax_year'] = tax_year
                print(f"Tax year {tax_year}: accounts without a {tax_year} statement go to the missing list")
            else:
                print(f"⚠ {county} does not check the tax year yet: it downloads as always")

        df = download_fn(file=processed_file, output_folder=output_folder, **options)

        if df is not None:
            finished = True
            print("=" * 30)
            print("MISSING ACCOUNTS")
            print("=" * 30)
            reasons = df['Reason'] if 'Reason' in df.columns else [None] * len(df)
            for acc, reason in zip(df['Missing Accounts'], reasons):
                print(f"  · {acc}" + (f" — {reason}" if isinstance(reason, str) and reason else ""))
            print(f"\nTotal: {len(df)} accounts")
            print("=" * 30)

    except Exception as e:
        print(f"❌ Unexpected error: {e}")

    finally:
        total = time.time() - start_time
        minutes, seconds = int(total // 60), int(total % 60)
        print(f"Process finished for {county}")
        print(f"Total runtime: {minutes}m {seconds}s")
        print("-----------------------------------------------------")
        if tmp_file and os.path.exists(tmp_file):
            try:
                os.remove(tmp_file)
            except Exception:
                pass

        window.write_event_value('-DONE-', finished)

while True:
    event, values = window.read()

    if event in (sg.WIN_CLOSED, 'Exit'):
        break

    if event in ('-STATE-', '-BILLS-', '-NOTICES-'):
        refresh_county_list(window, values)

    if event == 'Run':
        state         = values['-STATE-']
        type_         = current_type(values)
        county        = values['-COUNTY-']
        county_file   = values['-COUNTYFILE-']
        output_folder = values['-OUTPUT-']
        pattern       = values['-PATTERN-'].strip()
        tax_year      = values['-TAXYEAR-'].strip()

        if running:
            print("⚠ Process already running.")
        elif not county or not county_file or not output_folder:
            print("⚠ Please select county, file and output folder.")
        elif tax_year and not re.fullmatch(r"20\d\d", tax_year):
            print("⚠ Tax year must be a year like 2026 (or empty).")
        else:
            fn = MAPS[state][type_][county]
            start_run(window, (fn, county, county_file, output_folder, pattern, int(tax_year) if tax_year else None))

    if event == '-TOTAL-':
        progress['total'] = values['-TOTAL-']
        show_progress(window)

    if event == '-ACCOUNT-':
        progress[values['-ACCOUNT-']] += 1
        show_progress(window)

    if event == '-DONE-':
        running = False
        show_progress(window, "Finished   " if values['-DONE-'] else "Did not finish, see the console   ")

window.close()
