import os
import sys
from typing import List, Tuple, Optional

try:
    import openpyxl
except Exception:
    openpyxl = None

try:
    import pandas as pd
except Exception:
    pd = None


def normalise_var_name(v: str) -> str:
    if not v:
        return ""
    v = v.strip()
    if v.startswith("<") and v.endswith(">"):
        v = v[1:-1]
    return v.strip()


def read_xlsx_first_two_rows(path: str) -> Tuple[List[str], List[str]]:
    """Return (headers, first_row).

    If the sheet has at least two rows, row1 = headers and row2 = first_row.
    If only one row present, treat it as data (no headers) and return headers=[] and first_row=row1.
    """
    path_l = path.lower()
    if not path_l.endswith(('.xls', '.xlsx')):
        raise ValueError("Only Excel files (.xls/.xlsx) are supported by this script.")

    if openpyxl is not None:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        try:
            row1 = next(rows)
        except StopIteration:
            return [], []
        try:
            row2 = next(rows)
        except StopIteration:
            return [], ["" if v is None else str(v) for v in row1]
        headers = ["" if v is None else str(v) for v in row1]
        first_row = ["" if v is None else str(v) for v in row2]
        return headers, first_row

    if pd is not None:
        df = pd.read_excel(path, engine=None)
        if df.shape[0] == 0:
            return [str(c) for c in df.columns.tolist()], []
        if df.shape[0] == 1:
            row = df.iloc[0].fillna("").astype(str).tolist()
            return [], row
        headers = [str(c) for c in df.columns.tolist()]
        first_row = df.iloc[0].fillna("").astype(str).tolist()
        return headers, first_row

    raise RuntimeError("No Excel reader available. Install openpyxl or pandas.")


def read_xlsx_all_rows(path: str) -> Tuple[List[str], List[List[str]]]:
    """Return (headers, rows) where rows is list of lists for every data row after header.

    If the sheet only has a single row, treat it as a data row with empty headers.
    """
    path_l = path.lower()
    if not path_l.endswith(('.xls', '.xlsx')):
        raise ValueError("Only Excel files (.xls/.xlsx) are supported by this script.")

    if openpyxl is not None:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        try:
            first = next(rows_iter)
        except StopIteration:
            return [], []
        try:
            second = next(rows_iter)
        except StopIteration:
            # only one row -> data-only
            return [], [["" if v is None else str(v) for v in first]]
        # has at least two rows: treat first as headers
        headers = ["" if v is None else str(v) for v in first]
        rows = [["" if v is None else str(v) for v in second]]
        for r in rows_iter:
            rows.append(["" if v is None else str(v) for v in r])
        return headers, rows

    if pd is not None:
        df = pd.read_excel(path, engine=None)
        if df.shape[0] == 0:
            return [str(c) for c in df.columns.tolist()], []
        if df.shape[0] == 1:
            row = df.iloc[0].fillna("").astype(str).tolist()
            return [], [row]
        headers = [str(c) for c in df.columns.tolist()]
        rows = df.fillna("").astype(str).values.tolist()
        return headers, rows

    raise RuntimeError("No Excel reader available. Install openpyxl or pandas.")


def list_xlsx_files(directory: str) -> List[str]:
    files = []
    for f in sorted(os.listdir(directory)):
        full = os.path.join(directory, f)
        if os.path.isfile(full) and f.lower().endswith(('.xls', '.xlsx')):
            files.append(f)
    return files


def choose_file(prompt: str, directory: str = '.', default: Optional[str] = None) -> str:
    choices = list_xlsx_files(directory)
    print(f"\nCurrent directory: {os.path.abspath(directory)}")
    if not choices:
        print("No Excel files found in current directory.")
        return input(f"{prompt} (enter full filename): ").strip()
    for i, name in enumerate(choices, start=1):
        print(f"  {i}. {name}")
    if default and default in choices:
        sel = input(f"{prompt} [default {choices.index(default)+1}]: ").strip()
    else:
        sel = input(f"{prompt} (choose number or enter filename): ").strip()
    if sel == "" and default and default in choices:
        return os.path.join(directory, default)
    if sel.isdigit():
        idx = int(sel) - 1
        if 0 <= idx < len(choices):
            return os.path.join(directory, choices[idx])
    return os.path.join(directory, sel)


def build_replacements(run_headers: List[str], run_row: List[str], user_headers: List[str], user_row: List[str]) -> dict:
    replacements: dict = {}

    for i, val in enumerate(run_row, start=1):
        replacements[f"<var{i}>"] = val

    if run_headers:
        for i, h in enumerate(run_headers):
            h_str = str(h)
            val = run_row[i] if i < len(run_row) else ""
            replacements[h_str] = val
            replacements[f"<{h_str}>"] = val

    for i, h in enumerate(user_headers):
        h_str = str(h)
        val = user_row[i] if i < len(user_row) else ""
        replacements[h_str] = val
        replacements[f"<{h_str}>"] = val

    return replacements


def main() -> None:
    cwd = os.getcwd()
    # colored instructions (ANSI escape sequences)
    BLUE = "\033[1;34m"
    GREEN = "\033[1;32m"
    YELLOW = "\033[1;33m"
    RESET = "\033[0m"

    print(f"{BLUE}\nStep 1 — XLSX to Message CSV (simplified){RESET}")
    print(f"{GREEN}Usage:{RESET} This script reads two Excel files and a message template, maps columns, and outputs a CSV with Phone Number and Message.")
    print(f"{YELLOW}You will be asked:{RESET} which run column maps to Branch Code, which user column is Branch Code (for joining), how many vars to use, and mapping for each var as 'run,N' or 'user,N'.")
    print(f"{GREEN}Output:{RESET} a CSV named 'step1_output.csv' in the current folder with headers: Phone Number,Message\n")

    print("Step 1 — simplified XLSX mapping and single-message generation")
    run_file = choose_file("Select run data file (XLSX)", directory=cwd)
    user_file = choose_file("Select user/employee data file (XLSX)", directory=cwd)

    msg_default = "message.txt"
    print(f"\nCurrent directory: {os.path.abspath(cwd)}")
    msg_choice = input(f"Select message template (default: {msg_default}): ").strip()
    msg_file = os.path.join(cwd, msg_choice) if msg_choice else os.path.join(cwd, msg_default)

    if not os.path.exists(run_file):
        print(f"Run file not found: {run_file}")
        return
    if not os.path.exists(user_file):
        print(f"User file not found: {user_file}")
        return
    if not os.path.exists(msg_file):
        print(f"Message template not found: {msg_file}")
        return

    run_headers, run_rows = read_xlsx_all_rows(run_file)
    user_headers, user_rows = read_xlsx_all_rows(user_file)

    # show run file columns for user's reference
    print("\nRun file columns:")
    if run_headers:
        for i, h in enumerate(run_headers, start=1):
            print(f"  {i}: {h}")
    else:
        # show a reasonable count based on first row length
        if run_rows:
            for i in range(1, len(run_rows[0]) + 1):
                print(f"  {i}")
        else:
            print("  (no data rows found in run file)")

    # 1) Ask which run column maps to Branch Code (concise prompt)
    while True:
        s = input("\nRun column for Branch Code: ").strip()
        if not s.isdigit():
            print("Please enter a valid integer column number.")
            continue
        branch_col = int(s)
        max_run_cols = len(run_rows[0]) if run_rows else 0
        if branch_col < 1 or branch_col > max_run_cols:
            print(f"Enter a number between 1 and {max_run_cols}")
            continue
        break

    # 1b) Ask which user column holds Branch Code (for joining)
    print("\nUser file columns:")
    if user_headers:
        for i, h in enumerate(user_headers, start=1):
            print(f"  {i}: {h}")
    else:
        if user_rows:
            for i in range(1, len(user_rows[0]) + 1):
                print(f"  {i}")
        else:
            print("  (no data rows found in user file)")

    while True:
        s2 = input("User column for Branch Code: ").strip()
        if not s2.isdigit():
            print("Please enter a valid integer column number.")
            continue
        user_branch_col = int(s2)
        max_user_cols = len(user_rows[0]) if user_rows else 0
        if user_branch_col < 1 or user_branch_col > max_user_cols:
            print(f"Enter a number between 1 and {max_user_cols}")
            continue
        break

    # 2) Ask how many vars to use and mapping of each to run columns
    while True:
        s = input("How many vars will you use? ").strip()
        if not s.isdigit():
            print("Please enter a valid integer.")
            continue
        n_vars = int(s)
        if n_vars < 0:
            print("Enter 0 or a positive integer.")
            continue
        break

    var_map = {}
    var_sources = {}
    for i in range(1, n_vars + 1):
        while True:
            p = input(f"Enter mapping for var{i} as 'run, N' or 'user, N' (or just N to default to run): ").strip()
            if not p:
                print("Please enter a mapping like 'run, 4' or 'user, 3'.")
                continue
            parts = [x.strip() for x in p.split(',')]
            if len(parts) == 1:
                # only a number given -> default to run
                src = 'run'
                num = parts[0]
            else:
                src = parts[0].lower()
                num = parts[1]
            if not num.isdigit():
                print("Column must be an integer. Try again.")
                continue
            c = int(num)
            if src not in ('run', 'user'):
                print("Source must be 'run' or 'user'.")
                continue
            max_len = (len(run_rows[0]) if run_rows else 0) if src == 'run' else (len(user_rows[0]) if user_rows else 0)
            if c < 1 or c > max_len:
                print(f"Enter a column number between 1 and {max_len} for {src} file.")
                continue
            # use first data row as example for display/mapping
            if src == 'run':
                val = run_rows[0][c - 1] if run_rows and c - 1 < len(run_rows[0]) else ""
            else:
                val = user_rows[0][c - 1] if user_rows and c - 1 < len(user_rows[0]) else ""
            var_map[f"var{i}"] = val
            var_sources[f"var{i}"] = (src, c)
            break

    # show an example value for branch from first run row (if available)
    branch_example = run_rows[0][branch_col - 1] if run_rows and branch_col - 1 < len(run_rows[0]) else ""

    # Save var mapping definitions (source and column) in var_sources; we'll use them per row

    # Show a summary of mappings
    print("\nMappings:")
    print(f"  Branch Code <- run column {branch_col} -> '{branch_example}'")
    for k, v in var_map.items():
        src, c = var_sources.get(k, ('run', '?'))
        print(f"  {k} <- {src} column {c} -> '{v}'")

    # Read message template and create a single message (first user row)
    with open(msg_file, "r", encoding="utf-8") as f:
        message = f.read()

    # Build a lookup for user rows by branch code value (string compare)
    user_lookup = {}
    for ur in user_rows:
        key = ur[user_branch_col - 1] if user_branch_col - 1 < len(ur) else ""
        key = str(key).strip()
        if key not in user_lookup:
            user_lookup[key] = ur

    output_rows = []
    # For each run row, generate message
    for rr in run_rows:
        run_key = rr[branch_col - 1] if branch_col - 1 < len(rr) else ""
        run_key = str(run_key).strip()
        matched_user = user_lookup.get(run_key)

        # Prepare replacements for this row
        rmap = {}
        # map Branch Code
        rmap["<Branch Code>"] = run_key
        rmap["Branch Code"] = run_key
        # run header mapping
        if run_headers and 1 <= branch_col <= len(run_headers):
            hdr = str(run_headers[branch_col - 1])
            rmap[f"<{hdr}>"] = run_key
            rmap[hdr] = run_key

        # vars
        for var, (src, c) in var_sources.items():
            if src == 'run':
                val = rr[c - 1] if c - 1 < len(rr) else ""
            else:
                if matched_user:
                    val = matched_user[c - 1] if c - 1 < len(matched_user) else ""
                else:
                    val = ""
            rmap[f"<{var}>"] = val
            rmap[f"${var}"] = val
            rmap[var] = val

        # user headers placeholders
        if matched_user and user_headers:
            for i, h in enumerate(user_headers, start=1):
                ph = str(h)
                val = matched_user[i - 1] if i - 1 < len(matched_user) else ""
                rmap[f"<{ph}>"] = val
                rmap[ph] = val

        # make message copy and replace
        msg = message
        for ph in sorted(rmap.keys(), key=lambda s: -len(s)):
            if ph and ph in msg:
                msg = msg.replace(ph, str(rmap[ph]))

        # get phone number from matched_user: try to detect Phone Number header
        phone = ""
        phone_header_index = None
        if user_headers:
            for idx, hh in enumerate(user_headers):
                if 'phone' in str(hh).lower():
                    phone_header_index = idx
                    break
        if phone_header_index is not None and matched_user:
            phone = matched_user[phone_header_index]
        else:
            # if no header found, try to ask user once (but here we'll leave blank)
            phone = ""

        output_rows.append([phone, msg])

    # write CSV
    out_path = os.path.join(cwd, 'step1_output.csv')
    import csv as _csv
    with open(out_path, 'w', newline='', encoding='utf-8') as outf:
        writer = _csv.writer(outf)
        writer.writerow(['Phone Number', 'Message'])
        for r in output_rows:
            writer.writerow(r)

    print(f"\nWrote {len(output_rows)} messages to {out_path}")


if __name__ == "__main__":
    main()
#