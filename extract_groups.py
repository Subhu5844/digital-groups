#!/usr/bin/env python3
"""
extract_groups.py

Usage examples:
    python extract_groups.py --file input/Input-Data.xlsx
    python extract_groups.py --file input/Input-Data.xlsx --col "Additional comments" --keyword "Groups" --out output/output.txt
"""

import re
import argparse
from pathlib import Path
from collections import Counter
import pandas as pd

DEFAULT_COLUMN_CANDIDATES = ["Additional comments", "comments and worknotes", "Comments", "Worknotes"]

def find_column(df, preferred_col=None):
    if preferred_col and preferred_col in df.columns:
        return preferred_col
    for c in DEFAULT_COLUMN_CANDIDATES:
        if c in df.columns:
            return c
    # fallback: try to find a column containing 'comment' (case-insensitive)
    for c in df.columns:
        if "comment" in c.lower() or "worknote" in c.lower() or "worknote" in c.lower():
            return c
    # if still not found, return first column
    return df.columns[0]

def extract_groups_from_text(text, keyword="Groups"):
    """
    Find pattern like: Groups : [code]<I>group1, group2</I>[/code]
    Returns list of groups (trimmed), or [].
    """
    if not isinstance(text, str):
        return []
    # look for "keyword" optionally followed by whitespace and colon
    # make regex flexible about case and spaces
    # capture everything between <I> and </I> inside [code] ... [/code]
    pattern = rf"{re.escape(keyword)}\s*:\s*\[code\]\s*<I>(.*?)</I>\s*\[/code\]"
    match = re.search(pattern, text, flags=re.IGNORECASE | re.DOTALL)
    if not match:
        return []
    inner = match.group(1)
    # split on commas (supports multiple groups), then strip whitespace
    parts = [p.strip() for p in inner.split(",") if p.strip()]
    return parts

def extract_from_file(path, keyword="Groups", column_name=None):
    path = Path(path)
    if not path.exists(): 
        raise FileNotFoundError(f"File not found: {path}")
    # pandas will use openpyxl for .xlsx
    df = pd.read_excel(path)
    col = find_column(df, preferred_col=column_name)
    all_groups = []
    for idx, cell in df[col].items():
        groups = extract_groups_from_text(cell, keyword=keyword)
        if groups:
            all_groups.extend(groups)
    counter = Counter(all_groups)
    return counter, col

def write_output(counter: Counter, out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    # text output
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("Group_name\tNumber_of_occurrences\n")
        for g, cnt in counter.most_common():
            f.write(f"{g}\t{cnt}\n")
    # also write CSV for convenience
    csv_path = out_path.with_suffix(".csv")
    with open(csv_path, "w", encoding="utf-8") as f:
        f.write("Group_name,Number_of_occurrences\n")
        for g, cnt in counter.most_common():
            # escape double quotes if any
            g_escaped = '"' + g.replace('"', '""') + '"'
            f.write(f"{g_escaped},{cnt}\n")
    return out_path, csv_path

def main():
    parser = argparse.ArgumentParser(description="Extract groups from an Excel file.")
    parser.add_argument("--file", "-f", required=True, help="Path to input Excel file (.xlsx)")
    parser.add_argument("--keyword", "-k", default="Groups", help="Keyword to look for (default 'Groups')")
    parser.add_argument("--col", "-c", default=None, help="Column name containing comments. If omitted, script searches common names.")
    parser.add_argument("--out", "-o", default="output/output.txt", help="Output text file path (tab separated). Also creates a CSV alongside.")
    args = parser.parse_args()

    counter, used_col = extract_from_file(args.file, keyword=args.keyword, column_name=args.col)
    out_path, csv_path = write_output(counter, Path(args.out))

    print(f"\nInput file: {args.file}")
    print(f"Used column: {used_col}")
    print(f"Wrote text output: {out_path}")
    print(f"Wrote csv output: {csv_path}")
    print("\nTop groups:")
    for g, cnt in counter.most_common(20):
        print(f"  {g}  —  {cnt}")
    if not counter:
        print("No groups found. Try another keyword or check the column name.")

if __name__ == "__main__":
    main()
