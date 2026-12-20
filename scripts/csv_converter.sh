#!/usr/bin/env bash

set -euo pipefail

# 1. Validate input arguments
if [ "$#" -lt 1 ]; then
    echo "Usage: $0 <directory_path> [sheet_name]"
    echo "Example: $0 ./relative/path/to/files \"Sheet2\""
    exit 1
fi

# Convert relative or absolute path into a clean absolute directory path
TARGET_DIR="$(cd "$1" 2>/dev/null && pwd)" || {
    echo "Error: Directory '$1' does not exist." >&2
    exit 1
}

SHEET_NAME="${2:-Sheet2}" # Defaults to 'Sheet2' if 2nd argument is omitted

# 2. Check if xlsx2csv is installed
if ! command -v xlsx2csv &> /dev/null; then
    echo "Error: xlsx2csv is not installed or not in PATH." >&2
    exit 1
fi

# Enable nullglob so loop handles directories with no matching .xlsx files gracefully
shopt -s nullglob
files=("$TARGET_DIR"/*.xlsx)

if [ ${#files[@]} -eq 0 ]; then
    echo "No .xlsx files found in '$TARGET_DIR'."
    exit 0
fi

echo "Converting '${SHEET_NAME}' in matching files from '$TARGET_DIR'..."
echo "------------------------------------------------------------"

# 3. Iterate over files and convert
count=0
for input_file in "${files[@]}"; do
    output_file="${input_file%.xlsx}.csv"

    echo "Processing: $(basename "$input_file") -> $(basename "$output_file")"

    if xlsx2csv -n "$SHEET_NAME" "$input_file" "$output_file" 2>/dev/null; then
      echo "loop count ${count}"
      count=$((count + 1))
    else
        echo "  [Warning] Failed or '${SHEET_NAME}' not found in: $(basename "$input_file")" >&2
        [ -f "$output_file" ] && [ ! -s "$output_file" ] && rm -f "$output_file"
    fi
done

echo "------------------------------------------------------------"
echo "Done! Successfully converted $count file(s)."