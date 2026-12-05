#!/bin/bash
# Explicit check or export; outputs are only written after confirmation.
set -euo pipefail
pause() { printf '\nPress Return to close this window... '; read -r _answer || true; }
trap 'status=$?; if (( status != 0 )); then printf "\nScheduler failed (exit %s). Check the message above.\n" "$status" >&2; fi; pause' EXIT
here=$(cd -- "$(dirname -- "$0")" && pwd -P) || exit 1
project="$here"
[[ -f "$project/main.py" && -x "$project/.venv/bin/python" ]] || { printf 'Scheduler setup not found in %s. Run Set Up Scheduler.command in this same folder first.\n' "$project" >&2; exit 1; }
printf 'Config file (default: %s/config.json; or config_f26b3.json): ' "$project"
read -r chosen || exit 1
config=${chosen:-"$project/config.json"}
if [[ "$config" != /* ]]; then config="$project/$config"; fi
[[ -f "$config" ]] || { printf 'Config file not found: %s\n' "$config" >&2; exit 1; }
printf '\n1) Preflight: check inputs and output paths [default]\n2) Check only: solve and validate without exporting\n3) Full run: solve, validate and export\n4) Apply reviewed workbook: validate moves and regenerate all exports\nChoose 1, 2, 3, or 4: '
read -r mode || exit 1
cd -- "$project"
case "$mode" in
  ''|1) "$project/.venv/bin/python" "$project/main.py" --preflight "$config" ;;
  2) printf '\nRunning check only with %s\n\n' "$config"; "$project/.venv/bin/python" "$project/main.py" --check "$config" ;;
  3) printf '\nFull run may overwrite files at the output paths in %s.\nType EXPORT to continue: ' "$config"
     read -r confirm || exit 1
     [[ "$confirm" == EXPORT ]] || { printf 'Canceled; no schedule was run.\n'; exit 0; }
     "$project/.venv/bin/python" "$project/main.py" "$config" ;;
  4) printf 'Press Return to choose the review workbook, or enter its path: '
     read -r reviewed || exit 1
     if [[ -z "$reviewed" ]]; then
       reviewed=$(osascript -e 'POSIX path of (choose file with prompt "Choose the saved review workbook")') || exit 1
     fi
     if [[ ! -f "$reviewed" ]]; then
       reviewed=${reviewed% }
       reviewed=${reviewed//\\ / }
     fi
     [[ -f "$reviewed" ]] || { printf 'Workbook not found: %s\n' "$reviewed" >&2; exit 1; }
     printf 'The validated review will replace the configured outputs. Type EXPORT to continue: '
     read -r confirm || exit 1
     [[ "$confirm" == EXPORT ]] || { printf 'Canceled.\n'; exit 0; }
     "$project/.venv/bin/python" "$project/main.py" --apply-reviewed "$reviewed" "$config" ;;
  *) printf 'Unrecognized choice. Nothing was run.\n' >&2; exit 1 ;;
esac
