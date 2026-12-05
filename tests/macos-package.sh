#!/bin/bash
set -euo pipefail

package=$1
test_root=$(mktemp -d)
trap 'rm -rf -- "$test_root"' EXIT
unzip -q "$package" -d "$test_root"
mv "$test_root/BEMS-Scheduler" "$test_root/Synthetic scheduling block"
cd "$test_root/Synthetic scheduling block"

# A complete package must detect an unreadable requirements file before Python.
chmod 000 requirements.txt
if printf '\n' | bash 'Set Up Scheduler.command' > "$test_root/setup.log" 2>&1; then
  printf 'Setup accepted an unreadable requirements file.\n' >&2
  exit 1
fi
grep -F 'Setup could not read' "$test_root/setup.log"
grep -F 'Privacy & Security' "$test_root/setup.log"
test ! -e .venv
chmod u+r requirements.txt

chmod -x 'Open BEMS Editor.command' 'Run Scheduler.command'
printf 'y\n\n' | bash 'Set Up Scheduler.command'
test -x 'Open BEMS Editor.command'
test -x 'Run Scheduler.command'
test -d inputs
test -d outputs
printf '\n' | bash 'Set Up Scheduler.command' | grep -F 'Setup is already complete'
.venv/bin/python -m unittest discover -s tests
