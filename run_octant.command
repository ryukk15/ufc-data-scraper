#!/bin/zsh

# Go to the OCTANT scraper project folder.
cd "/Users/morpheus/Dev/projects/octant/ufc-stat-scraper" || exit 1

# Use the local virtual environment if it exists.
if [ -f ".venv/bin/activate" ]; then
  source ".venv/bin/activate"
fi

# Run the full OCTANT data update.
if command -v python >/dev/null 2>&1; then
  python run_all.py
else
  python3 run_all.py
fi

echo
echo "Press Enter to close this window."
read
