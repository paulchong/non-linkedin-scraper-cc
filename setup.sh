#!/bin/bash
# Setup script for LinkedIn scraper - creates isolated virtual environment

set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

echo "Setting up virtual environment..."

# Create virtual environment
python3 -m venv .venv

# Activate it
source .venv/bin/activate

# Upgrade pip
pip install --upgrade pip

# Install dependencies
pip install -r requirements.txt

# Install Playwright browsers
playwright install chromium

echo ""
echo "Setup complete!"
echo ""
echo "To run the scraper:"
echo "  cd $SCRIPT_DIR"
echo "  source .venv/bin/activate"
echo "  python scraper.py"
