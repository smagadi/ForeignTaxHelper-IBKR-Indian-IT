#!/bin/bash

set -e

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$PROJECT_DIR"

if [ ! -d ".venv" ]; then
    echo "Creating virtual environment..."
    python3 -m venv .venv
fi

source .venv/bin/activate

echo "Installing dependencies..."
python -m pip install -r requirements.txt

echo "Generating tax report..."
python generate_tax_report.py

echo "Report created: $PROJECT_DIR/output/FICO_IBKR_Tax_Breakdown.xlsx"
