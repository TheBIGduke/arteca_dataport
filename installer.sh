#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

export PATH="$HOME/.local/bin:$PATH"

if ! command -v uv >/dev/null 2>&1; then
    echo "Error: 'uv' is not installed or not on PATH." >&2
    echo "Install uv with: curl -LsSf https://astral.sh/uv/install.sh | sh" >&2
    exit 1
fi

if [[ ! -f "requirements.txt" ]]; then
    echo "Error: requirements.txt not found in $SCRIPT_DIR" >&2
    exit 1
fi

VENV_DIR="$SCRIPT_DIR/.venv"

echo "Creating virtual environment with uv at $VENV_DIR..."
uv venv --allow-existing "$VENV_DIR"

echo "Installing dependencies from requirements.txt..."
uv pip install --python "$VENV_DIR/bin/python" -r requirements.txt

echo "Creating input and output directories..."
mkdir -p "$SCRIPT_DIR/input" "$SCRIPT_DIR/output"

echo ""
echo "Installation complete!"
echo "Folders ready:"
echo "  Input:  $SCRIPT_DIR/input"
echo "  Output: $SCRIPT_DIR/output"
echo ""
echo "Next steps:"
echo "  1. Add your customer files (.xlsx, .xls, or .csv) to: $SCRIPT_DIR/input"
echo "  2. Run the converter with:"
echo "       .venv/bin/python convert_customers.py"
echo "     (or activate the environment first with: source .venv/bin/activate)"
echo "  3. Find the converted file at: $SCRIPT_DIR/output/customers_import.csv"
