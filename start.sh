#!/bin/bash
# ── Job Tracker App — Start Script ────────────────────────────────────────────
set -e
cd "$(dirname "$0")"

echo ""
echo "=================================================="
echo "  🚀 Job Tracker App"
echo "=================================================="

# Check Python version
python3 --version || { echo "❌ Python 3 not found. Install from https://python.org"; exit 1; }

# Create virtual environment if needed
if [ ! -d ".venv" ]; then
  echo ""
  echo "📦 Creating virtual environment..."
  python3 -m venv .venv
fi

# Activate venv
source .venv/bin/activate

# Install deps
echo ""
echo "📦 Installing dependencies (first run may take a minute)..."
pip install -q -r requirements.txt

# Create outputs dir
mkdir -p outputs

echo ""
echo "✅ All dependencies installed!"
echo ""
echo "  Open your browser at: http://localhost:8888"
echo ""
echo "=================================================="
echo ""

# Launch app
python3 app.py
