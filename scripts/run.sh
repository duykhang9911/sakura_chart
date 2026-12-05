#!/bin/bash

# ============================================================================
# SAKURA CHART - Quick Launch Script for macOS/Linux
# ============================================================================

PROJECT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$PROJECT_DIR" || exit 1

echo ""
echo "==================================================================="
echo "    SAKURA CHART - Khảo sát Khoa học Dữ liệu"
echo "==================================================================="
echo ""

# Check if virtual environment exists
if [ ! -f "venv/bin/activate" ]; then
    echo "ERROR: Virtual environment not found!"
    echo "Please run ./scripts/install.sh first to set up the environment"
    exit 1
fi

# Activate virtual environment
source venv/bin/activate

# Start Streamlit
echo ""
echo "Launching Sakura Chart..."
echo ""
echo "The application will open in your default browser at:"
echo "http://localhost:8501"
echo ""
echo "To stop the server, press Ctrl+C"
echo ""
echo "==================================================================="
echo ""

streamlit run app.py
