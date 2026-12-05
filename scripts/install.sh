#!/bin/bash

# ============================================================================
# SAKURA CHART - Automated Installation Script for macOS/Linux
# ============================================================================

PROJECT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$PROJECT_DIR" || exit 1

echo ""
echo "==================================================================="
echo "    SAKURA CHART - Automated Installation (macOS/Linux)"
echo "==================================================================="
echo ""

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "ERROR: Python 3 is not installed"
    echo "Please install Python 3.8+ from https://www.python.org/"
    exit 1
fi

echo "[1/5] Python detected:"
python3 --version
echo ""

# Create virtual environment
echo "[2/5] Creating virtual environment..."
python3 -m venv venv
if [ $? -ne 0 ]; then
    echo "ERROR: Failed to create virtual environment"
    exit 1
fi
echo "Virtual environment created successfully!"
echo ""

# Activate virtual environment
echo "[3/5] Activating virtual environment..."
source venv/bin/activate
if [ $? -ne 0 ]; then
    echo "ERROR: Failed to activate virtual environment"
    exit 1
fi
echo "Virtual environment activated!"
echo ""

# Upgrade pip
echo "[4/5] Upgrading pip..."
python -m pip install --upgrade pip
if [ $? -ne 0 ]; then
    echo "WARNING: Failed to upgrade pip, continuing anyway..."
fi
echo ""

# Install requirements
echo "[5/5] Installing required packages..."
echo "This may take a few minutes..."
pip install -r requirements.txt
if [ $? -ne 0 ]; then
    echo "ERROR: Failed to install packages"
    echo "Please check your internet connection and try again"
    exit 1
fi
echo ""

echo "==================================================================="
echo "    Installation Complete!"
echo "==================================================================="
echo ""
echo "To run Sakura Chart:"
echo ""
echo "1. Open Terminal in this directory"
echo "2. Run: source venv/bin/activate"
echo "3. Run: streamlit run app.py"
echo ""
echo "The app will open automatically at: http://localhost:8501"
echo ""
echo "For detailed usage instructions, see: docs/guides/HƯỚNG_DẪN_SỬ_DỤNG.md"
echo ""
