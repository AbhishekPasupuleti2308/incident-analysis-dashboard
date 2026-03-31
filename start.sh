#!/bin/bash

# Incident Analysis Dashboard - Startup Script

echo "=========================================="
echo "Incident Data Analysis Dashboard"
echo "=========================================="
echo ""

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "Error: Python 3 is not installed"
    echo "Please install Python 3.8 or higher"
    exit 1
fi

echo "Python version:"
python3 --version
echo ""

# Check if virtual environment exists
if [ ! -d "venv" ]; then
    echo "Creating virtual environment..."
    python3 -m venv venv
    echo "Virtual environment created!"
    echo ""
fi

# Activate virtual environment
echo "Activating virtual environment..."
source venv/bin/activate

# Install/upgrade dependencies
echo "Installing dependencies..."
pip install --upgrade pip
pip install -r requirements.txt
echo ""

# Check for API key
if [ -z "$ANTHROPIC_API_KEY" ]; then
    echo "=========================================="
    echo "WARNING: ANTHROPIC_API_KEY not set!"
    echo "=========================================="
    echo ""
    echo "The LLM features require an Anthropic API key."
    echo "You can set it by running:"
    echo "  export ANTHROPIC_API_KEY='your_api_key_here'"
    echo ""
    echo "Get your API key from: https://console.anthropic.com/"
    echo ""
    read -p "Press Enter to continue without LLM features, or Ctrl+C to exit and set the API key..."
fi

# Create necessary directories
mkdir -p uploads templates

# Check if templates/index.html exists
if [ ! -f "templates/index.html" ]; then
    echo "Error: templates/index.html not found"
    echo "Please ensure all files are in the correct location"
    exit 1
fi

echo ""
echo "=========================================="
echo "Starting Flask Application..."
echo "=========================================="
echo ""
echo "The dashboard will be available at:"
echo "  http://localhost:5000"
echo ""
echo "Press Ctrl+C to stop the server"
echo ""

# Start Flask app
python3 app.py
