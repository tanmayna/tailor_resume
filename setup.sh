#!/bin/bash
set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

echo "=== Resume Tailoring Pipeline Setup ==="

# Check Python
if ! command -v python3 &> /dev/null; then
    echo "ERROR: python3 not found. Please install Python 3.9+."
    exit 1
fi
if ! python3 -c 'import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)' &> /dev/null; then
    echo "ERROR: Python 3.9+ is required."
    exit 1
fi
echo "Found python3: $(python3 --version)"

# Install Python dependencies
echo "Installing Python dependencies..."
python3 -m pip install -r "$SCRIPT_DIR/requirements.txt"

# Check for Codex CLI (used for GPT calls via ChatGPT OAuth)
if command -v codex &> /dev/null; then
    echo "Found Codex CLI: $(command -v codex)"
    echo "If you haven't signed in yet, run \`codex\` once and choose 'Sign in with ChatGPT'."
else
    echo "WARNING: Codex CLI not found."
    echo "Install it with one of:"
    echo "  - brew install --cask codex"
    echo "  - npm install -g @openai/codex"
fi

# Check/install LibreOffice for PDF conversion
if command -v soffice &> /dev/null; then
    echo "Found LibreOffice: $(soffice --version 2>/dev/null || echo 'installed')"
elif [ -d "/Applications/LibreOffice.app" ]; then
    echo "Found LibreOffice at /Applications/LibreOffice.app"
else
    echo ""
    echo "LibreOffice is needed for PDF conversion."
    read -p "Install LibreOffice via Homebrew? (y/n) " -n 1 -r
    echo
    if [[ $REPLY =~ ^[Yy]$ ]]; then
        brew install --cask libreoffice
    else
        echo "Skipping LibreOffice install. PDF conversion will not work."
        echo "You can install later with: brew install --cask libreoffice"
    fi
fi

echo ""
echo "=== Setup complete ==="
echo "Place your files:"
echo "  - jd.txt     (job description)"
echo "  - resume.docx (your base resume)"
echo "Optional model override:"
echo "  - export CODEX_MODEL=gpt-5.4-mini"
echo "Optional output name:"
echo "  - export OUTPUT_BASENAME=\"Resume - Your Name\""
echo "Then run: python3 tailor_resume.py"
