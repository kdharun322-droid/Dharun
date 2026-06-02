#!/bin/bash
echo "╔══════════════════════════════════════════════════════════════╗"
echo "║  GenAI JSC → Pluralsight Skills Mapping Generator           ║"
echo "║  Model: Claude Sonnet 4.5 (AWS Bedrock)                    ║"
echo "╚══════════════════════════════════════════════════════════════╝"
echo ""

# Activate virtual environment
if [ -d "venv" ]; then
    source venv/bin/activate
elif [ -d ".venv" ]; then
    source .venv/bin/activate
fi

# Install dependencies
pip install -r requirements.txt --quiet 2>/dev/null

# Create directories
mkdir -p output input cache

# Run
python genai_jsc_pluralsight_mapper.py

echo ""
echo "Done! Check './output/' directory for results."
