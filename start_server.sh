#!/bin/bash

# Excel Generator - Local Server Startup Script
# This script starts a local web server for the Excel Generator application

cd "$(dirname "$0")"

# Get the local IP address
IP=$(hostname -I | awk '{print $1}')

# Clear screen for better visibility
clear

echo "=========================================="
echo "   Excel Generator Server Starting...    "
echo "=========================================="
echo ""
echo "📊 Mitti Cafe T2 - Sales Report Generator"
echo ""
echo "Access from this computer:"
echo "  🔗 http://localhost:8000"
echo "  🔗 http://127.0.0.1:8000"
echo ""
echo "Access from other devices on your network:"
echo "  🔗 http://$IP:8000"
echo ""
echo "📱 You can access this from:"
echo "   - Other laptops"
echo "   - Tablets"
echo "   - Phones"
echo "   - Any device on the same WiFi/network"
echo ""
echo "⚠️  Press Ctrl+C to stop the server"
echo "=========================================="
echo ""

# Check if Python 3 is available
if command -v python3 &> /dev/null; then
    python3 -m http.server 8000
elif command -v python &> /dev/null; then
    python -m SimpleHTTPServer 8000
else
    echo "❌ Error: Python is not installed!"
    echo "Please install Python to run this server."
    exit 1
fi

