#!/bin/bash

RED='\033[0;31m'
GREEN='\033[0;32m'
BLUE='\033[0;34m'
YELLOW='\033[1;33m'
NC='\033[0m'

echo -e "${BLUE}========================================${NC}"
echo -e "${BLUE}   Apex File Converter - Installer      ${NC}"
echo -e "${BLUE}========================================${NC}"

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

echo -e "${YELLOW}[1/5] Checking Python...${NC}"
if ! command -v python3 &> /dev/null; then
    sudo apt install python3 -y
fi
echo -e "${GREEN}Python3 ready${NC}"

echo -e "${YELLOW}[2/5] Installing Python packages...${NC}"
pip3 install PyQt5 pillow reportlab pypdf2 pdf2image python-docx openpyxl pandas ffmpeg-python mutagen natsort --break-system-packages 2>/dev/null || pip3 install PyQt5 pillow reportlab pypdf2 pdf2image python-docx openpyxl pandas ffmpeg-python mutagen natsort --user

echo -e "${YELLOW}[3/5] Installing system tools...${NC}"
sudo apt install ffmpeg imagemagick poppler-utils -y

echo -e "${YELLOW}[4/5] Creating desktop entry...${NC}"
mkdir -p ~/.local/share/applications
cat > ~/.local/share/applications/apex-file-converter.desktop << DESKTOP
[Desktop Entry]
Version=1.0
Name=Apex File Converter
Comment=Convert any file format
Exec=python3 $SCRIPT_DIR/main.py
Icon=$SCRIPT_DIR/icons/wolf_icon.png
Terminal=false
Type=Application
Categories=Utility;
DESKTOP
chmod +x ~/.local/share/applications/apex-file-converter.desktop

echo -e "${YELLOW}[5/5] Creating uninstall.sh...${NC}"
cat > $SCRIPT_DIR/uninstall.sh << UNINSTALL
#!/bin/bash
rm -f ~/.local/share/applications/apex-file-converter.desktop
rm -rf $SCRIPT_DIR
echo "Apex File Converter uninstalled."
UNINSTALL
chmod +x $SCRIPT_DIR/uninstall.sh

echo -e "${GREEN}========================================${NC}"
echo -e "${GREEN}   Installation Complete!              ${NC}"
echo -e "${GREEN}========================================${NC}"
