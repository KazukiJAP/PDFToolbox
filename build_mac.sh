#!/bin/bash
# ══════════════════════════════════════════════
#  PDF Toolkit - Build macOS
# ══════════════════════════════════════════════

echo ""
echo " ========================================"
echo "  PDF Toolkit - Build macOS"
echo " ========================================"
echo ""

# Vérifier Python
if ! command -v python3 &> /dev/null; then
    echo "[ERREUR] Python 3 non trouvé."
    echo "Installez : brew install python3"
    exit 1
fi

# Installer poppler si nécessaire
if ! command -v pdftoppm &> /dev/null; then
    echo "[INFO] poppler manquant (requis pour pdf2image)"
    if command -v brew &> /dev/null; then
        echo "Installation de poppler..."
        brew install poppler
    else
        echo "[ATTENTION] Installez poppler : brew install poppler"
    fi
fi

# Lancer le build
python3 build.py "$@"
