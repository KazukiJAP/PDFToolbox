# PDF Toolkit

Application de bureau pour la manipulation de fichiers PDF, style iLovePDF.
Compatible Windows et macOS.

![Python](https://img.shields.io/badge/Python-3.10+-blue)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-green)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Fonctionnalites

| Categorie | Outil | Description |
|-----------|-------|-------------|
| Manipulation | Fusionner | Combiner plusieurs PDFs |
| | Diviser | Separer par page, plage ou en deux |
| | Compresser | Reduire la taille du fichier |
| | Rotation | Tourner les pages (90, 180, 270) |
| | Filigrane | Ajouter du texte en arriere-plan |
| | Numerotation | Ajouter des numeros de page |
| | Extraire pages | Selectionner des pages specifiques |
| Extraction | Texte | Recuperer le contenu textuel |
| | Images | Extraire les images du PDF |
| | Tableaux | Exporter vers Excel ou CSV |
| Securite | Proteger | Chiffrement par mot de passe |
| | Deverrouiller | Retirer la protection |
| Conversion | PDF vers Word | Avec mise en page preservee |
| | PDF vers Excel | Extraction des tableaux |
| | PDF vers Images | PNG ou JPG haute qualite |
| | PDF vers PowerPoint | Une image par slide |
| | Images vers PDF | Combiner des images |
| | Word vers PDF | Conversion de documents |
| | OCR | Reconnaissance de texte (scans) |

## Installation rapide

### Prerequis

- **Python 3.10+** : [python.org](https://python.org)
- **Poppler** (requis pour les conversions PDF/images)

#### Installer Poppler

**Windows :**
1. Telecharger depuis [poppler-windows](https://github.com/oschwartz10612/poppler-windows/releases)
2. Extraire dans `C:\Program Files\poppler`
3. Ajouter `C:\Program Files\poppler\Library\bin` au PATH

**macOS :**
```bash
brew install poppler
```

### Lancer l'application

```bash
pip install -r requirements.txt
python pdf_toolkit_gui.py
```

## Creer un executable installable

### Windows

```bash
python build.py
```

L'executable sera dans `dist\PDF_Toolkit.exe`.

Options :
```bash
python build.py --debug    # Avec console pour voir les erreurs
python build.py --onedir   # Mode dossier (plus compatible)
```

Pour creer un installeur `.exe` avec [Inno Setup](https://jrsoftware.org/isdl.php), ouvrez `installer.iss` apres le build.

### macOS

```bash
chmod +x build_mac.sh
./build_mac.sh
```

L'application sera dans `dist/PDF_Toolkit.app`.

## Utilisation CLI

Un script CLI est aussi disponible pour usage en ligne de commande :

```bash
python pdf_toolkit.py                                  # Menu interactif
python pdf_toolkit.py merge -i a.pdf b.pdf -o out.pdf  # Fusionner
python pdf_toolkit.py compress -i doc.pdf              # Compresser
python pdf_toolkit.py pdf2word -i doc.pdf              # PDF vers Word
python pdf_toolkit.py --help                           # Toutes les commandes
```

## Deploiement sur plusieurs postes

**Installeur Windows :** buildez avec `build.py`, distribuez `Output\PDF_Toolkit_Setup.exe`

**Installation silencieuse (deploiement IT) :**
```batch
PDF_Toolkit_Setup.exe /SILENT /SUPPRESSMSGBOXES /NORESTART
```

## Dependances

- customtkinter (interface graphique)
- pypdf, pdfplumber, reportlab (manipulation PDF)
- Pillow, pdf2image, img2pdf (images)
- python-docx, openpyxl, python-pptx (documents Office)
- pdf2docx (conversion PDF vers Word haute qualite)
- pytesseract (optionnel, pour OCR)
