#!/usr/bin/env python3
"""
PDF Toolkit - Un outil CLI complet style iLovePDF
===================================================
Manipulation, conversion et traitement de fichiers PDF.

Fonctionnalités :
  - Fusionner plusieurs PDFs
  - Diviser un PDF (par pages, par plages, chaque page)
  - Compresser un PDF
  - Rotation de pages
  - Ajouter un filigrane (texte ou PDF)
  - Numéroter les pages
  - Extraire des pages spécifiques
  - Extraire le texte
  - Extraire les images
  - Extraire les tableaux
  - Protéger par mot de passe / Déverrouiller
  - PDF → Word (.docx)
  - PDF → Excel (.xlsx)
  - PDF → Images (PNG/JPG)
  - PDF → PowerPoint (.pptx)
  - Images → PDF
  - Word → PDF
  - OCR (PDF scanné → texte)

Usage :
  python pdf_toolkit.py                  # Menu interactif
  python pdf_toolkit.py merge -i a.pdf b.pdf -o merged.pdf
  python pdf_toolkit.py split -i doc.pdf --mode each
  python pdf_toolkit.py compress -i doc.pdf -o small.pdf
  ... (voir --help pour toutes les commandes)

Dépendances :
  pip install pypdf pdfplumber reportlab Pillow pdf2image img2pdf
  pip install python-docx openpyxl python-pptx
  pip install pdf2docx tabulate
  (Optionnel pour OCR) pip install pytesseract
  (Système) poppler-utils (pour pdf2image et pdfimages)
"""

import argparse
import glob
import math
import os
import sys
import shutil
import textwrap
from pathlib import Path

# ──────────────────────────────────────────────
# Vérification des dépendances
# ──────────────────────────────────────────────

REQUIRED = {
    "pypdf": "pypdf",
    "pdfplumber": "pdfplumber",
    "reportlab": "reportlab",
    "PIL": "Pillow",
    "pdf2image": "pdf2image",
    "img2pdf": "img2pdf",
    "docx": "python-docx",
    "openpyxl": "openpyxl",
    "pptx": "python-pptx",
}

OPTIONAL = {
    "pdf2docx": "pdf2docx",
    "pytesseract": "pytesseract",
    "tabulate": "tabulate",
}

missing = []
for mod, pkg in REQUIRED.items():
    try:
        __import__(mod)
    except ImportError:
        missing.append(pkg)

if missing:
    print("⚠  Dépendances manquantes :")
    print(f"   pip install {' '.join(missing)}")
    print()

# Import conditionnel pour les optionnels
try:
    from pdf2docx import Converter as Pdf2DocxConverter
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

try:
    import pytesseract
    HAS_TESSERACT = True
except ImportError:
    HAS_TESSERACT = False

try:
    from tabulate import tabulate
    HAS_TABULATE = True
except ImportError:
    HAS_TABULATE = False

# Imports principaux
from pypdf import PdfReader, PdfWriter
import pdfplumber
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.units import mm, cm
from reportlab.pdfgen import canvas
from reportlab.lib.colors import Color, black, white, red, gray
from PIL import Image
from pdf2image import convert_from_path
import img2pdf
from docx import Document
from docx.shared import Inches, Pt
import openpyxl
from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt
import io
import json
import tempfile


# ══════════════════════════════════════════════
#  UTILITAIRES
# ══════════════════════════════════════════════

def safe_output(input_path, output_path, suffix="_output"):
    """Génère un chemin de sortie sûr si non spécifié."""
    if output_path:
        return output_path
    p = Path(input_path)
    return str(p.parent / f"{p.stem}{suffix}{p.suffix}")


def ensure_dir(path):
    """Crée le dossier parent si nécessaire."""
    Path(path).parent.mkdir(parents=True, exist_ok=True)


def file_size_str(path):
    """Retourne la taille du fichier en format lisible."""
    size = os.path.getsize(path)
    for unit in ["o", "Ko", "Mo", "Go"]:
        if size < 1024:
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} To"


def print_success(msg):
    print(f"\n✅ {msg}")


def print_error(msg):
    print(f"\n❌ {msg}")


def print_info(msg):
    print(f"ℹ  {msg}")


def parse_page_ranges(spec, total_pages):
    """
    Parse une spécification de pages comme '1,3,5-8,10'.
    Retourne une liste d'indices (0-based).
    """
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if "-" in part:
            start, end = part.split("-", 1)
            start = max(1, int(start))
            end = min(total_pages, int(end))
            for i in range(start, end + 1):
                pages.add(i - 1)
        else:
            idx = int(part) - 1
            if 0 <= idx < total_pages:
                pages.add(idx)
    return sorted(pages)


# ══════════════════════════════════════════════
#  1. FUSIONNER DES PDFs
# ══════════════════════════════════════════════

def merge_pdfs(input_files, output_path):
    """Fusionne plusieurs fichiers PDF en un seul."""
    writer = PdfWriter()
    total_pages = 0
    for pdf_file in input_files:
        reader = PdfReader(pdf_file)
        for page in reader.pages:
            writer.add_page(page)
            total_pages += 1
        print_info(f"  Ajouté : {pdf_file} ({len(reader.pages)} pages)")

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"Fusion terminée : {output_path} ({total_pages} pages, {file_size_str(output_path)})")


# ══════════════════════════════════════════════
#  2. DIVISER UN PDF
# ══════════════════════════════════════════════

def split_pdf(input_file, output_dir=None, mode="each", ranges=None):
    """
    Divise un PDF selon le mode :
      - each : une page par fichier
      - range : selon les plages spécifiées (ex: '1-3,4-6')
      - half : en deux moitiés égales
    """
    reader = PdfReader(input_file)
    total = len(reader.pages)
    stem = Path(input_file).stem

    if output_dir is None:
        output_dir = str(Path(input_file).parent / f"{stem}_split")
    os.makedirs(output_dir, exist_ok=True)

    if mode == "each":
        for i, page in enumerate(reader.pages):
            writer = PdfWriter()
            writer.add_page(page)
            out = os.path.join(output_dir, f"{stem}_page_{i+1}.pdf")
            with open(out, "wb") as f:
                writer.write(f)
        print_success(f"Division terminée : {total} fichiers dans {output_dir}")

    elif mode == "range" and ranges:
        for j, r in enumerate(ranges.split(";")):
            r = r.strip()
            indices = parse_page_ranges(r, total)
            if not indices:
                continue
            writer = PdfWriter()
            for idx in indices:
                writer.add_page(reader.pages[idx])
            out = os.path.join(output_dir, f"{stem}_part_{j+1}.pdf")
            with open(out, "wb") as f:
                writer.write(f)
            print_info(f"  Créé : {out} (pages {r})")
        print_success(f"Division par plages terminée dans {output_dir}")

    elif mode == "half":
        mid = total // 2
        for part, (start, end) in enumerate([(0, mid), (mid, total)], 1):
            writer = PdfWriter()
            for i in range(start, end):
                writer.add_page(reader.pages[i])
            out = os.path.join(output_dir, f"{stem}_part_{part}.pdf")
            with open(out, "wb") as f:
                writer.write(f)
            print_info(f"  Créé : {out} (pages {start+1}-{end})")
        print_success(f"Division en deux terminée dans {output_dir}")


# ══════════════════════════════════════════════
#  3. COMPRESSER UN PDF
# ══════════════════════════════════════════════

def compress_pdf(input_file, output_path=None, quality="medium"):
    """
    Compresse un PDF en réduisant les images et en supprimant les doublons.
    quality : low, medium, high
    """
    output_path = safe_output(input_file, output_path, "_compressed")
    reader = PdfReader(input_file)
    writer = PdfWriter()

    for page in reader.pages:
        writer.add_page(page)

    # Compresser les flux de contenu
    for page in writer.pages:
        page.compress_content_streams()

    # Essayer la suppression des doublons si disponible (pypdf >= 3.x)
    try:
        writer.compress_identical_objects(remove_identicals=True, remove_orphans=True)
    except AttributeError:
        pass  # Méthode non disponible dans cette version

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    orig_size = os.path.getsize(input_file)
    new_size = os.path.getsize(output_path)
    ratio = (1 - new_size / orig_size) * 100 if orig_size > 0 else 0

    print_success(
        f"Compression terminée : {output_path}\n"
        f"   Avant : {file_size_str(input_file)} → Après : {file_size_str(output_path)} "
        f"(réduction de {ratio:.1f}%)"
    )


# ══════════════════════════════════════════════
#  4. ROTATION DE PAGES
# ══════════════════════════════════════════════

def rotate_pdf(input_file, output_path=None, angle=90, pages_spec=None):
    """Tourne les pages d'un PDF (90, 180, 270 degrés)."""
    output_path = safe_output(input_file, output_path, "_rotated")
    reader = PdfReader(input_file)
    writer = PdfWriter()
    total = len(reader.pages)

    if pages_spec:
        target_pages = set(parse_page_ranges(pages_spec, total))
    else:
        target_pages = set(range(total))

    for i, page in enumerate(reader.pages):
        if i in target_pages:
            page.rotate(angle)
        writer.add_page(page)

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"Rotation de {angle}° appliquée : {output_path}")


# ══════════════════════════════════════════════
#  5. FILIGRANE (WATERMARK)
# ══════════════════════════════════════════════

def _create_text_watermark(text, pagesize=A4, font_size=60, opacity=0.15, angle=45):
    """Crée un PDF filigrane avec du texte."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=pagesize)
    width, height = pagesize

    c.saveState()
    c.setFillColor(Color(0, 0, 0, alpha=opacity))
    c.setFont("Helvetica-Bold", font_size)
    c.translate(width / 2, height / 2)
    c.rotate(angle)
    c.drawCentredString(0, 0, text)
    c.restoreState()
    c.save()

    buf.seek(0)
    return buf


def watermark_pdf(input_file, output_path=None, text=None, watermark_pdf_path=None,
                  font_size=60, opacity=0.15, angle=45):
    """Ajoute un filigrane texte ou PDF à chaque page."""
    output_path = safe_output(input_file, output_path, "_watermarked")
    reader = PdfReader(input_file)
    writer = PdfWriter()

    if text:
        # Filigrane texte
        wm_buf = _create_text_watermark(text, font_size=font_size, opacity=opacity, angle=angle)
        wm_reader = PdfReader(wm_buf)
        wm_page = wm_reader.pages[0]
    elif watermark_pdf_path:
        wm_reader = PdfReader(watermark_pdf_path)
        wm_page = wm_reader.pages[0]
    else:
        print_error("Spécifiez un texte (--text) ou un fichier PDF (--watermark-pdf).")
        return

    for page in reader.pages:
        page.merge_page(wm_page)
        writer.add_page(page)

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"Filigrane ajouté : {output_path}")


# ══════════════════════════════════════════════
#  6. NUMÉROTATION DES PAGES
# ══════════════════════════════════════════════

def add_page_numbers(input_file, output_path=None, position="bottom-center",
                     start_number=1, font_size=10, margin=30):
    """Ajoute des numéros de page à un PDF."""
    output_path = safe_output(input_file, output_path, "_numbered")
    reader = PdfReader(input_file)
    writer = PdfWriter()

    for i, page in enumerate(reader.pages):
        page_num = start_number + i
        # Créer un PDF overlay avec le numéro
        mb = page.mediabox
        pw = float(mb.width)
        ph = float(mb.height)

        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(pw, ph))
        c.setFont("Helvetica", font_size)
        c.setFillColor(black)

        text = str(page_num)
        if "center" in position:
            x = pw / 2
        elif "right" in position:
            x = pw - margin
        else:
            x = margin

        if "top" in position:
            y = ph - margin
        else:
            y = margin

        c.drawCentredString(x, y, text)
        c.save()
        buf.seek(0)

        overlay = PdfReader(buf).pages[0]
        page.merge_page(overlay)
        writer.add_page(page)

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"Numérotation ajoutée : {output_path}")


# ══════════════════════════════════════════════
#  7. EXTRAIRE DES PAGES
# ══════════════════════════════════════════════

def extract_pages(input_file, output_path=None, pages_spec="1"):
    """Extrait des pages spécifiques d'un PDF."""
    output_path = safe_output(input_file, output_path, "_extracted")
    reader = PdfReader(input_file)
    total = len(reader.pages)
    indices = parse_page_ranges(pages_spec, total)

    if not indices:
        print_error("Aucune page valide spécifiée.")
        return

    writer = PdfWriter()
    for idx in indices:
        writer.add_page(reader.pages[idx])

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"Pages extraites ({len(indices)} pages) : {output_path}")


# ══════════════════════════════════════════════
#  8. EXTRAIRE LE TEXTE
# ══════════════════════════════════════════════

def extract_text(input_file, output_path=None, pages_spec=None):
    """Extrait le texte d'un PDF."""
    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".txt"))

    with pdfplumber.open(input_file) as pdf:
        total = len(pdf.pages)
        if pages_spec:
            indices = parse_page_ranges(pages_spec, total)
        else:
            indices = list(range(total))

        texts = []
        for idx in indices:
            page = pdf.pages[idx]
            t = page.extract_text() or ""
            texts.append(f"--- Page {idx + 1} ---\n{t}")

    ensure_dir(output_path)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n\n".join(texts))

    print_success(f"Texte extrait : {output_path}")


# ══════════════════════════════════════════════
#  9. EXTRAIRE LES IMAGES
# ══════════════════════════════════════════════

def extract_images(input_file, output_dir=None):
    """Extrait toutes les images d'un PDF."""
    stem = Path(input_file).stem
    if output_dir is None:
        output_dir = str(Path(input_file).parent / f"{stem}_images")
    os.makedirs(output_dir, exist_ok=True)

    reader = PdfReader(input_file)
    count = 0

    for page_num, page in enumerate(reader.pages):
        if "/XObject" not in (page.get("/Resources") or {}):
            continue
        x_objects = page["/Resources"]["/XObject"].get_object()
        for obj_name in x_objects:
            obj = x_objects[obj_name].get_object()
            if obj.get("/Subtype") == "/Image":
                count += 1
                width = obj.get("/Width", 0)
                height = obj.get("/Height", 0)

                data = obj.get_data()
                color_space = obj.get("/ColorSpace", "/DeviceRGB")
                bits = obj.get("/BitsPerComponent", 8)

                # Essayer de sauvegarder l'image
                try:
                    if obj.get("/Filter") == "/DCTDecode":
                        ext = "jpg"
                        out_path = os.path.join(output_dir, f"page{page_num+1}_img{count}.{ext}")
                        with open(out_path, "wb") as f:
                            f.write(data)
                    elif obj.get("/Filter") == "/FlateDecode":
                        if str(color_space) == "/DeviceRGB":
                            mode = "RGB"
                        elif str(color_space) == "/DeviceCMYK":
                            mode = "CMYK"
                        else:
                            mode = "L"
                        img = Image.frombytes(mode, (width, height), data)
                        out_path = os.path.join(output_dir, f"page{page_num+1}_img{count}.png")
                        img.save(out_path)
                    elif obj.get("/Filter") == "/JPXDecode":
                        ext = "jp2"
                        out_path = os.path.join(output_dir, f"page{page_num+1}_img{count}.{ext}")
                        with open(out_path, "wb") as f:
                            f.write(data)
                    else:
                        out_path = os.path.join(output_dir, f"page{page_num+1}_img{count}.bin")
                        with open(out_path, "wb") as f:
                            f.write(data)
                except Exception as e:
                    print_info(f"  Image {count} (page {page_num+1}) ignorée : {e}")
                    continue

    if count == 0:
        print_info("Aucune image trouvée dans le PDF.")
    else:
        print_success(f"{count} image(s) extraite(s) dans {output_dir}")


# ══════════════════════════════════════════════
#  10. EXTRAIRE LES TABLEAUX
# ══════════════════════════════════════════════

def extract_tables(input_file, output_path=None, fmt="csv"):
    """Extrait les tableaux d'un PDF vers CSV ou Excel."""
    stem = Path(input_file).stem

    with pdfplumber.open(input_file) as pdf:
        all_tables = []
        for page_num, page in enumerate(pdf.pages):
            tables = page.extract_tables()
            for t_num, table in enumerate(tables):
                if table:
                    all_tables.append({
                        "page": page_num + 1,
                        "table_num": t_num + 1,
                        "data": table
                    })

    if not all_tables:
        print_info("Aucun tableau trouvé dans le PDF.")
        return

    if fmt == "xlsx":
        if output_path is None:
            output_path = str(Path(input_file).with_suffix(".xlsx"))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for t in all_tables:
            ws = wb.create_sheet(title=f"Page{t['page']}_T{t['table_num']}")
            for row in t["data"]:
                ws.append(row or [])
        ensure_dir(output_path)
        wb.save(output_path)
    else:
        if output_path is None:
            output_path = str(Path(input_file).with_suffix(".csv"))
        ensure_dir(output_path)
        import csv
        with open(output_path, "w", newline="", encoding="utf-8") as f:
            writer_csv = csv.writer(f)
            for t in all_tables:
                writer_csv.writerow([f"=== Page {t['page']}, Tableau {t['table_num']} ==="])
                for row in t["data"]:
                    writer_csv.writerow(row or [])
                writer_csv.writerow([])

    print_success(f"{len(all_tables)} tableau(x) extrait(s) : {output_path}")


# ══════════════════════════════════════════════
#  11. PROTÉGER / DÉVERROUILLER
# ══════════════════════════════════════════════

def encrypt_pdf(input_file, output_path=None, user_password="", owner_password=None):
    """Protège un PDF par mot de passe."""
    output_path = safe_output(input_file, output_path, "_protected")
    if owner_password is None:
        owner_password = user_password

    reader = PdfReader(input_file)
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)

    writer.encrypt(user_password, owner_password)

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"PDF protégé : {output_path}")


def decrypt_pdf(input_file, output_path=None, password=""):
    """Déverrouille un PDF protégé."""
    output_path = safe_output(input_file, output_path, "_unlocked")
    reader = PdfReader(input_file)

    if reader.is_encrypted:
        reader.decrypt(password)

    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)

    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        writer.write(f)

    print_success(f"PDF déverrouillé : {output_path}")


# ══════════════════════════════════════════════
#  12. PDF → WORD (.docx)
# ══════════════════════════════════════════════

def pdf_to_word(input_file, output_path=None):
    """Convertit un PDF en Word (.docx)."""
    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".docx"))

    if HAS_PDF2DOCX:
        # Meilleure qualité avec pdf2docx
        cv = Pdf2DocxConverter(input_file)
        cv.convert(output_path)
        cv.close()
        print_success(f"Converti (pdf2docx) : {output_path}")
    else:
        # Fallback : extraction texte simple
        doc = Document()
        doc.add_heading("Converti depuis PDF", level=1)

        with pdfplumber.open(input_file) as pdf:
            for i, page in enumerate(pdf.pages):
                if i > 0:
                    doc.add_page_break()
                doc.add_heading(f"Page {i+1}", level=2)
                text = page.extract_text() or "(page vide)"
                for para in text.split("\n"):
                    if para.strip():
                        doc.add_paragraph(para)

        ensure_dir(output_path)
        doc.save(output_path)
        print_success(f"Converti (texte brut) : {output_path}")
        print_info("Installez pdf2docx pour une conversion avec mise en page : pip install pdf2docx")


# ══════════════════════════════════════════════
#  13. PDF → EXCEL (.xlsx)
# ══════════════════════════════════════════════

def pdf_to_excel(input_file, output_path=None):
    """Convertit les tableaux d'un PDF en Excel."""
    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".xlsx"))

    extract_tables(input_file, output_path, fmt="xlsx")


# ══════════════════════════════════════════════
#  14. PDF → IMAGES
# ══════════════════════════════════════════════

def pdf_to_images(input_file, output_dir=None, fmt="png", dpi=200):
    """Convertit chaque page d'un PDF en image."""
    stem = Path(input_file).stem
    if output_dir is None:
        output_dir = str(Path(input_file).parent / f"{stem}_images_export")
    os.makedirs(output_dir, exist_ok=True)

    images = convert_from_path(input_file, dpi=dpi)
    for i, img in enumerate(images):
        out_path = os.path.join(output_dir, f"{stem}_page_{i+1}.{fmt}")
        img.save(out_path, fmt.upper() if fmt != "jpg" else "JPEG")

    print_success(f"{len(images)} image(s) exportée(s) dans {output_dir}")


# ══════════════════════════════════════════════
#  15. PDF → POWERPOINT (.pptx)
# ══════════════════════════════════════════════

def pdf_to_pptx(input_file, output_path=None, dpi=150):
    """Convertit un PDF en PowerPoint (une image par slide)."""
    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".pptx"))

    images = convert_from_path(input_file, dpi=dpi)
    prs = Presentation()
    prs.slide_width = PptxInches(10)
    prs.slide_height = PptxInches(7.5)

    blank_layout = prs.slide_layouts[6]  # Layout vide

    for i, img in enumerate(images):
        slide = prs.slides.add_slide(blank_layout)
        # Sauver temporairement l'image
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
            img.save(tmp.name, "PNG")
            # Ajuster l'image pour remplir le slide
            slide.shapes.add_picture(
                tmp.name,
                PptxInches(0), PptxInches(0),
                PptxInches(10), PptxInches(7.5)
            )
            os.unlink(tmp.name)

    ensure_dir(output_path)
    prs.save(output_path)
    print_success(f"Converti en PowerPoint : {output_path} ({len(images)} slides)")


# ══════════════════════════════════════════════
#  16. IMAGES → PDF
# ══════════════════════════════════════════════

def images_to_pdf(input_files, output_path):
    """Convertit une ou plusieurs images en PDF."""
    # Filtrer et valider les fichiers
    valid_files = []
    for f in input_files:
        if os.path.isdir(f):
            # Chercher des images dans le dossier
            for ext in ("*.png", "*.jpg", "*.jpeg", "*.bmp", "*.tiff", "*.gif"):
                valid_files.extend(sorted(glob.glob(os.path.join(f, ext))))
        elif os.path.isfile(f):
            valid_files.append(f)

    if not valid_files:
        print_error("Aucune image valide trouvée.")
        return

    # Convertir avec img2pdf pour une qualité optimale
    ensure_dir(output_path)
    with open(output_path, "wb") as f:
        f.write(img2pdf.convert(valid_files))

    print_success(f"{len(valid_files)} image(s) converties en PDF : {output_path}")


# ══════════════════════════════════════════════
#  17. WORD → PDF
# ══════════════════════════════════════════════

def word_to_pdf(input_file, output_path=None):
    """Convertit un Word (.docx) en PDF via reportlab."""
    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".pdf"))

    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

    doc = Document(input_file)
    styles = getSampleStyleSheet()

    # Style personnalisé
    body_style = ParagraphStyle(
        "BodyCustom", parent=styles["Normal"],
        fontSize=11, leading=14, spaceAfter=6
    )
    heading_style = ParagraphStyle(
        "HeadingCustom", parent=styles["Heading1"],
        fontSize=16, leading=20, spaceAfter=12
    )

    pdf_doc = SimpleDocTemplate(output_path, pagesize=A4,
                                 leftMargin=2*cm, rightMargin=2*cm,
                                 topMargin=2*cm, bottomMargin=2*cm)
    story = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            story.append(Spacer(1, 6))
            continue

        # Détecter les titres
        if para.style.name.startswith("Heading"):
            # Échapper le XML
            text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            story.append(Paragraph(text, heading_style))
        else:
            text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            story.append(Paragraph(text, body_style))

    ensure_dir(output_path)
    pdf_doc.build(story)
    print_success(f"Converti en PDF : {output_path}")


# ══════════════════════════════════════════════
#  18. OCR (PDF scanné → texte)
# ══════════════════════════════════════════════

def ocr_pdf(input_file, output_path=None, lang="fra"):
    """Effectue un OCR sur un PDF scanné."""
    if not HAS_TESSERACT:
        print_error("pytesseract n'est pas installé. Exécutez : pip install pytesseract")
        print_info("Assurez-vous aussi que Tesseract OCR est installé sur votre système.")
        return

    if output_path is None:
        output_path = str(Path(input_file).with_suffix(".txt"))

    images = convert_from_path(input_file)
    texts = []
    for i, img in enumerate(images):
        print_info(f"  OCR page {i+1}/{len(images)}...")
        text = pytesseract.image_to_string(img, lang=lang)
        texts.append(f"--- Page {i+1} ---\n{text}")

    ensure_dir(output_path)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n\n".join(texts))

    print_success(f"OCR terminé : {output_path}")


# ══════════════════════════════════════════════
#  19. INFORMATIONS SUR UN PDF
# ══════════════════════════════════════════════

def pdf_info(input_file):
    """Affiche les informations d'un PDF."""
    reader = PdfReader(input_file)
    meta = reader.metadata or {}

    info = {
        "Fichier": input_file,
        "Taille": file_size_str(input_file),
        "Pages": len(reader.pages),
        "Chiffré": "Oui" if reader.is_encrypted else "Non",
        "Titre": getattr(meta, "title", "-") or "-",
        "Auteur": getattr(meta, "author", "-") or "-",
        "Sujet": getattr(meta, "subject", "-") or "-",
        "Créateur": getattr(meta, "creator", "-") or "-",
        "Producteur": getattr(meta, "producer", "-") or "-",
    }

    # Dimensions de la première page
    if reader.pages:
        mb = reader.pages[0].mediabox
        w_mm = float(mb.width) * 25.4 / 72
        h_mm = float(mb.height) * 25.4 / 72
        info["Dimensions"] = f"{w_mm:.0f} x {h_mm:.0f} mm"

    print("\n📄 Informations du PDF")
    print("=" * 40)
    for k, v in info.items():
        print(f"  {k:12s} : {v}")
    print()


# ══════════════════════════════════════════════
#  MENU INTERACTIF
# ══════════════════════════════════════════════

MENU = """
╔══════════════════════════════════════════════════╗
║            📄 PDF TOOLKIT - Menu principal       ║
╠══════════════════════════════════════════════════╣
║                                                  ║
║  MANIPULATION                                    ║
║   1.  Fusionner des PDFs                         ║
║   2.  Diviser un PDF                             ║
║   3.  Compresser un PDF                          ║
║   4.  Rotation de pages                          ║
║   5.  Ajouter un filigrane                       ║
║   6.  Numéroter les pages                        ║
║   7.  Extraire des pages                         ║
║                                                  ║
║  EXTRACTION                                      ║
║   8.  Extraire le texte                          ║
║   9.  Extraire les images                        ║
║  10.  Extraire les tableaux                      ║
║                                                  ║
║  SÉCURITÉ                                        ║
║  11.  Protéger par mot de passe                  ║
║  12.  Déverrouiller un PDF                       ║
║                                                  ║
║  CONVERSION                                      ║
║  13.  PDF → Word (.docx)                         ║
║  14.  PDF → Excel (.xlsx)                        ║
║  15.  PDF → Images (PNG/JPG)                     ║
║  16.  PDF → PowerPoint (.pptx)                   ║
║  17.  Images → PDF                               ║
║  18.  Word (.docx) → PDF                         ║
║                                                  ║
║  AUTRE                                           ║
║  19.  OCR (PDF scanné → texte)                   ║
║  20.  Informations sur un PDF                    ║
║                                                  ║
║   0.  Quitter                                    ║
║                                                  ║
╚══════════════════════════════════════════════════╝
"""


def ask(prompt, default=None):
    """Demande une entrée utilisateur avec valeur par défaut."""
    if default:
        result = input(f"  {prompt} [{default}] : ").strip()
        return result if result else default
    return input(f"  {prompt} : ").strip()


def ask_files(prompt="Fichier(s) PDF"):
    """Demande un ou plusieurs fichiers."""
    raw = ask(prompt)
    # Supporter les globs et les séparations par espace/virgule
    files = []
    for part in raw.replace(",", " ").split():
        matched = glob.glob(part)
        if matched:
            files.extend(matched)
        elif os.path.exists(part):
            files.append(part)
        else:
            print_error(f"Fichier introuvable : {part}")
    return files


def interactive_menu():
    """Lance le menu interactif."""
    while True:
        print(MENU)
        choice = ask("Votre choix", "0")

        try:
            if choice == "0":
                print("\nAu revoir ! 👋")
                break

            elif choice == "1":  # Fusionner
                print("\n── Fusionner des PDFs ──")
                files = ask_files("Fichiers PDF à fusionner (séparés par des espaces)")
                if len(files) < 2:
                    print_error("Il faut au moins 2 fichiers pour fusionner.")
                    continue
                output = ask("Fichier de sortie", "merged.pdf")
                merge_pdfs(files, output)

            elif choice == "2":  # Diviser
                print("\n── Diviser un PDF ──")
                files = ask_files("Fichier PDF à diviser")
                if not files:
                    continue
                print("  Modes : each (chaque page) | range (par plages) | half (en deux)")
                mode = ask("Mode", "each")
                ranges = None
                if mode == "range":
                    ranges = ask("Plages (ex: 1-3;4-6;7-10)")
                output_dir = ask("Dossier de sortie", None) or None
                split_pdf(files[0], output_dir, mode, ranges)

            elif choice == "3":  # Compresser
                print("\n── Compresser un PDF ──")
                files = ask_files("Fichier PDF à compresser")
                if not files:
                    continue
                output = ask("Fichier de sortie", None) or None
                compress_pdf(files[0], output)

            elif choice == "4":  # Rotation
                print("\n── Rotation de pages ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                angle = int(ask("Angle (90, 180, 270)", "90"))
                pages_spec = ask("Pages à tourner (ex: 1,3,5-8 ou vide = toutes)", None) or None
                output = ask("Fichier de sortie", None) or None
                rotate_pdf(files[0], output, angle, pages_spec)

            elif choice == "5":  # Filigrane
                print("\n── Ajouter un filigrane ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                print("  Type : text (texte) | pdf (fichier PDF)")
                wm_type = ask("Type de filigrane", "text")
                if wm_type == "text":
                    text = ask("Texte du filigrane")
                    opacity = float(ask("Opacité (0.0-1.0)", "0.15"))
                    angle = int(ask("Angle", "45"))
                    output = ask("Fichier de sortie", None) or None
                    watermark_pdf(files[0], output, text=text, opacity=opacity, angle=angle)
                else:
                    wm_file = ask("Fichier PDF filigrane")
                    output = ask("Fichier de sortie", None) or None
                    watermark_pdf(files[0], output, watermark_pdf_path=wm_file)

            elif choice == "6":  # Numérotation
                print("\n── Numéroter les pages ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                pos = ask("Position (bottom-center, bottom-right, top-center...)", "bottom-center")
                start = int(ask("Numéro de départ", "1"))
                output = ask("Fichier de sortie", None) or None
                add_page_numbers(files[0], output, position=pos, start_number=start)

            elif choice == "7":  # Extraire pages
                print("\n── Extraire des pages ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                pages_spec = ask("Pages à extraire (ex: 1,3,5-8)")
                output = ask("Fichier de sortie", None) or None
                extract_pages(files[0], output, pages_spec)

            elif choice == "8":  # Extraire texte
                print("\n── Extraire le texte ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                pages_spec = ask("Pages (vide = toutes)", None) or None
                output = ask("Fichier de sortie", None) or None
                extract_text(files[0], output, pages_spec)

            elif choice == "9":  # Extraire images
                print("\n── Extraire les images ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                output_dir = ask("Dossier de sortie", None) or None
                extract_images(files[0], output_dir)

            elif choice == "10":  # Extraire tableaux
                print("\n── Extraire les tableaux ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                fmt = ask("Format (csv, xlsx)", "csv")
                output = ask("Fichier de sortie", None) or None
                extract_tables(files[0], output, fmt)

            elif choice == "11":  # Protéger
                print("\n── Protéger par mot de passe ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                import getpass
                pwd = getpass.getpass("  Mot de passe : ")
                output = ask("Fichier de sortie", None) or None
                encrypt_pdf(files[0], output, user_password=pwd)

            elif choice == "12":  # Déverrouiller
                print("\n── Déverrouiller un PDF ──")
                files = ask_files("Fichier PDF protégé")
                if not files:
                    continue
                import getpass
                pwd = getpass.getpass("  Mot de passe : ")
                output = ask("Fichier de sortie", None) or None
                decrypt_pdf(files[0], output, password=pwd)

            elif choice == "13":  # PDF → Word
                print("\n── PDF → Word ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                output = ask("Fichier de sortie (.docx)", None) or None
                pdf_to_word(files[0], output)

            elif choice == "14":  # PDF → Excel
                print("\n── PDF → Excel ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                output = ask("Fichier de sortie (.xlsx)", None) or None
                pdf_to_excel(files[0], output)

            elif choice == "15":  # PDF → Images
                print("\n── PDF → Images ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                fmt = ask("Format (png, jpg)", "png")
                dpi = int(ask("DPI", "200"))
                output_dir = ask("Dossier de sortie", None) or None
                pdf_to_images(files[0], output_dir, fmt, dpi)

            elif choice == "16":  # PDF → PowerPoint
                print("\n── PDF → PowerPoint ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                output = ask("Fichier de sortie (.pptx)", None) or None
                pdf_to_pptx(files[0], output)

            elif choice == "17":  # Images → PDF
                print("\n── Images → PDF ──")
                files = ask_files("Image(s) ou dossier contenant des images")
                if not files:
                    continue
                output = ask("Fichier PDF de sortie", "images_combined.pdf")
                images_to_pdf(files, output)

            elif choice == "18":  # Word → PDF
                print("\n── Word → PDF ──")
                raw = ask("Fichier Word (.docx)")
                if not os.path.exists(raw):
                    print_error(f"Fichier introuvable : {raw}")
                    continue
                output = ask("Fichier de sortie (.pdf)", None) or None
                word_to_pdf(raw, output)

            elif choice == "19":  # OCR
                print("\n── OCR (PDF scanné → texte) ──")
                files = ask_files("Fichier PDF scanné")
                if not files:
                    continue
                lang = ask("Langue OCR (fra, eng, deu...)", "fra")
                output = ask("Fichier de sortie (.txt)", None) or None
                ocr_pdf(files[0], output, lang)

            elif choice == "20":  # Info
                print("\n── Informations PDF ──")
                files = ask_files("Fichier PDF")
                if not files:
                    continue
                pdf_info(files[0])

            else:
                print_error("Choix invalide.")

        except KeyboardInterrupt:
            print("\n\nOpération annulée.")
        except Exception as e:
            print_error(f"Erreur : {e}")

        input("\n  Appuyez sur Entrée pour continuer...")


# ══════════════════════════════════════════════
#  CLI (ARGPARSE)
# ══════════════════════════════════════════════

def build_parser():
    parser = argparse.ArgumentParser(
        prog="pdf_toolkit",
        description="PDF Toolkit - Outil CLI complet de manipulation PDF (style iLovePDF)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=textwrap.dedent("""
        Exemples :
          python pdf_toolkit.py                                  # Menu interactif
          python pdf_toolkit.py merge -i a.pdf b.pdf -o out.pdf  # Fusionner
          python pdf_toolkit.py split -i doc.pdf --mode each     # Diviser
          python pdf_toolkit.py compress -i doc.pdf              # Compresser
          python pdf_toolkit.py rotate -i doc.pdf --angle 90     # Rotation
          python pdf_toolkit.py watermark -i doc.pdf --text BROUILLON
          python pdf_toolkit.py number -i doc.pdf                # Numéroter
          python pdf_toolkit.py extract -i doc.pdf --pages 1,3,5-8
          python pdf_toolkit.py text -i doc.pdf                  # Extraire texte
          python pdf_toolkit.py images -i doc.pdf                # Extraire images
          python pdf_toolkit.py tables -i doc.pdf --format xlsx  # Extraire tableaux
          python pdf_toolkit.py protect -i doc.pdf --password secret
          python pdf_toolkit.py unlock -i doc.pdf --password secret
          python pdf_toolkit.py pdf2word -i doc.pdf              # PDF → Word
          python pdf_toolkit.py pdf2excel -i doc.pdf             # PDF → Excel
          python pdf_toolkit.py pdf2img -i doc.pdf --dpi 300     # PDF → Images
          python pdf_toolkit.py pdf2pptx -i doc.pdf              # PDF → PowerPoint
          python pdf_toolkit.py img2pdf -i *.png -o output.pdf   # Images → PDF
          python pdf_toolkit.py word2pdf -i doc.docx             # Word → PDF
          python pdf_toolkit.py ocr -i scan.pdf --lang fra       # OCR
          python pdf_toolkit.py info -i doc.pdf                  # Informations
        """)
    )

    sub = parser.add_subparsers(dest="command")

    # Merge
    p = sub.add_parser("merge", help="Fusionner des PDFs")
    p.add_argument("-i", "--input", nargs="+", required=True, help="Fichiers PDF")
    p.add_argument("-o", "--output", default="merged.pdf", help="Fichier de sortie")

    # Split
    p = sub.add_parser("split", help="Diviser un PDF")
    p.add_argument("-i", "--input", required=True, help="Fichier PDF")
    p.add_argument("--mode", choices=["each", "range", "half"], default="each")
    p.add_argument("--ranges", help="Plages pour mode range (ex: 1-3;4-6)")
    p.add_argument("-o", "--output-dir", help="Dossier de sortie")

    # Compress
    p = sub.add_parser("compress", help="Compresser un PDF")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output", help="Fichier de sortie")
    p.add_argument("--quality", choices=["low", "medium", "high"], default="medium")

    # Rotate
    p = sub.add_parser("rotate", help="Rotation de pages")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--angle", type=int, choices=[90, 180, 270], default=90)
    p.add_argument("--pages", help="Pages à tourner (ex: 1,3,5-8)")

    # Watermark
    p = sub.add_parser("watermark", help="Ajouter un filigrane")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--text", help="Texte du filigrane")
    p.add_argument("--watermark-pdf", help="Fichier PDF filigrane")
    p.add_argument("--opacity", type=float, default=0.15)
    p.add_argument("--angle", type=int, default=45)
    p.add_argument("--font-size", type=int, default=60)

    # Number
    p = sub.add_parser("number", help="Numéroter les pages")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--position", default="bottom-center")
    p.add_argument("--start", type=int, default=1)

    # Extract pages
    p = sub.add_parser("extract", help="Extraire des pages")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--pages", required=True, help="Pages (ex: 1,3,5-8)")

    # Extract text
    p = sub.add_parser("text", help="Extraire le texte")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--pages", help="Pages (ex: 1,3,5-8)")

    # Extract images
    p = sub.add_parser("images", help="Extraire les images")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output-dir")

    # Extract tables
    p = sub.add_parser("tables", help="Extraire les tableaux")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--format", choices=["csv", "xlsx"], default="csv")

    # Protect
    p = sub.add_parser("protect", help="Protéger par mot de passe")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--password", required=True)

    # Unlock
    p = sub.add_parser("unlock", help="Déverrouiller")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--password", required=True)

    # PDF → Word
    p = sub.add_parser("pdf2word", help="PDF → Word")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")

    # PDF → Excel
    p = sub.add_parser("pdf2excel", help="PDF → Excel")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")

    # PDF → Images
    p = sub.add_parser("pdf2img", help="PDF → Images")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output-dir")
    p.add_argument("--format", choices=["png", "jpg"], default="png")
    p.add_argument("--dpi", type=int, default=200)

    # PDF → PowerPoint
    p = sub.add_parser("pdf2pptx", help="PDF → PowerPoint")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--dpi", type=int, default=150)

    # Images → PDF
    p = sub.add_parser("img2pdf", help="Images → PDF")
    p.add_argument("-i", "--input", nargs="+", required=True, help="Images ou dossier")
    p.add_argument("-o", "--output", default="images_combined.pdf")

    # Word → PDF
    p = sub.add_parser("word2pdf", help="Word → PDF")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")

    # OCR
    p = sub.add_parser("ocr", help="OCR (PDF scanné → texte)")
    p.add_argument("-i", "--input", required=True)
    p.add_argument("-o", "--output")
    p.add_argument("--lang", default="fra", help="Langue OCR")

    # Info
    p = sub.add_parser("info", help="Informations PDF")
    p.add_argument("-i", "--input", required=True)

    return parser


# ══════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════

def main():
    parser = build_parser()

    if len(sys.argv) == 1:
        # Pas d'arguments → menu interactif
        interactive_menu()
        return

    args = parser.parse_args()

    if args.command is None:
        parser.print_help()
        return

    cmd = args.command

    if cmd == "merge":
        merge_pdfs(args.input, args.output)
    elif cmd == "split":
        split_pdf(args.input, args.output_dir, args.mode, args.ranges)
    elif cmd == "compress":
        compress_pdf(args.input, args.output, args.quality)
    elif cmd == "rotate":
        rotate_pdf(args.input, args.output, args.angle, args.pages)
    elif cmd == "watermark":
        watermark_pdf(args.input, args.output, text=args.text,
                      watermark_pdf_path=args.watermark_pdf,
                      font_size=args.font_size, opacity=args.opacity, angle=args.angle)
    elif cmd == "number":
        add_page_numbers(args.input, args.output, position=args.position, start_number=args.start)
    elif cmd == "extract":
        extract_pages(args.input, args.output, args.pages)
    elif cmd == "text":
        extract_text(args.input, args.output, args.pages)
    elif cmd == "images":
        extract_images(args.input, args.output_dir)
    elif cmd == "tables":
        extract_tables(args.input, args.output, args.format)
    elif cmd == "protect":
        encrypt_pdf(args.input, args.output, user_password=args.password)
    elif cmd == "unlock":
        decrypt_pdf(args.input, args.output, password=args.password)
    elif cmd == "pdf2word":
        pdf_to_word(args.input, args.output)
    elif cmd == "pdf2excel":
        pdf_to_excel(args.input, args.output)
    elif cmd == "pdf2img":
        pdf_to_images(args.input, args.output_dir, args.format, args.dpi)
    elif cmd == "pdf2pptx":
        pdf_to_pptx(args.input, args.output, args.dpi)
    elif cmd == "img2pdf":
        images_to_pdf(args.input, args.output)
    elif cmd == "word2pdf":
        word_to_pdf(args.input, args.output)
    elif cmd == "ocr":
        ocr_pdf(args.input, args.output, args.lang)
    elif cmd == "info":
        pdf_info(args.input)


if __name__ == "__main__":
    main()
