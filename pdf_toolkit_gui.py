#!/usr/bin/env python3
"""
PDF Toolkit - Application de bureau
====================================
Interface graphique complète pour la manipulation de PDFs.
Compatible Windows et macOS.

Fonctionnalités :
  - Fusionner, diviser, compresser, rotation
  - Filigrane, numérotation, extraction de pages
  - Extraction texte / images / tableaux
  - Protection / déverrouillage par mot de passe
  - Conversions : PDF <-> Word, Excel, Images, PowerPoint
  - OCR sur PDFs scannés
"""

import customtkinter as ctk
from tkinter import filedialog, messagebox, StringVar, IntVar, DoubleVar, BooleanVar
import tkinter as tk
from tkinter import ttk
import threading
import os
import sys
import glob
import io
import tempfile
import traceback
from pathlib import Path

# ── Imports PDF ──────────────────────────────
from pypdf import PdfReader, PdfWriter
import pdfplumber
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.units import mm, cm
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.colors import Color, black
from PIL import Image, ImageTk
from pdf2image import convert_from_path
import img2pdf as img2pdf_lib
from docx import Document
import openpyxl
from pptx import Presentation as PptxPresentation
from pptx.util import Inches as PptxInches

# Optionnels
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


# ══════════════════════════════════════════════
#  CONSTANTES & THÈME
# ══════════════════════════════════════════════

APP_NAME = "PDF Toolkit"
APP_VERSION = "1.0.0"
ACCENT_COLOR = "#E74C3C"
ACCENT_HOVER = "#C0392B"
BG_SIDEBAR = "#1A1A2E"
BG_CARD = "#16213E"
FG_TEXT = "#EAEAEA"

CATEGORIES = {
    "Manipulation": [
        ("merge", "Fusionner", "Combiner plusieurs PDFs en un seul"),
        ("split", "Diviser", "Séparer un PDF en plusieurs fichiers"),
        ("compress", "Compresser", "Réduire la taille d'un PDF"),
        ("rotate", "Rotation", "Tourner les pages d'un PDF"),
        ("watermark", "Filigrane", "Ajouter un texte en filigrane"),
        ("number", "Numéroter", "Ajouter des numéros de page"),
        ("extract_pages", "Extraire pages", "Extraire des pages spécifiques"),
    ],
    "Extraction": [
        ("extract_text", "Extraire texte", "Extraire le texte d'un PDF"),
        ("extract_images", "Extraire images", "Récupérer les images d'un PDF"),
        ("extract_tables", "Extraire tableaux", "Extraire les tableaux vers Excel/CSV"),
    ],
    "Sécurité": [
        ("protect", "Protéger", "Chiffrer avec un mot de passe"),
        ("unlock", "Déverrouiller", "Retirer la protection d'un PDF"),
    ],
    "Conversion": [
        ("pdf2word", "PDF → Word", "Convertir en document Word"),
        ("pdf2excel", "PDF → Excel", "Extraire les tableaux vers Excel"),
        ("pdf2img", "PDF → Images", "Convertir chaque page en image"),
        ("pdf2pptx", "PDF → PowerPoint", "Convertir en présentation"),
        ("img2pdf", "Images → PDF", "Combiner des images en PDF"),
        ("word2pdf", "Word → PDF", "Convertir un document Word en PDF"),
        ("ocr", "OCR", "Reconnaître le texte d'un PDF scanné"),
    ],
}


# ══════════════════════════════════════════════
#  MOTEUR PDF (fonctions backend)
# ══════════════════════════════════════════════

def file_size_str(path):
    size = os.path.getsize(path)
    for unit in ["o", "Ko", "Mo", "Go"]:
        if size < 1024:
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} To"


def parse_page_ranges(spec, total_pages):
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


class PDFEngine:
    """Moteur de traitement PDF."""

    @staticmethod
    def merge(input_files, output_path, progress_cb=None):
        writer = PdfWriter()
        total = len(input_files)
        for i, pdf_file in enumerate(input_files):
            reader = PdfReader(pdf_file)
            for page in reader.pages:
                writer.add_page(page)
            if progress_cb:
                progress_cb((i + 1) / total, f"Ajout de {Path(pdf_file).name}...")
        with open(output_path, "wb") as f:
            writer.write(f)
        return f"Fusion terminée : {len(input_files)} fichiers → {file_size_str(output_path)}"

    @staticmethod
    def split(input_file, output_dir, mode="each", ranges=None, progress_cb=None):
        reader = PdfReader(input_file)
        total = len(reader.pages)
        stem = Path(input_file).stem
        os.makedirs(output_dir, exist_ok=True)
        count = 0

        if mode == "each":
            for i, page in enumerate(reader.pages):
                writer = PdfWriter()
                writer.add_page(page)
                out = os.path.join(output_dir, f"{stem}_page_{i+1}.pdf")
                with open(out, "wb") as f:
                    writer.write(f)
                count += 1
                if progress_cb:
                    progress_cb((i + 1) / total, f"Page {i+1}/{total}")
        elif mode == "range" and ranges:
            parts = ranges.split(";")
            for j, r in enumerate(parts):
                indices = parse_page_ranges(r.strip(), total)
                if not indices:
                    continue
                writer = PdfWriter()
                for idx in indices:
                    writer.add_page(reader.pages[idx])
                out = os.path.join(output_dir, f"{stem}_part_{j+1}.pdf")
                with open(out, "wb") as f:
                    writer.write(f)
                count += 1
                if progress_cb:
                    progress_cb((j + 1) / len(parts), f"Partie {j+1}")
        elif mode == "half":
            mid = total // 2
            for part, (start, end) in enumerate([(0, mid), (mid, total)], 1):
                writer = PdfWriter()
                for i in range(start, end):
                    writer.add_page(reader.pages[i])
                out = os.path.join(output_dir, f"{stem}_part_{part}.pdf")
                with open(out, "wb") as f:
                    writer.write(f)
                count += 1
            if progress_cb:
                progress_cb(1.0, "Terminé")

        return f"Division terminée : {count} fichier(s) dans {output_dir}"

    @staticmethod
    def compress(input_file, output_path, progress_cb=None):
        reader = PdfReader(input_file)
        writer = PdfWriter()
        total = len(reader.pages)

        for i, page in enumerate(reader.pages):
            writer.add_page(page)
            if progress_cb:
                progress_cb((i + 1) / total * 0.5, f"Lecture page {i+1}/{total}")

        for i, page in enumerate(writer.pages):
            page.compress_content_streams()
            if progress_cb:
                progress_cb(0.5 + (i + 1) / total * 0.4, f"Compression page {i+1}/{total}")

        try:
            writer.compress_identical_objects(remove_identicals=True, remove_orphans=True)
        except AttributeError:
            pass

        with open(output_path, "wb") as f:
            writer.write(f)

        if progress_cb:
            progress_cb(1.0, "Terminé")

        orig = os.path.getsize(input_file)
        new = os.path.getsize(output_path)
        ratio = (1 - new / orig) * 100 if orig > 0 else 0
        return f"Compression : {file_size_str(input_file)} → {file_size_str(output_path)} (réduction {ratio:.1f}%)"

    @staticmethod
    def rotate(input_file, output_path, angle=90, pages_spec=None, progress_cb=None):
        reader = PdfReader(input_file)
        writer = PdfWriter()
        total = len(reader.pages)

        target = set(parse_page_ranges(pages_spec, total)) if pages_spec else set(range(total))

        for i, page in enumerate(reader.pages):
            if i in target:
                page.rotate(angle)
            writer.add_page(page)
            if progress_cb:
                progress_cb((i + 1) / total, f"Page {i+1}/{total}")

        with open(output_path, "wb") as f:
            writer.write(f)
        return f"Rotation de {angle}° appliquée ({len(target)} page(s))"

    @staticmethod
    def watermark(input_file, output_path, text="", opacity=0.15, angle=45,
                  font_size=60, progress_cb=None):
        reader = PdfReader(input_file)
        writer = PdfWriter()

        # Créer le filigrane
        buf = io.BytesIO()
        c = rl_canvas.Canvas(buf, pagesize=A4)
        w, h = A4
        c.saveState()
        c.setFillColor(Color(0, 0, 0, alpha=opacity))
        c.setFont("Helvetica-Bold", font_size)
        c.translate(w / 2, h / 2)
        c.rotate(angle)
        c.drawCentredString(0, 0, text)
        c.restoreState()
        c.save()
        buf.seek(0)
        wm_page = PdfReader(buf).pages[0]

        total = len(reader.pages)
        for i, page in enumerate(reader.pages):
            page.merge_page(wm_page)
            writer.add_page(page)
            if progress_cb:
                progress_cb((i + 1) / total, f"Page {i+1}/{total}")

        with open(output_path, "wb") as f:
            writer.write(f)
        return f"Filigrane \"{text}\" ajouté à {total} page(s)"

    @staticmethod
    def add_page_numbers(input_file, output_path, position="bottom-center",
                         start=1, font_size=10, progress_cb=None):
        reader = PdfReader(input_file)
        writer = PdfWriter()
        total = len(reader.pages)
        margin = 30

        for i, page in enumerate(reader.pages):
            num = start + i
            mb = page.mediabox
            pw, ph = float(mb.width), float(mb.height)

            buf = io.BytesIO()
            c = rl_canvas.Canvas(buf, pagesize=(pw, ph))
            c.setFont("Helvetica", font_size)
            c.setFillColor(black)

            x = pw / 2 if "center" in position else (pw - margin if "right" in position else margin)
            y = ph - margin if "top" in position else margin

            c.drawCentredString(x, y, str(num))
            c.save()
            buf.seek(0)

            page.merge_page(PdfReader(buf).pages[0])
            writer.add_page(page)
            if progress_cb:
                progress_cb((i + 1) / total, f"Page {i+1}/{total}")

        with open(output_path, "wb") as f:
            writer.write(f)
        return f"Numérotation ajoutée ({total} pages, début à {start})"

    @staticmethod
    def extract_pages(input_file, output_path, pages_spec, progress_cb=None):
        reader = PdfReader(input_file)
        indices = parse_page_ranges(pages_spec, len(reader.pages))
        writer = PdfWriter()
        for j, idx in enumerate(indices):
            writer.add_page(reader.pages[idx])
            if progress_cb:
                progress_cb((j + 1) / len(indices), f"Page {idx+1}")
        with open(output_path, "wb") as f:
            writer.write(f)
        return f"{len(indices)} page(s) extraite(s)"

    @staticmethod
    def extract_text(input_file, output_path, pages_spec=None, progress_cb=None):
        with pdfplumber.open(input_file) as pdf:
            total = len(pdf.pages)
            indices = parse_page_ranges(pages_spec, total) if pages_spec else list(range(total))
            texts = []
            for j, idx in enumerate(indices):
                t = pdf.pages[idx].extract_text() or ""
                texts.append(f"--- Page {idx+1} ---\n{t}")
                if progress_cb:
                    progress_cb((j + 1) / len(indices), f"Page {idx+1}/{total}")
        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n\n".join(texts))
        return f"Texte extrait de {len(indices)} page(s)"

    @staticmethod
    def extract_images(input_file, output_dir, progress_cb=None):
        os.makedirs(output_dir, exist_ok=True)
        reader = PdfReader(input_file)
        count = 0
        total = len(reader.pages)

        for pn, page in enumerate(reader.pages):
            if progress_cb:
                progress_cb((pn + 1) / total, f"Page {pn+1}/{total}")
            res = page.get("/Resources")
            if not res or "/XObject" not in res:
                continue
            xobjs = res["/XObject"].get_object()
            for name in xobjs:
                obj = xobjs[name].get_object()
                if obj.get("/Subtype") == "/Image":
                    count += 1
                    data = obj.get_data()
                    filt = obj.get("/Filter", "")
                    try:
                        if filt == "/DCTDecode":
                            p = os.path.join(output_dir, f"p{pn+1}_img{count}.jpg")
                            with open(p, "wb") as f:
                                f.write(data)
                        elif filt == "/FlateDecode":
                            w = obj.get("/Width", 0)
                            h = obj.get("/Height", 0)
                            cs = str(obj.get("/ColorSpace", "/DeviceRGB"))
                            mode = "RGB" if "RGB" in cs else ("CMYK" if "CMYK" in cs else "L")
                            img = Image.frombytes(mode, (w, h), data)
                            p = os.path.join(output_dir, f"p{pn+1}_img{count}.png")
                            img.save(p)
                        else:
                            p = os.path.join(output_dir, f"p{pn+1}_img{count}.bin")
                            with open(p, "wb") as f:
                                f.write(data)
                    except Exception:
                        pass

        return f"{count} image(s) extraite(s)" if count else "Aucune image trouvée"

    @staticmethod
    def extract_tables(input_file, output_path, fmt="xlsx", progress_cb=None):
        with pdfplumber.open(input_file) as pdf:
            all_tables = []
            total = len(pdf.pages)
            for pn, page in enumerate(pdf.pages):
                tables = page.extract_tables()
                for tn, table in enumerate(tables):
                    if table:
                        all_tables.append({"page": pn+1, "num": tn+1, "data": table})
                if progress_cb:
                    progress_cb((pn + 1) / total, f"Page {pn+1}/{total}")

        if not all_tables:
            return "Aucun tableau trouvé"

        if fmt == "xlsx":
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for t in all_tables:
                ws = wb.create_sheet(title=f"P{t['page']}_T{t['num']}")
                for row in t["data"]:
                    ws.append(row or [])
            wb.save(output_path)
        else:
            import csv
            with open(output_path, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                for t in all_tables:
                    w.writerow([f"=== Page {t['page']}, Tableau {t['num']} ==="])
                    for row in t["data"]:
                        w.writerow(row or [])
                    w.writerow([])

        return f"{len(all_tables)} tableau(x) extrait(s)"

    @staticmethod
    def protect(input_file, output_path, password, progress_cb=None):
        reader = PdfReader(input_file)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        writer.encrypt(password, password)
        with open(output_path, "wb") as f:
            writer.write(f)
        if progress_cb:
            progress_cb(1.0, "Terminé")
        return "PDF protégé par mot de passe"

    @staticmethod
    def unlock(input_file, output_path, password, progress_cb=None):
        reader = PdfReader(input_file)
        if reader.is_encrypted:
            reader.decrypt(password)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        with open(output_path, "wb") as f:
            writer.write(f)
        if progress_cb:
            progress_cb(1.0, "Terminé")
        return "PDF déverrouillé"

    @staticmethod
    def pdf_to_word(input_file, output_path, progress_cb=None):
        if HAS_PDF2DOCX:
            cv = Pdf2DocxConverter(input_file)
            cv.convert(output_path)
            cv.close()
            if progress_cb:
                progress_cb(1.0, "Terminé")
            return "Converti en Word (mise en page préservée)"
        else:
            doc = Document()
            with pdfplumber.open(input_file) as pdf:
                total = len(pdf.pages)
                for i, page in enumerate(pdf.pages):
                    if i > 0:
                        doc.add_page_break()
                    text = page.extract_text() or ""
                    for para in text.split("\n"):
                        if para.strip():
                            doc.add_paragraph(para)
                    if progress_cb:
                        progress_cb((i + 1) / total, f"Page {i+1}/{total}")
            doc.save(output_path)
            return "Converti en Word (texte brut - installez pdf2docx pour garder la mise en page)"

    @staticmethod
    def pdf_to_images(input_file, output_dir, fmt="png", dpi=200, progress_cb=None):
        os.makedirs(output_dir, exist_ok=True)
        stem = Path(input_file).stem
        images = convert_from_path(input_file, dpi=dpi)
        total = len(images)
        for i, img in enumerate(images):
            out = os.path.join(output_dir, f"{stem}_page_{i+1}.{fmt}")
            img.save(out, fmt.upper() if fmt != "jpg" else "JPEG")
            if progress_cb:
                progress_cb((i + 1) / total, f"Page {i+1}/{total}")
        return f"{total} image(s) exportée(s)"

    @staticmethod
    def pdf_to_pptx(input_file, output_path, dpi=150, progress_cb=None):
        images = convert_from_path(input_file, dpi=dpi)
        prs = PptxPresentation()
        prs.slide_width = PptxInches(10)
        prs.slide_height = PptxInches(7.5)
        blank = prs.slide_layouts[6]
        total = len(images)

        for i, img in enumerate(images):
            slide = prs.slides.add_slide(blank)
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                img.save(tmp.name, "PNG")
                slide.shapes.add_picture(tmp.name, PptxInches(0), PptxInches(0),
                                         PptxInches(10), PptxInches(7.5))
                os.unlink(tmp.name)
            if progress_cb:
                progress_cb((i + 1) / total, f"Slide {i+1}/{total}")

        prs.save(output_path)
        return f"Converti en PowerPoint ({total} slides)"

    @staticmethod
    def images_to_pdf(input_files, output_path, progress_cb=None):
        valid = []
        for f in input_files:
            if os.path.isdir(f):
                for ext in ("*.png", "*.jpg", "*.jpeg", "*.bmp", "*.tiff"):
                    valid.extend(sorted(glob.glob(os.path.join(f, ext))))
            elif os.path.isfile(f):
                valid.append(f)
        if not valid:
            return "Aucune image valide trouvée"
        with open(output_path, "wb") as f:
            f.write(img2pdf_lib.convert(valid))
        if progress_cb:
            progress_cb(1.0, "Terminé")
        return f"{len(valid)} image(s) converties en PDF"

    @staticmethod
    def word_to_pdf(input_file, output_path, progress_cb=None):
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

        doc = Document(input_file)
        styles = getSampleStyleSheet()
        body = ParagraphStyle("Body", parent=styles["Normal"], fontSize=11, leading=14, spaceAfter=6)
        head = ParagraphStyle("Head", parent=styles["Heading1"], fontSize=16, leading=20, spaceAfter=12)

        pdf = SimpleDocTemplate(output_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
        story = []
        total = len(doc.paragraphs)

        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 6))
                continue
            text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            if para.style.name.startswith("Heading"):
                story.append(Paragraph(text, head))
            else:
                story.append(Paragraph(text, body))
            if progress_cb and i % 10 == 0:
                progress_cb((i + 1) / total, f"Paragraphe {i+1}/{total}")

        pdf.build(story)
        if progress_cb:
            progress_cb(1.0, "Terminé")
        return "Converti en PDF"

    @staticmethod
    def ocr(input_file, output_path, lang="fra", progress_cb=None):
        if not HAS_TESSERACT:
            return "ERREUR: pytesseract non installé (pip install pytesseract + installer Tesseract)"
        images = convert_from_path(input_file)
        texts = []
        total = len(images)
        for i, img in enumerate(images):
            text = pytesseract.image_to_string(img, lang=lang)
            texts.append(f"--- Page {i+1} ---\n{text}")
            if progress_cb:
                progress_cb((i + 1) / total, f"Page {i+1}/{total}")
        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n\n".join(texts))
        return f"OCR terminé ({total} pages)"


# ══════════════════════════════════════════════
#  COMPOSANTS UI RÉUTILISABLES
# ══════════════════════════════════════════════

class FileSelector(ctk.CTkFrame):
    """Sélecteur de fichier(s) avec bouton parcourir."""

    def __init__(self, parent, label="Fichier", multiple=False, filetypes=None,
                 save=False, directory=False, **kwargs):
        super().__init__(parent, fg_color="transparent", **kwargs)
        self.multiple = multiple
        self.save = save
        self.directory = directory
        self.filetypes = filetypes or [("PDF", "*.pdf"), ("Tous", "*.*")]
        self.files = []

        self.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self, text=label, font=("Segoe UI", 13, "bold")).grid(
            row=0, column=0, sticky="w", pady=(0, 4))

        row_frame = ctk.CTkFrame(self, fg_color="transparent")
        row_frame.grid(row=1, column=0, columnspan=3, sticky="ew")
        row_frame.grid_columnconfigure(0, weight=1)

        self.entry = ctk.CTkEntry(row_frame, placeholder_text="Choisir un fichier...",
                                  height=36, font=("Segoe UI", 12))
        self.entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.btn = ctk.CTkButton(row_frame, text="Parcourir", width=100, height=36,
                                 fg_color=ACCENT_COLOR, hover_color=ACCENT_HOVER,
                                 command=self._browse)
        self.btn.grid(row=0, column=1)

    def _browse(self):
        if self.directory:
            path = filedialog.askdirectory()
            if path:
                self.entry.delete(0, "end")
                self.entry.insert(0, path)
                self.files = [path]
        elif self.save:
            path = filedialog.asksaveasfilename(filetypes=self.filetypes,
                                                 defaultextension=self.filetypes[0][1].replace("*", ""))
            if path:
                self.entry.delete(0, "end")
                self.entry.insert(0, path)
                self.files = [path]
        elif self.multiple:
            paths = filedialog.askopenfilenames(filetypes=self.filetypes)
            if paths:
                self.entry.delete(0, "end")
                self.entry.insert(0, "; ".join(paths))
                self.files = list(paths)
        else:
            path = filedialog.askopenfilename(filetypes=self.filetypes)
            if path:
                self.entry.delete(0, "end")
                self.entry.insert(0, path)
                self.files = [path]

    def get(self):
        if self.files:
            return self.files
        text = self.entry.get().strip()
        if text:
            return [f.strip() for f in text.split(";") if f.strip()]
        return []

    def get_single(self):
        paths = self.get()
        return paths[0] if paths else ""


# ══════════════════════════════════════════════
#  PANNEAUX DE FONCTIONNALITÉS
# ══════════════════════════════════════════════

class ToolPanel(ctk.CTkScrollableFrame):
    """Panneau de base pour un outil."""

    def __init__(self, parent, app, **kwargs):
        super().__init__(parent, fg_color="transparent", **kwargs)
        self.app = app
        self.grid_columnconfigure(0, weight=1)
        self._row = 0

    def add_widget(self, widget, pady=(0, 12)):
        widget.grid(row=self._row, column=0, sticky="ew", padx=16, pady=pady)
        self._row += 1
        return widget

    def add_label(self, text, size=13, bold=False):
        font = ("Segoe UI", size, "bold") if bold else ("Segoe UI", size)
        lbl = ctk.CTkLabel(self, text=text, font=font, anchor="w")
        return self.add_widget(lbl, pady=(8, 4))

    def add_run_button(self, text="Exécuter", command=None):
        btn = ctk.CTkButton(self, text=text, height=42, font=("Segoe UI", 14, "bold"),
                            fg_color=ACCENT_COLOR, hover_color=ACCENT_HOVER,
                            command=command)
        return self.add_widget(btn, pady=(16, 8))

    def run_task(self, func, *args, **kwargs):
        """Lance une tâche dans un thread séparé."""
        self.app.set_progress(0, "Démarrage...")

        def _worker():
            try:
                result = func(*args, progress_cb=self.app.set_progress, **kwargs)
                self.app.after(0, lambda: self.app.task_done(result))
            except Exception as e:
                self.app.after(0, lambda: self.app.task_error(str(e)))

        threading.Thread(target=_worker, daemon=True).start()


class MergePanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Fusionner des PDFs", size=18, bold=True)
        self.add_label("Combinez plusieurs fichiers PDF en un seul document.")

        self.input = FileSelector(self, "Fichiers PDF à fusionner", multiple=True)
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Fusionner", self._run)

    def _run(self):
        files = self.input.get()
        out = self.output.get_single() or "merged.pdf"
        if len(files) < 2:
            messagebox.showwarning("Attention", "Sélectionnez au moins 2 fichiers PDF.")
            return
        self.run_task(PDFEngine.merge, files, out)


class SplitPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Diviser un PDF", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Mode de division")
        self.mode = StringVar(value="each")
        modes = ctk.CTkFrame(self, fg_color="transparent")
        for val, txt in [("each", "Chaque page"), ("half", "En deux"), ("range", "Par plages")]:
            ctk.CTkRadioButton(modes, text=txt, variable=self.mode, value=val,
                               font=("Segoe UI", 12)).pack(side="left", padx=(0, 16))
        self.add_widget(modes)

        self.add_label("Plages (si mode plages)")
        self.ranges = ctk.CTkEntry(self, placeholder_text="ex: 1-3;4-6;7-10", height=36)
        self.add_widget(self.ranges)

        self.output = FileSelector(self, "Dossier de sortie", directory=True)
        self.add_widget(self.output)

        self.add_run_button("Diviser", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_split")
        self.run_task(PDFEngine.split, f, out, self.mode.get(), self.ranges.get() or None)


class CompressPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Compresser un PDF", size=18, bold=True)
        self.add_label("Réduisez la taille de vos fichiers PDF.")

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Compresser", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_compressed.pdf")
        self.run_task(PDFEngine.compress, f, out)


class RotatePanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Rotation de pages", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Angle de rotation")
        self.angle = IntVar(value=90)
        angles = ctk.CTkFrame(self, fg_color="transparent")
        for a in [90, 180, 270]:
            ctk.CTkRadioButton(angles, text=f"{a}°", variable=self.angle, value=a,
                               font=("Segoe UI", 12)).pack(side="left", padx=(0, 16))
        self.add_widget(angles)

        self.add_label("Pages (vide = toutes)")
        self.pages = ctk.CTkEntry(self, placeholder_text="ex: 1,3,5-8", height=36)
        self.add_widget(self.pages)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Appliquer la rotation", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_rotated.pdf")
        pages = self.pages.get().strip() or None
        self.run_task(PDFEngine.rotate, f, out, self.angle.get(), pages)


class WatermarkPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Ajouter un filigrane", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Texte du filigrane")
        self.text = ctk.CTkEntry(self, placeholder_text="CONFIDENTIEL", height=36)
        self.add_widget(self.text)

        row = ctk.CTkFrame(self, fg_color="transparent")
        row.grid_columnconfigure((0, 1, 2), weight=1)

        ctk.CTkLabel(row, text="Opacité", font=("Segoe UI", 12)).grid(row=0, column=0, sticky="w")
        self.opacity = ctk.CTkSlider(row, from_=0.05, to=0.5, number_of_steps=9)
        self.opacity.set(0.15)
        self.opacity.grid(row=1, column=0, sticky="ew", padx=(0, 8))

        ctk.CTkLabel(row, text="Angle", font=("Segoe UI", 12)).grid(row=0, column=1, sticky="w")
        self.angle_entry = ctk.CTkEntry(row, height=36, placeholder_text="45")
        self.angle_entry.insert(0, "45")
        self.angle_entry.grid(row=1, column=1, sticky="ew", padx=(0, 8))

        ctk.CTkLabel(row, text="Taille police", font=("Segoe UI", 12)).grid(row=0, column=2, sticky="w")
        self.fontsize = ctk.CTkEntry(row, height=36, placeholder_text="60")
        self.fontsize.insert(0, "60")
        self.fontsize.grid(row=1, column=2, sticky="ew")

        self.add_widget(row)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Appliquer le filigrane", self._run)

    def _run(self):
        f = self.input.get_single()
        text = self.text.get().strip()
        if not f or not text:
            messagebox.showwarning("Attention", "Sélectionnez un fichier et entrez un texte.")
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_watermarked.pdf")
        angle = int(self.angle_entry.get() or 45)
        fs = int(self.fontsize.get() or 60)
        self.run_task(PDFEngine.watermark, f, out, text, self.opacity.get(), angle, fs)


class NumberPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Numéroter les pages", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Position")
        self.position = StringVar(value="bottom-center")
        pos_frame = ctk.CTkFrame(self, fg_color="transparent")
        for val, txt in [("bottom-center", "Bas centre"), ("bottom-right", "Bas droite"),
                         ("top-center", "Haut centre"), ("top-right", "Haut droite")]:
            ctk.CTkRadioButton(pos_frame, text=txt, variable=self.position, value=val,
                               font=("Segoe UI", 12)).pack(side="left", padx=(0, 12))
        self.add_widget(pos_frame)

        self.add_label("Numéro de départ")
        self.start = ctk.CTkEntry(self, height=36, placeholder_text="1")
        self.start.insert(0, "1")
        self.add_widget(self.start)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Numéroter", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_numbered.pdf")
        start = int(self.start.get() or 1)
        self.run_task(PDFEngine.add_page_numbers, f, out, self.position.get(), start)


class ExtractPagesPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Extraire des pages", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Pages à extraire")
        self.pages = ctk.CTkEntry(self, placeholder_text="ex: 1,3,5-8,12", height=36)
        self.add_widget(self.pages)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Extraire", self._run)

    def _run(self):
        f = self.input.get_single()
        pages = self.pages.get().strip()
        if not f or not pages:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_extracted.pdf")
        self.run_task(PDFEngine.extract_pages, f, out, pages)


class ExtractTextPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Extraire le texte", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Pages (vide = toutes)")
        self.pages = ctk.CTkEntry(self, placeholder_text="ex: 1-5", height=36)
        self.add_widget(self.pages)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("Texte", "*.txt")])
        self.add_widget(self.output)

        self.add_run_button("Extraire le texte", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".txt"))
        pages = self.pages.get().strip() or None
        self.run_task(PDFEngine.extract_text, f, out, pages)


class ExtractImagesPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Extraire les images", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.output = FileSelector(self, "Dossier de sortie", directory=True)
        self.add_widget(self.output)

        self.add_run_button("Extraire les images", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_images")
        self.run_task(PDFEngine.extract_images, f, out)


class ExtractTablesPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Extraire les tableaux", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Format de sortie")
        self.fmt = StringVar(value="xlsx")
        fmt_frame = ctk.CTkFrame(self, fg_color="transparent")
        ctk.CTkRadioButton(fmt_frame, text="Excel (.xlsx)", variable=self.fmt, value="xlsx").pack(side="left", padx=(0, 16))
        ctk.CTkRadioButton(fmt_frame, text="CSV (.csv)", variable=self.fmt, value="csv").pack(side="left")
        self.add_widget(fmt_frame)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
        self.add_widget(self.output)

        self.add_run_button("Extraire les tableaux", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        ext = ".xlsx" if self.fmt.get() == "xlsx" else ".csv"
        out = self.output.get_single() or str(Path(f).with_suffix(ext))
        self.run_task(PDFEngine.extract_tables, f, out, self.fmt.get())


class ProtectPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Protéger par mot de passe", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.add_label("Mot de passe")
        self.password = ctk.CTkEntry(self, show="*", placeholder_text="Mot de passe", height=36)
        self.add_widget(self.password)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Protéger", self._run)

    def _run(self):
        f = self.input.get_single()
        pwd = self.password.get()
        if not f or not pwd:
            messagebox.showwarning("Attention", "Fichier et mot de passe requis.")
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_protected.pdf")
        self.run_task(PDFEngine.protect, f, out, pwd)


class UnlockPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Déverrouiller un PDF", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF protégé")
        self.add_widget(self.input)

        self.add_label("Mot de passe")
        self.password = ctk.CTkEntry(self, show="*", placeholder_text="Mot de passe", height=36)
        self.add_widget(self.password)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Déverrouiller", self._run)

    def _run(self):
        f = self.input.get_single()
        pwd = self.password.get()
        if not f or not pwd:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_unlocked.pdf")
        self.run_task(PDFEngine.unlock, f, out, pwd)


class Pdf2WordPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("PDF → Word", size=18, bold=True)
        self.add_label("Convertissez un PDF en document Word éditable.")

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("Word", "*.docx")])
        self.add_widget(self.output)

        self.add_run_button("Convertir en Word", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".docx"))
        self.run_task(PDFEngine.pdf_to_word, f, out)


class Pdf2ExcelPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("PDF → Excel", size=18, bold=True)
        self.add_label("Extrait les tableaux d'un PDF vers un fichier Excel.")

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("Excel", "*.xlsx")])
        self.add_widget(self.output)

        self.add_run_button("Convertir en Excel", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".xlsx"))
        self.run_task(PDFEngine.extract_tables, f, out, "xlsx")


class Pdf2ImgPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("PDF → Images", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        row = ctk.CTkFrame(self, fg_color="transparent")
        row.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(row, text="Format", font=("Segoe UI", 12)).grid(row=0, column=0, sticky="w")
        self.fmt = StringVar(value="png")
        fmt_frame = ctk.CTkFrame(row, fg_color="transparent")
        ctk.CTkRadioButton(fmt_frame, text="PNG", variable=self.fmt, value="png").pack(side="left", padx=(0, 12))
        ctk.CTkRadioButton(fmt_frame, text="JPG", variable=self.fmt, value="jpg").pack(side="left")
        fmt_frame.grid(row=1, column=0, sticky="w")

        ctk.CTkLabel(row, text="DPI", font=("Segoe UI", 12)).grid(row=0, column=1, sticky="w")
        self.dpi = ctk.CTkEntry(row, height=36, placeholder_text="200")
        self.dpi.insert(0, "200")
        self.dpi.grid(row=1, column=1, sticky="ew")

        self.add_widget(row)

        self.output = FileSelector(self, "Dossier de sortie", directory=True)
        self.add_widget(self.output)

        self.add_run_button("Convertir en images", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).parent / f"{Path(f).stem}_images")
        dpi = int(self.dpi.get() or 200)
        self.run_task(PDFEngine.pdf_to_images, f, out, self.fmt.get(), dpi)


class Pdf2PptxPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("PDF → PowerPoint", size=18, bold=True)

        self.input = FileSelector(self, "Fichier PDF")
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("PowerPoint", "*.pptx")])
        self.add_widget(self.output)

        self.add_run_button("Convertir en PowerPoint", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".pptx"))
        self.run_task(PDFEngine.pdf_to_pptx, f, out)


class Img2PdfPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Images → PDF", size=18, bold=True)

        self.input = FileSelector(self, "Images (PNG, JPG...)", multiple=True,
                                  filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp *.tiff"),
                                             ("Tous", "*.*")])
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier PDF de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Créer le PDF", self._run)

    def _run(self):
        files = self.input.get()
        out = self.output.get_single() or "images_combined.pdf"
        if not files:
            return
        self.run_task(PDFEngine.images_to_pdf, files, out)


class Word2PdfPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("Word → PDF", size=18, bold=True)

        self.input = FileSelector(self, "Fichier Word (.docx)",
                                  filetypes=[("Word", "*.docx")])
        self.add_widget(self.input)

        self.output = FileSelector(self, "Fichier PDF de sortie", save=True,
                                   filetypes=[("PDF", "*.pdf")])
        self.add_widget(self.output)

        self.add_run_button("Convertir en PDF", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".pdf"))
        self.run_task(PDFEngine.word_to_pdf, f, out)


class OcrPanel(ToolPanel):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.add_label("OCR - Reconnaissance de texte", size=18, bold=True)
        self.add_label("Extrait le texte d'un PDF scanné via OCR.")

        self.input = FileSelector(self, "Fichier PDF scanné")
        self.add_widget(self.input)

        self.add_label("Langue")
        self.lang = ctk.CTkEntry(self, height=36, placeholder_text="fra")
        self.lang.insert(0, "fra")
        self.add_widget(self.lang)

        self.output = FileSelector(self, "Fichier de sortie", save=True,
                                   filetypes=[("Texte", "*.txt")])
        self.add_widget(self.output)

        self.add_run_button("Lancer l'OCR", self._run)

    def _run(self):
        f = self.input.get_single()
        if not f:
            return
        out = self.output.get_single() or str(Path(f).with_suffix(".txt"))
        self.run_task(PDFEngine.ocr, f, out, self.lang.get() or "fra")


# Mapping tool_id → Panel class
PANEL_MAP = {
    "merge": MergePanel,
    "split": SplitPanel,
    "compress": CompressPanel,
    "rotate": RotatePanel,
    "watermark": WatermarkPanel,
    "number": NumberPanel,
    "extract_pages": ExtractPagesPanel,
    "extract_text": ExtractTextPanel,
    "extract_images": ExtractImagesPanel,
    "extract_tables": ExtractTablesPanel,
    "protect": ProtectPanel,
    "unlock": UnlockPanel,
    "pdf2word": Pdf2WordPanel,
    "pdf2excel": Pdf2ExcelPanel,
    "pdf2img": Pdf2ImgPanel,
    "pdf2pptx": Pdf2PptxPanel,
    "img2pdf": Img2PdfPanel,
    "word2pdf": Word2PdfPanel,
    "ocr": OcrPanel,
}


# ══════════════════════════════════════════════
#  APPLICATION PRINCIPALE
# ══════════════════════════════════════════════

class PDFToolkitApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.geometry("1100x750")
        self.minsize(900, 600)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        self._current_panel = None
        self._sidebar_buttons = {}

        self._build_sidebar()
        self._build_main_area()
        self._show_home()

    # ── Sidebar ──────────────────────────────

    def _build_sidebar(self):
        sidebar = ctk.CTkScrollableFrame(self, width=230, corner_radius=0,
                                          fg_color=BG_SIDEBAR)
        sidebar.grid(row=0, column=0, sticky="nsew")

        # Logo / titre
        title_frame = ctk.CTkFrame(sidebar, fg_color="transparent")
        title_frame.pack(fill="x", padx=12, pady=(16, 8))

        ctk.CTkLabel(title_frame, text="PDF", font=("Segoe UI", 28, "bold"),
                     text_color=ACCENT_COLOR).pack(side="left")
        ctk.CTkLabel(title_frame, text=" Toolkit", font=("Segoe UI", 28),
                     text_color=FG_TEXT).pack(side="left")

        ctk.CTkLabel(sidebar, text=f"v{APP_VERSION}", font=("Segoe UI", 11),
                     text_color="#666").pack(anchor="w", padx=16)

        sep = ctk.CTkFrame(sidebar, height=1, fg_color="#333")
        sep.pack(fill="x", padx=12, pady=(12, 8))

        # Catégories et boutons
        for cat_name, tools in CATEGORIES.items():
            ctk.CTkLabel(sidebar, text=cat_name.upper(), font=("Segoe UI", 10, "bold"),
                         text_color="#888").pack(anchor="w", padx=16, pady=(12, 4))

            for tool_id, tool_name, tool_desc in tools:
                btn = ctk.CTkButton(
                    sidebar, text=f"  {tool_name}", anchor="w",
                    font=("Segoe UI", 13), height=34,
                    fg_color="transparent", hover_color="#2A2A4A",
                    text_color=FG_TEXT,
                    command=lambda tid=tool_id: self._show_tool(tid)
                )
                btn.pack(fill="x", padx=8, pady=1)
                self._sidebar_buttons[tool_id] = btn

    # ── Zone principale ──────────────────────

    def _build_main_area(self):
        self.main_frame = ctk.CTkFrame(self, fg_color="#0F0F1A", corner_radius=0)
        self.main_frame.grid(row=0, column=1, sticky="nsew")
        self.main_frame.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_columnconfigure(0, weight=1)

        # Barre de progression (en bas)
        self.progress_frame = ctk.CTkFrame(self.main_frame, height=40, fg_color="#1A1A2E")
        self.progress_frame.grid(row=1, column=0, sticky="ew")
        self.progress_frame.grid_columnconfigure(1, weight=1)

        self.progress_label = ctk.CTkLabel(self.progress_frame, text="Prêt",
                                           font=("Segoe UI", 11), text_color="#AAA")
        self.progress_label.grid(row=0, column=0, padx=12, pady=6)

        self.progress_bar = ctk.CTkProgressBar(self.progress_frame, height=8,
                                                progress_color=ACCENT_COLOR)
        self.progress_bar.grid(row=0, column=1, sticky="ew", padx=(0, 12), pady=6)
        self.progress_bar.set(0)

    def _show_home(self):
        self._clear_panel()

        home = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        home.grid(row=0, column=0, sticky="nsew")

        ctk.CTkLabel(home, text=f"Bienvenue dans {APP_NAME}",
                     font=("Segoe UI", 26, "bold")).pack(pady=(40, 8))
        ctk.CTkLabel(home, text="Sélectionnez un outil dans le menu de gauche pour commencer.",
                     font=("Segoe UI", 14), text_color="#AAA").pack(pady=(0, 30))

        # Grille de cartes
        grid = ctk.CTkFrame(home, fg_color="transparent")
        grid.pack(fill="both", padx=24)

        col = 0
        row = 0
        for cat_name, tools in CATEGORIES.items():
            for tool_id, tool_name, tool_desc in tools:
                card = ctk.CTkFrame(grid, fg_color=BG_CARD, corner_radius=12, height=90)
                card.grid(row=row, column=col, padx=8, pady=8, sticky="nsew")
                grid.grid_columnconfigure(col, weight=1)

                inner = ctk.CTkFrame(card, fg_color="transparent")
                inner.pack(fill="both", padx=14, pady=12)

                ctk.CTkLabel(inner, text=tool_name, font=("Segoe UI", 14, "bold"),
                             anchor="w").pack(fill="x")
                ctk.CTkLabel(inner, text=tool_desc, font=("Segoe UI", 11),
                             text_color="#999", anchor="w", wraplength=200).pack(fill="x", pady=(2, 0))

                # Rendre la carte cliquable
                for widget in [card, inner] + list(inner.winfo_children()):
                    widget.bind("<Button-1>", lambda e, tid=tool_id: self._show_tool(tid))
                    widget.configure(cursor="hand2")

                col += 1
                if col >= 3:
                    col = 0
                    row += 1

        self._current_panel = home

    def _show_tool(self, tool_id):
        self._clear_panel()
        self._highlight_button(tool_id)

        panel_class = PANEL_MAP.get(tool_id)
        if panel_class:
            panel = panel_class(self.main_frame, self)
            panel.grid(row=0, column=0, sticky="nsew")
            self._current_panel = panel

    def _clear_panel(self):
        if self._current_panel:
            self._current_panel.destroy()
            self._current_panel = None

    def _highlight_button(self, active_id):
        for tid, btn in self._sidebar_buttons.items():
            if tid == active_id:
                btn.configure(fg_color=ACCENT_COLOR, hover_color=ACCENT_HOVER)
            else:
                btn.configure(fg_color="transparent", hover_color="#2A2A4A")

    # ── Progression ──────────────────────────

    def set_progress(self, value, text=""):
        self.after(0, self._update_progress, value, text)

    def _update_progress(self, value, text):
        self.progress_bar.set(min(1.0, max(0.0, value)))
        if text:
            self.progress_label.configure(text=text)

    def task_done(self, message):
        self.progress_bar.set(1.0)
        self.progress_label.configure(text=message)
        messagebox.showinfo("Terminé", message)
        self.after(3000, lambda: self._update_progress(0, "Prêt"))

    def task_error(self, message):
        self.progress_bar.set(0)
        self.progress_label.configure(text=f"Erreur : {message}")
        messagebox.showerror("Erreur", message)


# ══════════════════════════════════════════════
#  POINT D'ENTRÉE
# ══════════════════════════════════════════════

if __name__ == "__main__":
    app = PDFToolkitApp()
    app.mainloop()
