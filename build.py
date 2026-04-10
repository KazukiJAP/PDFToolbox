#!/usr/bin/env python3
"""
PDF Toolkit - Script de build universel
========================================
Ce script détecte automatiquement votre OS et vos chemins
pour créer un exécutable (.exe sur Windows, .app sur Mac).

Usage :
  python build.py              # Build standard
  python build.py --onedir     # Mode dossier (plus rapide, moins portable)
  python build.py --debug      # Avec console pour voir les erreurs
"""

import subprocess
import sys
import os
import platform
import shutil
from pathlib import Path


def run(cmd, check=True):
    """Exécute une commande et affiche la sortie."""
    print(f"  > {cmd}")
    result = subprocess.run(cmd, shell=True, capture_output=False)
    if check and result.returncode != 0:
        print(f"\n[ERREUR] La commande a échoué (code {result.returncode})")
        return False
    return True


def find_package_path(package_name):
    """Trouve le chemin d'installation d'un package Python."""
    try:
        mod = __import__(package_name)
        if hasattr(mod, '__path__'):
            return mod.__path__[0]
        return os.path.dirname(mod.__file__)
    except ImportError:
        return None


def main():
    import argparse
    parser = argparse.ArgumentParser(description="Build PDF Toolkit")
    parser.add_argument("--onedir", action="store_true",
                        help="Mode dossier au lieu de fichier unique")
    parser.add_argument("--debug", action="store_true",
                        help="Garder la console pour le debug")
    parser.add_argument("--skip-install", action="store_true",
                        help="Ne pas installer les dépendances")
    args = parser.parse_args()

    is_windows = platform.system() == "Windows"
    is_mac = platform.system() == "Darwin"
    separator = ";" if is_windows else ":"

    print()
    print("=" * 50)
    print("  PDF Toolkit - Build")
    print(f"  OS : {platform.system()} {platform.machine()}")
    print(f"  Python : {sys.version.split()[0]}")
    print("=" * 50)
    print()

    # ── Étape 1 : Installer les dépendances ──
    if not args.skip_install:
        print("[1/4] Installation des dépendances...")
        run(f"{sys.executable} -m pip install -r requirements.txt")
        run(f"{sys.executable} -m pip install pyinstaller")
    else:
        print("[1/4] Installation ignorée (--skip-install)")
    print()

    # ── Étape 2 : Vérifier les packages critiques ──
    print("[2/4] Vérification des packages...")
    required_packages = [
        "customtkinter", "pypdf", "pdfplumber", "reportlab",
        "PIL", "pdf2image", "img2pdf", "docx", "openpyxl", "pptx"
    ]
    all_ok = True
    for pkg in required_packages:
        path = find_package_path(pkg)
        if path:
            print(f"  OK  {pkg} -> {path}")
        else:
            print(f"  !!  {pkg} -> NON TROUVÉ")
            all_ok = False

    if not all_ok:
        print("\n[ERREUR] Certains packages sont manquants.")
        print("Exécutez : pip install -r requirements.txt")
        sys.exit(1)
    print()

    # ── Étape 3 : Trouver customtkinter ──
    ctk_path = find_package_path("customtkinter")
    print(f"  customtkinter trouvé : {ctk_path}")

    # ── Étape 4 : Construire avec PyInstaller ──
    print("[3/4] Construction de l'exécutable...")

    # Choisir l'icône selon l'OS
    icon_file = "icon.ico" if is_windows else "icon.png"
    if not os.path.exists(icon_file):
        icon_file = "icon.png"
    icon_flag = f'--icon="{icon_file}"' if os.path.exists(icon_file) else ""

    # Mode fichier unique ou dossier
    mode_flag = "--onedir" if args.onedir else "--onefile"

    # Console ou pas
    window_flag = "" if args.debug else "--windowed"

    # Construction de la commande PyInstaller
    cmd_parts = [
        f'"{sys.executable}" -m PyInstaller',
        f'--name "PDF_Toolkit"',
        mode_flag,
        window_flag,
        icon_flag,
        f'--add-data "{ctk_path}{separator}customtkinter/"',
        "--hidden-import=pypdf",
        "--hidden-import=pypdf._crypt_providers",
        "--hidden-import=pypdf._crypt_providers._cryptography",
        "--hidden-import=pdfplumber",
        "--hidden-import=reportlab",
        "--hidden-import=reportlab.graphics",
        "--hidden-import=reportlab.lib",
        "--hidden-import=reportlab.pdfbase._fontdata",
        "--hidden-import=PIL",
        "--hidden-import=PIL.Image",
        "--hidden-import=pdf2image",
        "--hidden-import=img2pdf",
        "--hidden-import=docx",
        "--hidden-import=openpyxl",
        "--hidden-import=pptx",
        "--hidden-import=customtkinter",
        "--collect-all customtkinter",
        "--collect-all reportlab",
        "--collect-submodules pypdf",
        "--collect-submodules pdfplumber",
        "--noconfirm",
        "--clean",
        "pdf_toolkit_gui.py"
    ]

    # Ajouter pdf2docx si disponible
    if find_package_path("pdf2docx"):
        cmd_parts.insert(-1, "--hidden-import=pdf2docx")
        cmd_parts.insert(-1, "--collect-all pdf2docx")

    cmd = " ".join(filter(None, cmd_parts))
    print()
    success = run(cmd)

    if not success:
        print()
        print("[ERREUR] Le build a échoué.")
        print()
        print("Solutions possibles :")
        print("  1. Relancez avec --debug pour voir les erreurs :")
        print("     python build.py --debug")
        print()
        print("  2. Essayez le mode dossier (plus compatible) :")
        print("     python build.py --onedir")
        print()
        print("  3. Vérifiez que PyInstaller est installé :")
        print("     pip install pyinstaller")
        sys.exit(1)

    print()

    # ── Étape 5 : Vérifier le résultat ──
    print("[4/4] Vérification du résultat...")

    if args.onedir:
        exe_dir = Path("dist") / "PDF_Toolkit"
        if is_windows:
            exe_path = exe_dir / "PDF_Toolkit.exe"
        elif is_mac:
            exe_path = exe_dir / "PDF_Toolkit"
        else:
            exe_path = exe_dir / "PDF_Toolkit"
    else:
        if is_windows:
            exe_path = Path("dist") / "PDF_Toolkit.exe"
        elif is_mac:
            # PyInstaller crée un .app en mode --windowed sur Mac
            exe_path = Path("dist") / "PDF_Toolkit.app"
            if not exe_path.exists():
                exe_path = Path("dist") / "PDF_Toolkit"
        else:
            exe_path = Path("dist") / "PDF_Toolkit"

    if exe_path.exists():
        if exe_path.is_file():
            size = os.path.getsize(exe_path)
            size_mb = size / (1024 * 1024)
            print(f"  Exécutable : {exe_path}")
            print(f"  Taille     : {size_mb:.1f} Mo")
        else:
            print(f"  Application : {exe_path}")

        print()
        print("=" * 50)
        print("  BUILD RÉUSSI !")
        print(f"  -> {exe_path.resolve()}")
        print("=" * 50)
        print()

        if is_windows:
            print("Pour créer un installeur Windows :")
            print("  1. Installez Inno Setup : https://jrsoftware.org/isdl.php")
            print("  2. Ouvrez installer.iss avec Inno Setup")
            print("  3. Cliquez sur Compile")
            print()

    else:
        print(f"  [ATTENTION] Exécutable non trouvé à {exe_path}")
        print()
        print("  Contenu du dossier dist/ :")
        dist = Path("dist")
        if dist.exists():
            for item in dist.iterdir():
                mark = "DIR " if item.is_dir() else "FILE"
                print(f"    [{mark}] {item.name}")
        else:
            print("    (dossier dist/ introuvable)")
        print()
        print("  Essayez avec --debug pour diagnostiquer :")
        print("    python build.py --debug")


if __name__ == "__main__":
    main()
