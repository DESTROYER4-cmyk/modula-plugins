#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_xlam.py — Générateur automatique du complément Excel Modula-Metre-BTP.xlam
=================================================================================
Exécution requise sous Windows avec Microsoft Excel et pywin32 installés :
    pip install pywin32
    python build_xlam.py

Options CLI :
    --input   Chemin vers le module VBA (.bas)
    --output  Chemin du fichier complément généré (.xlam)

Prérequis Excel (une seule fois) :
    Fichier -> Options -> Centre de gestion de la confidentialité ->
    Paramètres -> Paramètres des macros -> Cocher
    "Accès approuvé au modèle d'objet du projet VBA".
"""

from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path

XL_OPEN_XML_ADDIN = 55  # Constante Excel : xlOpenXMLAddIn (.xlam)


def parse_args() -> argparse.Namespace:
    script_dir = Path(__file__).resolve().parent
    repo_root = script_dir.parent.parent
    default_input = script_dir / "ModulaMetreBTP.bas"
    default_output = repo_root / "resources" / "downloads" / "Modula-Metre-BTP.xlam"

    parser = argparse.ArgumentParser(
        description="Compile ModulaMetreBTP.bas en complément Excel Modula-Metre-BTP.xlam"
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=default_input,
        help=f"Fichier source .bas (défaut : {default_input})",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=default_output,
        help=f"Fichier cible .xlam (défaut : {default_output})",
    )
    return parser.parse_args()


def transcode_bas_to_cp1252(src_path: Path) -> Path:
    """
    Transcode le .bas UTF-8 en Windows-1252 avec fins de ligne CRLF afin que
    les accents français s'affichent correctement dans l'éditeur VBA de Windows.
    """
    raw_text = src_path.read_text(encoding="utf-8")
    normalized = raw_text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    encoded = normalized.encode("cp1252", errors="replace")

    tmp = tempfile.NamedTemporaryFile(
        prefix="ModulaMetreBTP_", suffix=".bas", delete=False
    )
    try:
        tmp.write(encoded)
        tmp.close()
    except Exception:
        tmp.close()
        if os.path.exists(tmp.name):
            os.unlink(tmp.name)
        raise
    return Path(tmp.name)


def build_xlam(input_bas: Path, output_xlam: Path) -> None:
    if sys.platform != "win32":
        sys.exit(
            "[ERREUR] build_xlam.py doit être exécuté sous Windows avec "
            "Microsoft Excel installé (COM win32com.client).\n"
            "Alternative : importez directement ModulaMetreBTP.bas dans Excel "
            "via Alt+F11 -> Fichier -> Importer un fichier."
        )

    if not input_bas.is_file():
        sys.exit(f"[ERREUR] Module VBA introuvable : {input_bas}")

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        sys.exit(
            "[ERREUR] Le paquet pywin32 n'est pas installé.\n"
            "Installez-le avec : pip install pywin32"
        )

    output_xlam = output_xlam.resolve()
    output_xlam.parent.mkdir(parents=True, exist_ok=True)
    if output_xlam.exists():
        output_xlam.unlink()

    temp_bas = transcode_bas_to_cp1252(input_bas)
    excel = None
    wb = None

    try:
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        # Création d'un nouveau classeur vierge
        wb = excel.Workbooks.Add()

        # Injection du module VBA ModulaMetreBTP.bas
        try:
            vb_project = wb.VBProject
        except Exception as exc:
            raise RuntimeError(
                "Accès refusé au projet VBA. Activez l'option Excel : "
                "Fichier > Options > Centre de gestion de la confidentialité > "
                "Paramètres des macros > 'Accès approuvé au modèle d'objet du projet VBA'."
            ) from exc

        vb_project.VBComponents.Import(str(temp_bas))

        # Métadonnées du complément
        wb.BuiltinDocumentProperties("Title").Value = "Modula Métré BTP v1.0"
        wb.BuiltinDocumentProperties("Subject").Value = "Complément Excel d'avant-métré BTP"
        wb.BuiltinDocumentProperties("Author").Value = "Modula Plugins"
        wb.BuiltinDocumentProperties("Comments").Value = (
            "Complément Excel .xlam : 5 UDF BTP + génération automatique de 6 onglets chaînés."
        )

        # Sauvegarde en format OpenXML Add-In (.xlam)
        wb.SaveAs(str(output_xlam), FileFormat=XL_OPEN_XML_ADDIN)
        print(f"[OK] Complément généré avec succès : {output_xlam}")
        print(f"[OK] Taille : {output_xlam.stat().st_size:,} octets".replace(",", " "))

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        if temp_bas.exists():
            try:
                temp_bas.unlink()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def main() -> None:
    args = parse_args()
    build_xlam(args.input, args.output)


if __name__ == "__main__":
    main()
