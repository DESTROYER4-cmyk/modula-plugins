#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_xlam.py — Compilateur automatique du complément Excel Modula Métré BTP v1.0 (.xlam)

Usage (sous Windows avec Microsoft Excel installé et pywin32) :
    pip install pywin32
    python plugins-source/modula-metre-btp/build_xlam.py

Options facultatives :
    --bas    Chemin vers le module VBA (.bas) [défaut : ./ModulaMetreBTP.bas]
    --output Chemin de sortie du fichier .xlam
             [défaut : <racine_projet>/resources/downloads/Modula-Metre-BTP.xlam]

Prérequis Excel (une seule fois) :
    Fichier > Options > Centre de gestion de la confidentialité
    > Paramètres du Centre de gestion de la confidentialité
    > Paramètres des macros
    > Cocher "Accès approuvé au modèle d'objet du projet VBA"
"""

from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path

# Constante Excel : xlOpenXMLAddIn (.xlam)
XL_OPEN_XML_ADDIN = 55


def detect_paths() -> tuple[Path, Path]:
    """Détermine automatiquement les chemins par défaut du .bas et du .xlam."""
    script_dir = Path(__file__).resolve().parent
    bas_path = script_dir / "ModulaMetreBTP.bas"

    # Remonte jusqu'à la racine du dépôt (plugins-source/modula-metre-btp -> racine)
    project_root = script_dir.parent.parent
    output_path = project_root / "resources" / "downloads" / "Modula-Metre-BTP.xlam"
    return bas_path, output_path


def prepare_cp1252_bas(bas_source: Path) -> Path:
    """
    Convertit le fichier .bas UTF-8 en Windows-1252 (ANSI) avec fins de ligne CRLF.
    L'éditeur VBA d'Excel sous Windows importe nativement en ANSI cp1252 :
    cette étape évite toute corruption des accents français (é, è, ê, à, ç, ², ³).
    """
    raw_text = bas_source.read_text(encoding="utf-8-sig")
    normalized = raw_text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")

    try:
        encoded = normalized.encode("cp1252")
    except UnicodeEncodeError as exc:
        bad_char = normalized[exc.start : exc.end]
        raise ValueError(
            f"Caractère non supporté par Windows-1252 (cp1252) dans {bas_source.name} : "
            f"{bad_char!r} (position {exc.start}). Remplacez-le par un équivalent ANSI."
        ) from exc

    tmp = tempfile.NamedTemporaryFile(
        prefix="ModulaMetreBTP_",
        suffix=".bas",
        delete=False,
    )
    try:
        tmp.write(encoded)
    finally:
        tmp.close()

    return Path(tmp.name)


def build_xlam(bas_path: Path, output_path: Path) -> None:
    """Crée le complément Excel .xlam et y injecte le module VBA ModulaMetreBTP."""
    if sys.platform != "win32":
        raise RuntimeError(
            "Ce script nécessite Windows et Microsoft Excel (via win32com.client).\n"
            "Exécutez-le sur un poste Windows après avoir installé : pip install pywin32"
        )

    try:
        import pywintypes
        import win32com.client as win32
    except ImportError as exc:
        raise RuntimeError(
            "Le module 'pywin32' est manquant. Installez-le avec :\n"
            "    pip install pywin32"
        ) from exc

    if not bas_path.is_file():
        raise FileNotFoundError(f"Module VBA introuvable : {bas_path}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_bas = prepare_cp1252_bas(bas_path)

    excel = None
    wb = None

    try:
        print(f"[1/4] Conversion ANSI cp1252 terminée : {tmp_bas.name}")
        print("[2/4] Démarrage d'Excel en arrière-plan...")
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb = excel.Workbooks.Add()

        # Injection du module VBA
        print(f"[3/4] Injection du module VBA : {bas_path.name}")
        try:
            vb_project = wb.VBProject
            vb_component = vb_project.VBComponents.Import(str(tmp_bas))
            print(f"      Module importé : {vb_component.Name}")
        except pywintypes.com_error as exc:
            raise RuntimeError(
                "Impossible d'accéder au projet VBA d'Excel.\n"
                "Activez l'option suivante dans Excel puis relancez le script :\n"
                "  Fichier > Options > Centre de gestion de la confidentialité\n"
                "  > Paramètres du Centre de gestion de la confidentialité\n"
                "  > Paramètres des macros\n"
                "  > Cocher 'Accès approuvé au modèle d'objet du projet VBA'"
            ) from exc

        # Métadonnées du complément
        wb.Title = "Modula Métré BTP v1.0"
        wb.Subject = "Avant-métré BTP chaîné (HO/DO/AXE, bétons, parpaings, aciers, DQE FCFA)"
        wb.Author = "Modula Plugins — Génie Civil / BTP"
        wb.Comments = (
            "Complément Excel Modula Métré BTP v1.0 : "
            "5 fonctions UDF + générateur automatique de 6 onglets chaînés."
        )

        # Marquer explicitement le classeur comme complément (.xlam)
        wb.IsAddin = True

        # Supprimer l'ancien .xlam s'il existe déjà
        if output_path.exists():
            output_path.unlink()

        print(f"[4/4] Enregistrement du complément : {output_path}")
        wb.SaveAs(Filename=str(output_path), FileFormat=XL_OPEN_XML_ADDIN)
        wb.Close(SaveChanges=False)
        wb = None

        size_kb = output_path.stat().st_size / 1024
        print(f"\nSuccès ! Fichier créé : {output_path} ({size_kb:.1f} Ko)")

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.DisplayAlerts = True
                excel.ScreenUpdating = True
                excel.Quit()
            except Exception:
                pass
        if tmp_bas.exists():
            try:
                os.unlink(tmp_bas)
            except OSError:
                pass


def parse_args() -> argparse.Namespace:
    default_bas, default_out = detect_paths()
    parser = argparse.ArgumentParser(
        description="Génère le complément Excel Modula-Metre-BTP.xlam à partir de ModulaMetreBTP.bas"
    )
    parser.add_argument(
        "--bas",
        type=Path,
        default=default_bas,
        help=f"Chemin vers ModulaMetreBTP.bas (défaut : {default_bas})",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=default_out,
        help=f"Chemin du fichier .xlam généré (défaut : {default_out})",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        build_xlam(args.bas.resolve(), args.output.resolve())
        return 0
    except Exception as exc:
        print(f"\n[ERREUR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
