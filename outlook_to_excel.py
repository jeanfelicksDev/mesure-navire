"""
Script: outlook_to_excel.py
Objectif: Récupérer les dates d'envoi de mails depuis Outlook et renseigner
          le fichier Excel MESURE MOIS avec les colonnes TOP/ZIP/RECAP (IMPORT/EXPORT).

Format d'objet attendu:
  TOP IMPORT EA CETUS 012E ETA: 12-02-2026
  ZIP IMPORT NORDMAAS 220N ETA: 06-02-2026
  RECAP EXPORT ONE PRESENCE 029E ETA: 13-02-2026
"""

import win32com.client
import openpyxl
from openpyxl.styles import PatternFill, Font
from datetime import datetime, date
import re
import os
import ctypes
import subprocess

# ─── CONFIGURATION ────────────────────────────────────────────────────────────
# Le chemin Excel est demandé à l'utilisateur au lancement (voir ask_excel_file())
SHEET_NAME = 'MESURE'
HEADER_ROW  = 2   # Ligne des en-têtes dans Excel
DATA_START  = 3   # Première ligne de données

# Correspondance (TYPE, DIRECTION) → numéro de colonne Excel (1-based)
COLUMN_MAP = {
    ('TOP',   'IMPORT'): 5,   # Colonne E
    ('ZIP',   'IMPORT'): 6,   # Colonne F
    ('RECAP', 'IMPORT'): 7,   # Colonne G
    ('TOP',   'EXPORT'): 8,   # Colonne H
    ('ZIP',   'EXPORT'): 9,   # Colonne I
    ('RECAP', 'EXPORT'): 10,  # Colonne J
}

# Regex pour parser l'objet du mail
# Exemple: "TOP IMPORT EA CETUS 012E ETA: 12-02-2026"
SUBJECT_PATTERN = re.compile(
    r'^(TOP|ZIP|RECAP)\s+(IMPORT|EXPORT)\s+(.+?)\s+([A-Z0-9]+[A-Z])\s+ETA[:\s]',
    re.IGNORECASE
)
# ──────────────────────────────────────────────────────────────────────────────


def build_navire_map(ws):
    """Construit un dictionnaire (NAVIRE, VOY) -> numéro de ligne Excel."""
    navire_map = {}
    for row in range(DATA_START, ws.max_row + 1):
        navire = ws.cell(row=row, column=1).value
        voy    = ws.cell(row=row, column=2).value
        if navire and voy:
            key = (navire.strip().upper(), str(voy).strip().upper())
            navire_map[key] = row
    return navire_map


def get_all_folders(folder, depth=0, max_depth=4):
    """Parcours récursif des dossiers Outlook."""
    folders = [folder]
    if depth < max_depth:
        try:
            for sub in folder.Folders:
                folders.extend(get_all_folders(sub, depth + 1, max_depth))
        except Exception:
            pass
    return folders


def fetch_matching_emails():
    """Se connecte à Outlook et retourne les mails dont l'objet correspond au pattern."""
    print("Connexion à Outlook...")
    try:
        outlook   = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
    except Exception as e:
        print(f"  ✗ Impossible de se connecter à Outlook: {e}")
        return []

    folders_to_search = []

    # Parcourt tous les comptes / stores
    try:
        for i in range(1, namespace.Stores.Count + 1):
            store = namespace.Stores.Item(i)
            root  = store.GetRootFolder()
            folders_to_search.extend(get_all_folders(root))
    except Exception:
        pass

    # Fallback : dossiers par défaut
    if not folders_to_search:
        try:
            folders_to_search.append(namespace.GetDefaultFolder(6))  # Boîte de réception
            folders_to_search.append(namespace.GetDefaultFolder(5))  # Éléments envoyés
        except Exception:
            pass

    print(f"  → {len(folders_to_search)} dossier(s) à analyser...")

    found = []
    for folder in folders_to_search:
        try:
            items = folder.Items
            for item in items:
                try:
                    subject = getattr(item, 'Subject', None)
                    if not subject:
                        continue
                    m = SUBJECT_PATTERN.match(subject.strip())
                    if m:
                        type_      = m.group(1).strip().upper()
                        direction  = m.group(2).strip().upper()
                        navire     = m.group(3).strip().upper()
                        voy        = m.group(4).strip().upper()
                        sent_on    = getattr(item, 'SentOn', None)
                        received   = getattr(item, 'ReceivedTime', None)
                        date_used  = sent_on or received
                        found.append({
                            'type':      type_,
                            'direction': direction,
                            'navire':    navire,
                            'voy':       voy,
                            'date':      date_used,
                            'subject':   subject,
                        })
                except Exception:
                    continue
        except Exception:
            continue

    return found


def format_date(dt):
    """Convertit un objet datetime/pywintypes en date Python."""
    if dt is None:
        return None
    try:
        # pywintypes.datetime → datetime standard
        return date(dt.year, dt.month, dt.day)
    except Exception:
        if isinstance(dt, (datetime,)):
            return dt.date()
        return None


# ─── Boîtes de dialogue Windows natives (sans tkinter) ───────────────────────
MB_OK              = 0x00
MB_ICONINFO        = 0x40
MB_ICONWARNING     = 0x30
_mb = ctypes.windll.user32.MessageBoxW

def show_info(title, message):
    _mb(0, message, title, MB_OK | MB_ICONINFO)

def show_warning(title, message):
    _mb(0, message, title, MB_OK | MB_ICONWARNING)
# ─────────────────────────────────────────────────────────────────────────────


def ask_excel_file():
    """Ouvre une boîte de dialogue Windows native (PowerShell) pour sélectionner le fichier Excel."""
    show_info(
        "Sélection du fichier Excel",
        "Veuillez sélectionner le fichier Excel MESURE du mois concerné."
    )

    # Utilise PowerShell (présent sur tous les Windows modernes) → pas besoin de tkinter
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.OpenFileDialog; "
        "$d.Title = 'Ouvrir le fichier MESURE du mois'; "
        r"$d.InitialDirectory = 'C:\Users\HP\AntiGravity\mesure_navire'; "
        "$d.Filter = 'Fichiers Excel (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Tous (*.*)|*.*'; "
        "if ($d.ShowDialog() -eq 'OK') { Write-Output $d.FileName }"
    )

    result = subprocess.run(
        ['powershell', '-WindowStyle', 'Hidden', '-Command', ps_script],
        capture_output=True, text=True
    )
    return result.stdout.strip()


def main():
    print("=" * 60)
    print("  MISE À JOUR EXCEL DEPUIS OUTLOOK")
    print("=" * 60)

    # ── Sélection du fichier Excel via boîte de dialogue ──
    EXCEL_PATH = ask_excel_file()

    if not EXCEL_PATH:
        print("\n✗ Aucun fichier sélectionné. Opération annulée.")
        return

    if not os.path.exists(EXCEL_PATH):
        print(f"\n✗ Fichier Excel introuvable : {EXCEL_PATH}")
        return

    print(f"\nChargement : {os.path.basename(EXCEL_PATH)}")
    wb = openpyxl.load_workbook(EXCEL_PATH)

    if SHEET_NAME not in wb.sheetnames:
        print(f"✗ Feuille '{SHEET_NAME}' introuvable. Feuilles disponibles : {wb.sheetnames}")
        wb.close()
        return

    ws = wb[SHEET_NAME]
    navire_map = build_navire_map(ws)
    print(f"  {len(navire_map)} navire(s) trouvé(s) dans Excel:")
    for (nav, voy) in navire_map:
        print(f"    - {nav} | VOY: {voy}")

    # ── Recherche dans Outlook ──
    print("\nRecherche dans Outlook...")
    emails = fetch_matching_emails()
    print(f"  {len(emails)} mail(s) correspondant(s) trouvé(s)\n")

    if not emails:
        print("Aucun mail avec le format attendu n'a été trouvé.")
        print("Format attendu : TOP IMPORT <NAVIRE> <VOY> ETA: ...")
        wb.close()
        return

    # ── Mise à jour des cellules ──
    updated = 0
    skipped = []

    for email in emails:
        key = (email['navire'], email['voy'])
        col = COLUMN_MAP.get((email['type'], email['direction']))
        row = navire_map.get(key)

        if row is None:
            skipped.append(f"  Navire introuvable dans Excel : {email['navire']} {email['voy']}")
            continue
        if col is None:
            skipped.append(f"  Type/Direction inconnu : {email['type']} {email['direction']}")
            continue

        date_val = format_date(email['date'])
        if date_val is None:
            skipped.append(f"  Date invalide pour : {email['subject'][:50]}")
            continue

        cell = ws.cell(row=row, column=col)
        cell.value = datetime(date_val.year, date_val.month, date_val.day)
        cell.number_format = 'DD/MM/YYYY'

        print(f"  ✓ [{email['type']} {email['direction']}] {email['navire']} {email['voy']}"
              f"  →  Col {col} Ligne {row}  =  {date_val.strftime('%d/%m/%Y')}")
        updated += 1

    # ── Rapport des skips ──
    if skipped:
        print("\nÉléments non traités :")
        for s in skipped:
            print(s)

    # ── Sauvegarde ──
    if updated > 0:
        wb.save(EXCEL_PATH)
        print(f"\n✓ {updated} cellule(s) mise(s) à jour.")
        print(f"✓ Fichier sauvegardé : {EXCEL_PATH}")
        show_info(
            "Mise à jour terminée ✓",
            f"{updated} cellule(s) mise(s) à jour avec succès !\n\nFichier sauvegardé :\n{os.path.basename(EXCEL_PATH)}"
        )
    else:
        print("\nAucune cellule mise à jour.")
        show_warning(
            "Aucune mise à jour",
            "Aucun mail correspondant trouvé dans Outlook.\n\n"
            "Vérifiez que :\n"
            "- Outlook est ouvert\n"
            "- Les objets des mails suivent le format :\n"
            "  TOP IMPORT <NAVIRE> <VOY> ETA: ..."
        )

    wb.close()
    print("\nTerminé.")


if __name__ == '__main__':
    main()
