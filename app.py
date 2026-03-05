import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import pandas as pd
from datetime import datetime, date
import re
import io

# win32com est disponible uniquement sous Windows avec Outlook installé
try:
    import win32com.client
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

# ─── Configuration ────────────────────────────────────────────────────────────
SHEET_NAME = 'MESURE'
DATA_START  = 3

COLUMN_MAP = {
    ('TOP',       'IMPORT'): 5,
    ('ZIP',       'IMPORT'): 6,
    ('MANIFESTE', 'IMPORT'): 7,
    ('TOP',       'EXPORT'): 8,
    ('ZIP',       'EXPORT'): 9,
    ('MANIFESTE', 'EXPORT'): 10,
}

COL_LABELS = {
    5:  'TOP Import',
    6:  'ZIP Import',
    7:  'MANIFESTE Import',
    8:  'TOP Export',
    9:  'ZIP Export',
    10: 'MANIFESTE Export',
}

SUBJECT_PATTERN = re.compile(
    r'^(TOP|ZIP|MANIFESTE)\s+(IMPORT|EXPORT)\s+(.+?)\s+([A-Z0-9]+[A-Z])\s+ETA[:\s]',
    re.IGNORECASE
)
# ──────────────────────────────────────────────────────────────────────────────


# ─── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Mesure Navire — Outlook → Excel",
    page_icon="🚢",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ─── CSS personnalisé ─────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

.main { background: #0f1117; }

/* Header */
.app-header {
    background: linear-gradient(135deg, #1e3a5f 0%, #0d2137 50%, #162d45 100%);
    border-radius: 16px;
    padding: 32px 40px;
    margin-bottom: 32px;
    border: 1px solid rgba(99,179,237,0.2);
    box-shadow: 0 8px 32px rgba(0,0,0,0.4);
    text-align: center;
}
.app-header h1 { color: #63b3ed; font-size: 2.2rem; font-weight: 700; margin: 0; }
.app-header p  { color: #a0aec0; font-size: 1rem; margin: 8px 0 0; }

/* Cards */
.card {
    background: #1a202c;
    border: 1px solid #2d3748;
    border-radius: 12px;
    padding: 24px;
    margin-bottom: 20px;
}
.card-title {
    color: #63b3ed;
    font-size: 1.05rem;
    font-weight: 600;
    margin-bottom: 16px;
    display: flex;
    align-items: center;
    gap: 8px;
}

/* Badges de statut */
.badge-ok   { background:#276749; color:#9ae6b4; padding:2px 10px; border-radius:20px; font-size:0.8rem; font-weight:600; }
.badge-wait { background:#744210; color:#fbd38d; padding:2px 10px; border-radius:20px; font-size:0.8rem; font-weight:600; }
.badge-err  { background:#742a2a; color:#feb2b2; padding:2px 10px; border-radius:20px; font-size:0.8rem; font-weight:600; }

/* Stats */
.stat-box {
    background: #2d3748;
    border-radius: 10px;
    padding: 16px;
    text-align: center;
    border: 1px solid #4a5568;
}
.stat-num  { font-size: 2rem; font-weight: 700; color: #63b3ed; }
.stat-label{ font-size: 0.8rem; color: #a0aec0; margin-top: 4px; }

/* Format objet */
.format-box {
    background: #1a3a4a;
    border: 1px solid #2b6cb0;
    border-radius: 8px;
    padding: 16px;
    font-family: 'Courier New', monospace;
    font-size: 0.85rem;
    color: #90cdf4;
    margin: 8px 0;
}

/* Bouton principal */
.stButton > button {
    background: linear-gradient(135deg, #2b6cb0, #2c5282) !important;
    color: white !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    padding: 10px 24px !important;
    transition: all 0.2s ease !important;
}
.stButton > button:hover {
    background: linear-gradient(135deg, #3182ce, #2b6cb0) !important;
    transform: translateY(-1px) !important;
    box-shadow: 0 4px 16px rgba(49,130,206,0.4) !important;
}
</style>
""", unsafe_allow_html=True)


# ─── Fonctions métier ─────────────────────────────────────────────────────────
def build_navire_map(ws):
    navire_map = {}
    for row in range(DATA_START, ws.max_row + 1):
        navire = ws.cell(row=row, column=1).value
        voy    = ws.cell(row=row, column=2).value
        if navire and voy:
            key = (str(navire).strip().upper(), str(voy).strip().upper())
            navire_map[key] = row
    return navire_map


def get_all_folders(folder, depth=0, max_depth=4):
    folders = [folder]
    if depth < max_depth:
        try:
            for sub in folder.Folders:
                folders.extend(get_all_folders(sub, depth+1, max_depth))
        except Exception:
            pass
    return folders


def format_date(dt):
    if dt is None:
        return None
    try:
        return date(dt.year, dt.month, dt.day)
    except Exception:
        if isinstance(dt, datetime):
            return dt.date()
        return None


@st.cache_data(ttl=300, show_spinner=False)
def fetch_outlook_emails():
    """Se connecte à Outlook et retourne les mails correspondants au pattern."""
    if not OUTLOOK_AVAILABLE:
        return [], "win32com non disponible (Windows uniquement)"
    try:
        outlook   = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
    except Exception as e:
        return [], str(e)

    folders_to_search = []
    try:
        for i in range(1, namespace.Stores.Count + 1):
            store = namespace.Stores.Item(i)
            root  = store.GetRootFolder()
            folders_to_search.extend(get_all_folders(root))
    except Exception:
        pass

    if not folders_to_search:
        try:
            folders_to_search.append(namespace.GetDefaultFolder(6))
            folders_to_search.append(namespace.GetDefaultFolder(5))
        except Exception:
            pass

    found = []
    for folder in folders_to_search:
        try:
            for item in folder.Items:
                try:
                    subject = getattr(item, 'Subject', None)
                    if not subject:
                        continue
                    m = SUBJECT_PATTERN.match(subject.strip())
                    if m:
                        sent_on = getattr(item, 'SentOn', None) or getattr(item, 'ReceivedTime', None)
                        d = format_date(sent_on)
                        found.append({
                            'type':      m.group(1).strip().upper(),
                            'direction': m.group(2).strip().upper(),
                            'navire':    m.group(3).strip().upper(),
                            'voy':       m.group(4).strip().upper(),
                            'date':      d,
                            'subject':   subject,
                        })
                except Exception:
                    continue
        except Exception:
            continue

    return found, None


# ─── Interface ────────────────────────────────────────────────────────────────
st.markdown("""
<div class="app-header">
    <h1>🚢 Mesure Navire</h1>
    <p>Synchronisation automatique Outlook → Excel | TOP · ZIP · MANIFESTE</p>
</div>
""", unsafe_allow_html=True)

# ── Colonnes principales : Upload | Outlook ───────────────────────────────────
col_left, col_right = st.columns([1, 1], gap="large")

with col_left:
    st.markdown('<div class="card-title">📂 Fichier Excel du mois</div>', unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Déposez votre fichier MESURE MOIS ici",
        type=["xlsx", "xlsm", "xls"],
        label_visibility="collapsed"
    )

    if uploaded:
        st.success(f"✅ **{uploaded.name}** chargé")
        wb = openpyxl.load_workbook(io.BytesIO(uploaded.read()))
        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
            navire_map = build_navire_map(ws)

            # Tableau d'aperçu
            preview_data = []
            for (nav, voy), row in navire_map.items():
                row_data = {'Navire': nav, 'VOY': voy}
                for col_idx, label in COL_LABELS.items():
                    val = ws.cell(row=row, column=col_idx).value
                    if isinstance(val, datetime):
                        row_data[label] = val.strftime('%d/%m/%Y')
                    elif val:
                        row_data[label] = str(val)
                    else:
                        row_data[label] = '—'
                preview_data.append(row_data)

            df_preview = pd.DataFrame(preview_data)
            st.markdown(f"**{len(navire_map)} navire(s) détecté(s)** dans la feuille `{SHEET_NAME}` :")
            st.dataframe(df_preview, use_container_width=True, hide_index=True)
        else:
            st.error(f"❌ Feuille `{SHEET_NAME}` introuvable. Feuilles : {wb.sheetnames}")
            uploaded = None

with col_right:
    st.markdown('<div class="card-title">📧 Format des objets de mails reconnus</div>', unsafe_allow_html=True)
    st.markdown("""
<div class="format-box">
TOP IMPORT EA CETUS 012E ETA: 12-02-2026<br>
ZIP IMPORT NORDMAAS 220N ETA: 06-02-2026<br>
MANIFESTE EXPORT ONE PRESENCE 029E ETA: 13-02-2026
</div>
""", unsafe_allow_html=True)

    st.markdown("**Correspondance colonnes Excel :**")
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown("🔵 **IMPORT**")
        st.write("- Col E → TOP")
        st.write("- Col F → ZIP")
        st.write("- Col G → MANIFESTE")
    with col_b:
        st.markdown("🟠 **EXPORT**")
        st.write("- Col H → TOP")
        st.write("- Col I → ZIP")
        st.write("- Col J → MANIFESTE")

    st.divider()

    # Bouton Outlook (uniquement si win32com est disponible = Windows local)
    if not OUTLOOK_AVAILABLE:
        st.warning(
            "⚠️ **Mode Cloud détecté** — La connexion Outlook n'est pas disponible sur Streamlit Cloud.\n\n"
            "Lancez l'application **en local** sur votre PC Windows pour utiliser la synchronisation Outlook.",
            icon="🖥️"
        )
        st.info(
            "💡 **En local** : `py -3 -m streamlit run app.py`\n\n"
            "Ou utilisez le script PowerShell : **`LANCER_SCRIPT.bat`**"
        )
    else:
        if st.button("🔍 Récupérer les mails depuis Outlook", use_container_width=True):
            with st.spinner("Connexion à Outlook et analyse des dossiers..."):
                emails, err = fetch_outlook_emails()

            if err:
                st.error(f"❌ Erreur Outlook : {err}")
                st.info("💡 Assurez-vous qu'**Outlook Desktop** est ouvert sur ce poste.")
            elif not emails:
                st.warning("⚠️ Aucun mail correspondant trouvé dans Outlook.")
                st.caption("Vérifiez que les objets de mails suivent le format attendu.")
            else:
                st.session_state['emails'] = emails
                st.success(f"✅ **{len(emails)} mail(s)** correspondant(s) trouvé(s) !")


# ── Résultats Outlook ─────────────────────────────────────────────────────────
if 'emails' in st.session_state and st.session_state['emails']:
    emails = st.session_state['emails']

    st.divider()
    st.markdown("### 📋 Mails trouvés dans Outlook")

    df_emails = pd.DataFrame([{
        'Type':      e['type'],
        'Direction': e['direction'],
        'Navire':    e['navire'],
        'VOY':       e['voy'],
        'Date envoi': e['date'].strftime('%d/%m/%Y') if e['date'] else '—',
        'Objet':     e['subject'][:70] + ('…' if len(e['subject']) > 70 else ''),
    } for e in emails])

    st.dataframe(df_emails, use_container_width=True, hide_index=True)

    # Stats
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="stat-box"><div class="stat-num">{len(emails)}</div><div class="stat-label">Mails trouvés</div></div>', unsafe_allow_html=True)
    with c2:
        tops = sum(1 for e in emails if e['type'] == 'TOP')
        st.markdown(f'<div class="stat-box"><div class="stat-num">{tops}</div><div class="stat-label">TOP</div></div>', unsafe_allow_html=True)
    with c3:
        zips = sum(1 for e in emails if e['type'] == 'ZIP')
        st.markdown(f'<div class="stat-box"><div class="stat-num">{zips}</div><div class="stat-label">ZIP</div></div>', unsafe_allow_html=True)
    with c4:
        manifestes = sum(1 for e in emails if e['type'] == 'MANIFESTE')
        st.markdown(f'<div class="stat-box"><div class="stat-num">{manifestes}</div><div class="stat-label">MANIFESTE</div></div>', unsafe_allow_html=True)

# ── Application sur le fichier Excel ─────────────────────────────────────────
if uploaded and 'emails' in st.session_state and st.session_state['emails']:
    st.divider()

    col_btn, col_info = st.columns([1, 2])
    with col_btn:
        apply = st.button("✅ Appliquer les dates dans Excel", use_container_width=True, type="primary")

    if apply:
        # Rechargement propre du fichier
        uploaded.seek(0)
        wb2   = openpyxl.load_workbook(io.BytesIO(uploaded.read()))
        ws2   = wb2[SHEET_NAME]
        nmap2 = build_navire_map(ws2)

        updated_log = []
        skipped_log = []

        for email in st.session_state['emails']:
            key = (email['navire'], email['voy'])
            col = COLUMN_MAP.get((email['type'], email['direction']))
            row = nmap2.get(key)

            if row is None:
                skipped_log.append(f"Navire introuvable : {email['navire']} {email['voy']}")
                continue
            if col is None:
                skipped_log.append(f"Type inconnu : {email['type']} {email['direction']}")
                continue
            if email['date'] is None:
                skipped_log.append(f"Date invalide pour : {email['subject'][:40]}")
                continue

            d = email['date']
            cell = ws2.cell(row=row, column=col)
            cell.value         = datetime(d.year, d.month, d.day)
            cell.number_format = 'DD/MM/YYYY'
            cell.fill          = PatternFill("solid", fgColor="C6EFCE")  # vert clair

            updated_log.append({
                'Navire':    email['navire'],
                'VOY':       email['voy'],
                'Colonne':   COL_LABELS.get(col, str(col)),
                'Date':      d.strftime('%d/%m/%Y'),
            })

        if updated_log:
            st.success(f"🎉 **{len(updated_log)} cellule(s) mise(s) à jour** dans le fichier Excel !")
            st.dataframe(pd.DataFrame(updated_log), use_container_width=True, hide_index=True)

            # Export du fichier modifié
            output = io.BytesIO()
            wb2.save(output)
            output.seek(0)

            nom_base = uploaded.name.replace('.xlsx', '').replace('.xls', '')
            st.download_button(
                label="⬇️ Télécharger le fichier Excel mis à jour",
                data=output,
                file_name=f"{nom_base}_MAJ.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.warning("⚠️ Aucune cellule mise à jour. Vérifiez la correspondance navires/voyages.")

        if skipped_log:
            with st.expander(f"⚠️ {len(skipped_log)} élément(s) non traité(s)"):
                for s in skipped_log:
                    st.write(f"• {s}")
