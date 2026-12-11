"""
Leoni Wiring Systems Berchid - Plateforme de pilotage de ligne
Production management : affectation, capacité, équilibrage, routines, tableau de bord.

Toutes les données affichées proviennent d'un fichier Excel (modèle téléchargeable dans l'onglet Données).
Ordre de lecture des données :
  1. fichier importé dans la session (onglet Données) ;
  2. fichier « donnees_usine.xlsx » placé à côté de app.py (mode site / serveur interne) ;
  3. données d'exemple du modèle.
Logo : placer « logo.png » à côté de app.py.

Lancer :  python -m streamlit run app.py
"""
import base64
from html import escape
import datetime as dt
import hashlib
import io
import math
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="LEONI · Production Intelligence", page_icon=":material/precision_manufacturing:",
                   layout="wide", initial_sidebar_state="collapsed")

HERE = Path(__file__).parent
DATA_FILE = HERE / "donnees_usine.xlsx"
LOGO_FILE = next((HERE / n for n in ("logo.png", "logo.webp", "logo_leoni.png", "leoni.png", "logo.svg") if (HERE / n).exists()), None)

# ------------------------------------------------------------------ palette (bleus Leoni)
NAVY, BLUE, CYAN, SKY = "#101F50", "#294FC5", "#00AFC1", "#EEF3FF"
INK, MUTED, LINE, BG = "#16202E", "#66758A", "#E4EAF2", "#F5F7FA"
OK, WARN, CRIT, BAD = "#07866D", "#D49A32", "#BD7019", "#D83F59"
STATUS_COL = {"Surchargé": BAD, "Bien chargé": OK, "Sous-chargé": "#D49A32"}

# ------------------------------------------------------------------ style
st.html(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html {{ font-size:18px; }}
html, body, [class*="css"], .stMarkdown, button, input, textarea, select {{ font-family:'Inter','Segoe UI',sans-serif; }}
[data-testid="stAppViewContainer"], [data-testid="stMain"] {{ background:{BG}; }}
header[data-testid="stHeader"] {{ background:{NAVY}; border-bottom:1px solid #12305A; }}
header[data-testid="stHeader"] a, header[data-testid="stHeader"] button {{ border-radius:8px !important; }}
header[data-testid="stHeader"] a *, header[data-testid="stHeader"] button *, header[data-testid="stHeader"] span {{ color:#C9D6E8 !important; }}
header[data-testid="stHeader"] a:hover {{ background:rgba(255,255,255,.08) !important; }}
header[data-testid="stHeader"] a[aria-current="page"] {{ background:{BLUE} !important; }}
header[data-testid="stHeader"] a[aria-current="page"] * {{ color:#fff !important; }}
header[data-testid="stHeader"] svg {{ fill:#C9D6E8; }}
.block-container {{ max-width:1180px !important; padding-top:4.6rem !important; padding-bottom:2.5rem; }}
@keyframes up {{ from {{ opacity:0; transform:translateY(10px); }} to {{ opacity:1; transform:none; }} }}
.anim {{ animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
/* titres */
.ph {{ display:flex; justify-content:space-between; align-items:flex-end; gap:16px; flex-wrap:wrap; margin-bottom:1.1rem; }}
.ph .k {{ color:{BLUE}; font-size:.72rem; font-weight:700; letter-spacing:.16em; text-transform:uppercase; }}
.ph h1 {{ color:{NAVY}; font-size:1.75rem; font-weight:800; letter-spacing:-.02em; margin:.15rem 0 .2rem; padding:0; }}
.ph p {{ color:{MUTED}; margin:0; font-size:.93rem; max-width:720px; }}
.st-title {{ color:{NAVY}; font-weight:700; font-size:1rem; margin:.2rem 0 .6rem; display:flex; align-items:center; gap:8px; }}
.st-title:before {{ content:""; width:4px; height:16px; border-radius:2px; background:{BLUE}; display:inline-block; }}
/* puces */
.chip {{ display:inline-flex; align-items:center; gap:6px; padding:4px 11px; border-radius:999px; font-size:.75rem; font-weight:600;
        border:1px solid {LINE}; background:#fff; color:{INK}; white-space:nowrap; }}
.chip .dot {{ width:7px; height:7px; border-radius:50%; display:inline-block; }}
/* cartes */
.card {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:16px 18px; height:100%;
        box-shadow:0 1px 2px rgba(11,35,65,.04), 0 8px 24px rgba(11,35,65,.05); animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
.kpi {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:14px 16px 12px; height:100%; position:relative; overflow:hidden;
       box-shadow:0 1px 2px rgba(11,35,65,.04), 0 8px 24px rgba(11,35,65,.05); animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
.kpi:before {{ content:""; position:absolute; left:0; top:0; bottom:0; width:4px; background:var(--c); }}
.kpi .l {{ color:{MUTED}; font-size:.7rem; font-weight:700; letter-spacing:.08em; text-transform:uppercase; }}
.kpi .v {{ color:{NAVY}; font-size:1.75rem; font-weight:800; letter-spacing:-.02em; line-height:1.15; margin-top:4px; }}
.kpi .v small {{ font-size:.95rem; color:{MUTED}; font-weight:600; margin-left:3px; }}
.kpi .s {{ color:{MUTED}; font-size:.76rem; margin-top:3px; }}
.kpi .b {{ position:absolute; right:14px; top:12px; min-width:34px; height:34px; padding:0 8px; border-radius:10px; display:flex;
          align-items:center; justify-content:center; font-weight:800; font-size:.95rem; color:var(--c); background:var(--bg); }}
.kpi .b svg {{ width:18px; height:18px; stroke:var(--c); }}
/* hero */
.hero {{ background:linear-gradient(120deg,{NAVY} 0%,#0E3566 55%,{BLUE} 100%); border-radius:20px; padding:28px 32px; color:#fff;
        position:relative; overflow:hidden; animation: up .5s cubic-bezier(.2,.8,.2,1) both; }}
.hero svg.w {{ position:absolute; right:-20px; bottom:-10px; width:62%; opacity:.35; }}
.hero .t {{ font-size:2rem; font-weight:800; letter-spacing:-.02em; margin:.6rem 0 .3rem; line-height:1.15; }}
.hero .d {{ color:#C9D6E8; max-width:560px; font-size:.95rem; }}
.hero .meta {{ display:flex; gap:28px; flex-wrap:wrap; margin-top:1.2rem; position:relative; }}
.hero .meta div {{ font-size:.72rem; color:#9FB4D1; letter-spacing:.08em; text-transform:uppercase; font-weight:600; }}
.hero .meta b {{ display:block; color:#fff; font-size:.95rem; letter-spacing:0; text-transform:none; margin-top:2px; }}
.wordmark {{ font-weight:800; letter-spacing:.32em; font-size:1.05rem; color:#fff; }}
.wordmark span {{ color:{CYAN}; }}
/* étapes */
.stepper {{ display:flex; gap:0; margin:.2rem 0 1.2rem; }}
.step {{ flex:1; position:relative; padding:0 10px 0 0; }}
.step .bar {{ height:4px; border-radius:2px; background:{LINE}; margin-bottom:10px; }}
.step.done .bar {{ background:{OK}; }} .step.cur .bar {{ background:{BLUE}; }}
.step .n {{ font-size:.7rem; font-weight:700; letter-spacing:.1em; color:{MUTED}; text-transform:uppercase; }}
.step.done .n {{ color:{OK}; }} .step.cur .n {{ color:{BLUE}; }}
.step .t {{ font-weight:700; color:{NAVY}; font-size:.95rem; margin-top:2px; }}
.step .d {{ color:{MUTED}; font-size:.8rem; }}
/* lignes de plan */
.row {{ display:flex; align-items:center; justify-content:space-between; gap:12px; padding:10px 14px; border:1px solid {LINE};
       border-radius:12px; background:#fff; margin-bottom:8px; animation: up .4s cubic-bezier(.2,.8,.2,1) both; }}
.row .p {{ font-weight:800; color:{NAVY}; min-width:44px; }}
.row .dsg {{ color:{MUTED}; font-size:.82rem; }}
.row .who {{ font-weight:700; color:{INK}; }}
.tag {{ display:inline-block; padding:2px 9px; border-radius:999px; font-size:.7rem; font-weight:700; margin-left:6px; }}
.lvl {{ letter-spacing:2px; color:{BLUE}; font-size:.8rem; }}
.alert {{ display:flex; gap:10px; align-items:flex-start; padding:10px 12px; border-radius:12px; margin-bottom:8px; font-size:.86rem;
         border:1px solid; animation: up .4s cubic-bezier(.2,.8,.2,1) both; }}
.alert svg {{ width:18px; height:18px; flex:none; margin-top:1px; }}
.legend {{ display:grid; grid-template-columns:auto 1fr; gap:6px 10px; font-size:.82rem; align-items:center; }}
.legend .sw {{ width:12px; height:12px; border-radius:3px; }}
.formula {{ background:{SKY}; border-radius:10px; padding:10px 12px; font-size:.84rem; color:{NAVY}; }}
/* widgets */
div[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius:14px; background:#fff; border-color:{LINE} !important; }}
div[data-testid="stMetric"] {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:10px 14px; }}
.stTabs [role="tablist"] {{ gap:4px; background:#fff; padding:4px; border-radius:12px; border:1px solid {LINE} !important; width:fit-content; max-width:100%; }}
.stTabs [data-testid="stTab"] {{ border-radius:9px; padding:6px 16px; height:auto; }}
.stTabs [data-testid="stTab"] p {{ font-weight:600; color:{MUTED}; }}
.stTabs [data-testid="stTab"][aria-selected="true"] {{ background:{NAVY} !important; }}
.stTabs [data-testid="stTab"][aria-selected="true"] p {{ color:#fff !important; }}
.stTabs .react-aria-SelectionIndicator {{ display:none !important; }}
.stTabs [role="tabpanel"] {{ animation: up .35s cubic-bezier(.2,.8,.2,1) both; padding-top:.6rem; }}
div[data-testid="stExpander"] details {{ border-radius:12px; border-color:{LINE}; background:#fff; }}
button[kind="primary"] {{ background:{BLUE} !important; border-color:{BLUE} !important; }}
button[kind="primary"]:hover {{ background:{NAVY} !important; border-color:{NAVY} !important; }}
a[data-testid="stPageLink-NavLink"] {{ background:#fff; border:1px solid {LINE}; border-radius:10px; transition:all .2s; }}
a[data-testid="stPageLink-NavLink"]:hover {{ background:{NAVY}; border-color:{NAVY}; }}
a[data-testid="stPageLink-NavLink"]:hover * {{ color:#fff !important; }}
* {{ scrollbar-width:thin; scrollbar-color:#B7C6DA transparent; }}
html, [data-testid="stMain"] {{ scroll-behavior:smooth; }}
.foot {{ color:#93A1B5; font-size:.74rem; text-align:center; margin-top:2rem; }}
@media (max-width: 700px) {{ .hero {{ padding:22px; }} .hero .t {{ font-size:1.5rem; }} .hero svg.w {{ display:none; }} .stepper {{ flex-direction:column; gap:10px; }} }}
</style>
""")


@alt.theme.register("leoni", enable=True)
def _alt_theme():
    return alt.theme.ThemeConfig({"config": {
        "font": "Inter", "background": "transparent", "view": {"stroke": None},
        "axis": {"labelColor": MUTED, "titleColor": MUTED, "gridColor": "#EEF2F7", "domainColor": LINE, "tickColor": LINE,
                 "labelFontSize": 15, "titleFontSize": 16, "titleFontWeight": 600},
        "legend": {"labelColor": INK, "titleColor": MUTED, "labelFontSize": 15, "symbolType": "square"}}})


# ------------------------------------------------------------------ icônes
ICONS = {
    "clock": '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    "target": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1"/>',
    "gauge": '<path d="M12 14l4-4"/><path d="M3.3 19a10 10 0 1 1 17.4 0"/>',
    "trend": '<path d="m3 17 6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
    "layers": '<path d="M12 2 2 7l10 5 10-5-10-5z"/><path d="m2 17 10 5 10-5"/><path d="m2 12 10 5 10-5"/>',
    "users": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.9M16 3.1a4 4 0 0 1 0 7.8"/>',
    "check": '<path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
    "alert": '<path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/><path d="M12 9v4M12 17h.01"/>',
    "ok": '<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>',
    "x": '<circle cx="12" cy="12" r="9"/><path d="m15 9-6 6M9 9l6 6"/>',
    "body": '<circle cx="12" cy="4.5" r="2"/><path d="M12 7v7M8 10l4-2 4 2M9 21l3-7 3 7"/>',
}


def svg(name, color):
    return (f'<svg viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="2" stroke-linecap="round" '
            f'stroke-linejoin="round">{ICONS[name]}</svg>')


def html(s):
    st.markdown(s, unsafe_allow_html=True)


def page_header(kicker, title, sub="", right=""):
    html(f'<div class="ph"><div><div class="k">{kicker}</div><h1>{title}</h1>{f"<p>{sub}</p>" if sub else ""}</div>'
         f'<div style="display:flex;gap:12px;align-items:center;flex-wrap:wrap">{right}</div></div>')


def section(title):
    html(f'<div class="st-title">{title}</div>')


def kpi(label, value, sub="", color=BLUE, badge="", icon=None, unit=""):
    bg = color + "1A"
    b = f'<div class="b">{svg(icon, color)}</div>' if icon else (f'<div class="b">{badge}</div>' if badge != "" else "")
    return (f'<div class="kpi" style="--c:{color};--bg:{bg}"><div class="l">{label}</div>'
            f'<div class="v">{value}{f"<small>{unit}</small>" if unit else ""}</div><div class="s">{sub}</div>{b}</div>')


def chip(text, color=MUTED):
    return f'<span class="chip"><span class="dot" style="background:{color}"></span>{text}</span>'


def alert_box(level, text):
    c = {"bad": (BAD, "#FDF0F0", "#F5CACA"), "warn": (CRIT, "#FEF5EC", "#F7D9BD"), "info": (BLUE, SKY, "#C9DDF2"),
         "ok": (OK, "#ECF8F2", "#BFE6D3")}[level]
    ic = {"bad": "x", "warn": "alert", "info": "alert", "ok": "ok"}[level]
    return f'<div class="alert" style="color:{INK};background:{c[1]};border-color:{c[2]}">{svg(ic, c[0])}<div>{text}</div></div>'


def logo_html(height=34):
    white_logo = next((HERE / n for n in ("logo_blanc.png", "logo_blanc.webp") if (HERE / n).exists()), HERE / "logo_blanc.png")
    if white_logo.exists():
        b64 = base64.b64encode(white_logo.read_bytes()).decode()
        return f'<img class="edition-logo" alt="LEONI" src="data:image/{white_logo.suffix[1:]};base64,{b64}" style="height:{height}px;width:auto;object-fit:contain">'
    if LOGO_FILE is not None:
        mime = "image/svg+xml" if LOGO_FILE.suffix == ".svg" else "image/" + LOGO_FILE.suffix[1:]
        b64 = base64.b64encode(LOGO_FILE.read_bytes()).decode()
        return f'<img src="data:{mime};base64,{b64}" style="height:{height}px">'
    return '<div class="wordmark">LEONI<span>.</span></div>'


# ================================================================== MODÈLE EXCEL (source unique des données d'exemple)
EX_PROJET = [
    ("Site", "Leoni Wiring Systems Berchid", "Usine"),
    ("Projet", "Projet HAB-24 Habitacle", "Nom du projet client"),
    ("Client", "Client automobile (exemple)", "Client final"),
    ("Famille_cables", "Faisceau habitacle (cockpit)", "Famille de câbles / faisceaux traitée sur la ligne"),
    ("Reference_cable", "HB-5G0-971-111", "Référence du faisceau produit"),
    ("Ligne", "Ligne d'assemblage A3", "Ligne concernée"),
    ("Version_gamme", "Gamme V2.1", "Version de la gamme des méthodes"),
    ("Mise_a_jour", dt.date(2026, 12, 4), "Date de mise à jour du fichier"),
]
EX_PARAMS = [
    ("Demande_jour", 600, "pièces / jour", "Commande client journalière"),
    ("Nb_shifts", 2, "shifts", "Nombre d'équipes par jour"),
    ("Duree_shift_min", 480, "min", "Durée d'un shift"),
    ("Pause_min", 30, "min", "Pauses par shift"),
    ("Rendement", 1.0, "-", "1 = 100 %"),
    ("Taux_absenteisme_pct", 9, "%", "Absentéisme moyen (absences, congés, formation)"),
    ("Couverture_absences_pct", 95, "%", "Part des jours à couvrir sans manque de polyvalents"),
    ("Seuil_surcharge_pct", 100, "% du takt", "Au-dessus : poste surchargé"),
    ("Seuil_sous_charge_pct", 85, "% du takt", "En dessous : poste sous-chargé"),
    ("Rotation_h", 2, "h", "Rotation conseillée sur les postes à forte contrainte"),
    ("Niveau_min_remplacement", 2, "niveau", "Niveau de polyvalence minimum pour remplacer (2 = autonome)"),
]
EX_POSTES = [
    ("P01", "Préparation du kit", 1, "Non", 1, "Faible"),
    ("P02", "Pose fils zone A", 1, "Non", 2, "Bras levés sur planche"),
    ("P03", "Pose fils zone B", 1, "Non", 2, "Bras levés sur planche"),
    ("P04", "Rubanage (taping)", 1, "Oui", 3, "Force et répétitivité"),
    ("P05", "Contrôle électrique", 1, "Oui", 1, "Faible"),
    ("P06", "Contrôle final et emballage", 1, "Non", 2, "Port de charge"),
]
EX_OPS = [("P01", "Préparer le kit", 45), ("P01", "Étiqueter", 30), ("P02", "Poser fils zone A", 50), ("P02", "Clipser", 32),
          ("P03", "Poser fils zone B", 47), ("P03", "Vérifier position", 20), ("P03", "Épissure", 30), ("P04", "Rubaner", 48),
          ("P04", "Poser gaine", 34), ("P05", "Test électrique", 55), ("P05", "Contrôle visuel", 25), ("P06", "Contrôle final", 40),
          ("P06", "Emballer", 30)]
EX_OPERATEURS = [  # matricule, nom, poste habituel, contrainte max autorisée, restriction
    ("M1021", "M1021", "P01", 3, "Aucune"), ("M1034", "M1034", "P02", 3, "Aucune"), ("M1047", "M1047", "P03", 3, "Aucune"),
    ("M1052", "M1052", "P04", 3, "Aucune"), ("M1068", "M1068", "P05", 3, "Aucune"),
    ("M1075", "M1075", "P06", 2, "Port de charge limité"),
]
EX_POLY = {  # niveaux 0 = non formé, 1 = en formation, 2 = autonome, 3 = expert
    "M1021": [3, 2, 0, 0, 1, 2], "M1034": [0, 3, 2, 0, 0, 0], "M1047": [0, 2, 3, 1, 0, 0], "M1052": [0, 0, 1, 3, 2, 0],
    "M1068": [1, 0, 0, 0, 3, 2], "M1075": [2, 0, 0, 0, 1, 3],
}
EX_OPERATEURS += [("M1082", "M1082", "Non affecté", 2, "Aucune"), ("M1091", "M1091", "Non affecté", 3, "Aucune")]
EX_POLY.update({"M1082": [2, 3, 2, 0, 1, 2], "M1091": [1, 2, 3, 2, 2, 0]})
EX_ROUTINES = [("Effectif présent conforme au plan", "Chef de ligne", "Début de shift"),
               ("Postes et outillages prêts", "Chef d'équipe", "Début de shift"),
               ("Premier faisceau validé (OK démarrage)", "Qualité", "Début de shift"),
               ("Documents de poste à jour", "Chef d'équipe", "Début de shift"),
               ("Banc de test électrique vérifié", "Qualité", "Début de shift"),
               ("Zone 5S en ordre", "Chef de ligne", "Début de shift")]
EX_SCENARIOS = [("Normal", 0, 0, 0)]


def _ex_presence():
    """20 jours ouvrés d'historique de pointage (absences réalistes), le dernier jour = aujourd'hui."""
    names = [o[1] for o in EX_OPERATEURS[:6]]
    absences = {0: ["M1034"], 2: ["M1068"], 3: ["M1047", "M1075"], 5: ["M1021"], 8: ["M1052"],
                10: ["M1034", "M1068"], 12: ["M1075"], 13: ["M1047"], 15: ["M1021"], 16: ["M1068"], 18: ["M1034"], 19: ["M1052"]}
    days, d = [], dt.date(2026, 12, 4)
    while len(days) < 20:
        if d.weekday() < 6:
            days.append(d)
        d -= dt.timedelta(days=1)
    days = days[::-1]
    return [(day, n, "Absent" if n in absences.get(i, []) else "Présent") for i, day in enumerate(days) for n in names]


SHEETS = {
    "Projet": ["Champ", "Valeur"],
    "Parametres": ["Parametre", "Valeur"],
    "Postes": ["Poste", "Designation", "Nb_operateurs", "Critique", "Contrainte_ergo"],
    "Operations": ["Poste", "Operation", "Temps_s"],
    "Operateurs": ["Matricule", "Nom", "Poste_habituel", "Contrainte_max", "Restriction"],
    "Polyvalence": ["Nom"],
    "Presence": ["Date", "Nom", "Statut"],
    "Routines": ["Point_de_controle", "Responsable", "Frequence"],
    "Scenarios": ["Scenario", "Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"],
}


@st.cache_data(show_spinner=False)
def template_bytes():
    hdr_f, hdr_fill = Font(bold=True, color="FFFFFF", name="Calibri"), PatternFill("solid", fgColor=NAVY[1:])
    inp = PatternFill("solid", fgColor="FFF6D6")
    thin = Side(style="thin", color="D5DEEA")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    def sheet(ws, headers, rows, widths, inputs=()):
        for j, h in enumerate(headers, 1):
            c = ws.cell(1, j, h); c.font = hdr_f; c.fill = hdr_fill; c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v); c.border = bd; c.font = Font(name="Calibri")
                if j in inputs: c.fill = inp
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1, j).column_letter].width = w
        ws.freeze_panes = "A2"; ws.row_dimensions[1].height = 22

    wb = Workbook()
    ws = wb.active; ws.title = "Lisez-moi"
    ws["A1"] = "Données de la ligne - Plateforme de pilotage Leoni Berchid"; ws["A1"].font = Font(size=15, bold=True, color=NAVY[1:])
    ws["A2"] = "Ce classeur contient les données de production. Modifiez-le, puis importez-le (ou remplacez donnees_usine.xlsx sur le serveur) : la plateforme recalcule tout."
    ws["A2"].font = Font(italic=True, color="66758A")
    info = [("Onglet", "Contenu", "Responsable de la mise à jour"),
            ("Projet", "Site, projet, client, famille de câbles, référence, ligne, version de gamme", "Méthodes / projet"),
            ("Parametres", "Demande, horaires, rendement, absentéisme, seuils de charge, règles de polyvalence", "Planification / production"),
            ("Postes", "Postes, nombre d'opérateurs, poste critique, contrainte ergonomique 1 à 3", "Méthodes / ergonomie HSE"),
            ("Operations", "Gamme : opérations par poste et temps standard en secondes", "Méthodes"),
            ("Operateurs", "Matricule, nom, poste habituel (ou Polyvalent), contrainte max autorisée, restriction médicale", "Production / RH / médecine du travail"),
            ("Polyvalence", "Matrice de compétences : 0 non formé, 1 en formation, 2 autonome, 3 expert", "Production / formation"),
            ("Presence", "Pointage par jour (Présent / Absent) : sert à l'affectation et au calcul des polyvalents", "Pointage / RH"),
            ("Routines", "Points de contrôle de début de shift", "Chef de ligne / qualité"),
            ("Scenarios", "Scénarios proposés dans la plateforme (variation de demande, absentéisme, heures sup)", "Planification"),
            ("Verification", "Contrôle des calculs de capacité avec formules Excel (non importé)", "Calculé")]
    for i, r in enumerate(info, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v); c.border = bd
            if i == 4: c.font = hdr_f; c.fill = hdr_fill
    ws["A17"] = "Règles"; ws["A17"].font = Font(bold=True, color=NAVY[1:])
    for k, t in enumerate(["Ne pas renommer les onglets ni les titres des colonnes : la plateforme les vérifie à l'import.",
                           "Cellules jaunes = valeurs à saisir. Les codes de postes doivent être identiques dans tous les onglets.",
                           "Contrainte ergonomique : 1 faible, 2 moyenne, 3 forte (force, posture, répétitivité).",
                           "Contrainte max autorisée (opérateur) : niveau maximal compatible avec son aptitude (médecine du travail)."], 18):
        ws.cell(k, 1, t)
    for c, w in zip("ABC", [16, 92, 34]): ws.column_dimensions[c].width = w
    ws.sheet_view.showGridLines = False

    ws = wb.create_sheet("Projet"); sheet(ws, ["Champ", "Valeur", "Description"], EX_PROJET, [18, 38, 52], inputs=(2,))
    ws["B9"].number_format = "DD/MM/YYYY"
    ws = wb.create_sheet("Parametres"); sheet(ws, ["Parametre", "Valeur", "Unite", "Description"], EX_PARAMS, [26, 10, 14, 58], inputs=(2,))
    ws = wb.create_sheet("Postes")
    sheet(ws, ["Poste", "Designation", "Nb_operateurs", "Critique", "Contrainte_ergo", "Type_contrainte"], EX_POSTES, [9, 30, 15, 10, 16, 26], inputs=(3, 4, 5))
    dv = DataValidation(type="list", formula1='"Oui,Non"'); ws.add_data_validation(dv); dv.add("D2:D100")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3"); ws.add_data_validation(dv); dv.add("E2:E100")
    ws = wb.create_sheet("Operations"); sheet(ws, ["Poste", "Operation", "Temps_s"], EX_OPS, [9, 30, 11], inputs=(3,))
    ws["C1"].comment = Comment("Temps standard en secondes par pièce (méthodes : chronométrage / MTM).", "Méthodes")
    ws = wb.create_sheet("Operateurs")
    sheet(ws, ["Matricule", "Nom", "Poste_habituel", "Contrainte_max", "Restriction"], EX_OPERATEURS, [11, 16, 15, 15, 26], inputs=(3, 4, 5))
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3"); ws.add_data_validation(dv); dv.add("D2:D300")
    ws = wb.create_sheet("Polyvalence")
    postes = [p[0] for p in EX_POSTES]
    sheet(ws, ["Nom"] + postes, [[n] + lv for n, lv in EX_POLY.items()], [16] + [7] * len(postes), inputs=tuple(range(2, 2 + len(postes))))
    dv = DataValidation(type="whole", operator="between", formula1="0", formula2="3"); ws.add_data_validation(dv); dv.add("B2:Z300")
    ws.conditional_formatting.add("B2:Z300", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                            mid_type="num", mid_value=1.5, mid_color="BFD7EF", end_type="num", end_value=3, end_color="2F74C0"))
    ws = wb.create_sheet("Presence"); pres = _ex_presence()
    sheet(ws, ["Date", "Nom", "Statut"], pres, [13, 16, 11], inputs=(3,))
    for r in range(2, 2 + len(pres)): ws.cell(r, 1).number_format = "DD/MM/YYYY"
    dv = DataValidation(type="list", formula1='"Présent,Absent"'); ws.add_data_validation(dv); dv.add("C2:C5000")
    ws.conditional_formatting.add("C2:C5000", CellIsRule(operator="equal", formula=['"Absent"'], font=Font(bold=True, color="C2393D")))
    ws = wb.create_sheet("Routines"); sheet(ws, ["Point_de_controle", "Responsable", "Frequence"], EX_ROUTINES, [42, 16, 16], inputs=(1, 2, 3))
    ws = wb.create_sheet("Scenarios")
    sheet(ws, ["Scenario", "Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"], EX_SCENARIOS, [28, 20, 16, 16], inputs=(2, 3, 4))
    # vérification par formules
    ws = wb.create_sheet("Verification")
    ws["A1"] = "Vérification des calculs (scénario Normal)"; ws["A1"].font = Font(size=13, bold=True, color=NAVY[1:])
    rows = [("Temps d'ouverture (min)", "=Parametres!B3*(Parametres!B4-Parametres!B5)"),
            ("Takt (s)", "=B3*60/Parametres!B2"),
            ("Charge du goulot (s)", "=MAX(SUMIF(Operations!A:A,\"P01\",Operations!C:C),SUMIF(Operations!A:A,\"P02\",Operations!C:C),"
                                     "SUMIF(Operations!A:A,\"P03\",Operations!C:C),SUMIF(Operations!A:A,\"P04\",Operations!C:C),"
                                     "SUMIF(Operations!A:A,\"P05\",Operations!C:C),SUMIF(Operations!A:A,\"P06\",Operations!C:C))"),
            ("Capacité (pièces / jour)", "=INT(B3*60*Parametres!B6/B5)"),
            ("Couverture de la demande", "=B6/Parametres!B2"),
            ("Polyvalents nécessaires (règle absentéisme)", "=ROUNDUP(SUM(Postes!C:C)*Parametres!B7/100,0)")]
    for i, (a, f) in enumerate(rows, 3):
        ws.cell(i, 1, a).border = bd; c = ws.cell(i, 2, f); c.border = bd; c.font = Font(bold=True)
    ws["B4"].number_format = "0.0"; ws["B7"].number_format = "0.0%"
    ws.column_dimensions["A"].width = 44; ws.column_dimensions["B"].width = 16
    wb.properties.creator = "Leoni Berchid - Production management"
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()


# ================================================================== LECTURE ET CONTRÔLE DU FICHIER
def _num(x, default=0.0):
    try:
        v = float(x)
        return default if math.isnan(v) else v
    except (TypeError, ValueError):
        return default


@st.cache_data(show_spinner=False)
def parse(content: bytes):
    """Lit le classeur et renvoie (modèle, rapport de contrôle). Le modèle vaut None si une erreur bloque."""
    report = []
    try:
        xl = pd.read_excel(io.BytesIO(content), sheet_name=None)
    except Exception as e:
        return None, [(False, f"Fichier illisible : {e}")]
    m = {}
    for sh, cols in SHEETS.items():
        if sh not in xl:
            if sh == "Scenarios":
                m[sh] = pd.DataFrame(EX_SCENARIOS, columns=cols); report.append((True, "Onglet Scenarios absent : scénarios par défaut"))
                continue
            report.append((False, f"Onglet manquant : {sh}")); continue
        df = xl[sh].dropna(how="all")
        df.columns = [str(c).strip() for c in df.columns]
        miss = [c for c in cols if c not in df.columns]
        if miss:
            report.append((False, f"{sh} : colonnes manquantes ({', '.join(miss)})")); continue
        m[sh] = df
    if any(not ok for ok, _ in report):
        return None, report
    report.append((True, "Tous les onglets et toutes les colonnes attendus sont présents"))

    projet = {str(r["Champ"]).strip(): r["Valeur"] for _, r in m["Projet"].iterrows()}
    params = {str(r["Parametre"]).strip(): _num(r["Valeur"]) for _, r in m["Parametres"].iterrows()}
    defaults = {p[0]: p[1] for p in EX_PARAMS}
    for k, v in defaults.items():
        if k not in params:
            params[k] = float(v); report.append((True, f"Paramètre {k} absent : valeur par défaut {v}"))
    if not (0 < params["Rendement"] <= 1 and params["Nb_shifts"] > 0 and params["Duree_shift_min"] > params["Pause_min"] >= 0 and 0 <= params["Couverture_absences_pct"] <= 100 and 0 <= params["Taux_absenteisme_pct"] <= 100):
        report.append((False, "Paramètres de rendement, horaires ou absentéisme invalides"))
    if params["Demande_jour"] < 1 or params["Demande_jour"]%1:
        report.append((False, "Parametres : la demande journalière doit être positive"))

    postes = m["Postes"].copy()
    postes["Poste"] = postes["Poste"].astype(str).str.strip()
    postes["Nb_operateurs"] = pd.to_numeric(postes["Nb_operateurs"], errors="coerce").fillna(1).clip(lower=1).astype(int)
    postes["Contrainte_ergo"] = pd.to_numeric(postes["Contrainte_ergo"], errors="coerce").fillna(1).clip(1, 3).astype(int)
    postes["Critique"] = postes["Critique"].astype(str).str.strip().str.lower().str.startswith("o")
    if "Type_contrainte" not in postes.columns:
        postes["Type_contrainte"] = ""
    plist = postes["Poste"].tolist()
    if not plist or len(set(plist))!=len(plist): report.append((False,"Postes : codes uniques requis"))

    ops = m["Operations"].copy()
    ops["Poste"] = ops["Poste"].astype(str).str.strip()
    ops["Temps_s"] = pd.to_numeric(ops["Temps_s"], errors="coerce")
    if ops["Temps_s"].isna().any() or not np.isfinite(ops["Temps_s"]).all() or (ops["Temps_s"] <= 0).any():
        report.append((False, "Operations : certains temps ne sont pas des nombres"))
    unknown = sorted(set(ops["Poste"]) - set(plist))
    if unknown:
        report.append((False, f"Operations : postes inconnus ({', '.join(unknown)})"))
    else:
        report.append((True, f"Gamme cohérente : {len(ops)} opérations sur {len(plist)} postes"))

    opr = m["Operateurs"].copy()
    opr["Nom"] = opr["Nom"].astype(str).str.strip()
    if opr["Nom"].duplicated().any() or opr["Matricule"].astype(str).duplicated().any(): report.append((False,"Operateurs : identifiants uniques requis"))
    opr["Poste_habituel"] = opr["Poste_habituel"].astype(str).str.strip()
    opr["Contrainte_max"] = pd.to_numeric(opr["Contrainte_max"], errors="coerce").fillna(3).clip(1, 3).astype(int)
    opr["Restriction"] = opr["Restriction"].fillna("Aucune").astype(str)
    badp = sorted(set(opr["Poste_habituel"]) - set(plist) - {"Polyvalent", "Non affecté"})
    if badp:
        report.append((False, f"Operateurs : poste habituel inconnu ({', '.join(badp)}) - utiliser un code poste ou « Polyvalent »"))

    poly = m["Polyvalence"].copy()
    poly["Nom"] = poly["Nom"].astype(str).str.strip()
    if poly["Nom"].duplicated().any(): report.append((False,"Polyvalence : une ligne unique par opérateur"))
    nocol = [p for p in plist if p not in poly.columns]
    if nocol:
        report.append((False, f"Polyvalence : colonnes manquantes pour {', '.join(nocol)}"))
    else:
        poly = poly.set_index("Nom")[plist].apply(pd.to_numeric, errors="coerce").fillna(0).clip(0, 3).astype(int)
        miss = sorted(set(opr["Nom"]) - set(poly.index))
        if miss:
            report.append((False, f"Polyvalence : opérateurs absents de la matrice ({', '.join(miss)})"))
        else:
            report.append((True, f"Matrice de polyvalence complète : {len(opr)} opérateurs × {len(plist)} postes"))

    pres = m["Presence"].copy()
    pres["Date"] = pd.to_datetime(pres["Date"], errors="coerce", dayfirst=True).dt.date
    pres["Nom"] = pres["Nom"].astype(str).str.strip()
    pres["Absent"] = pres["Statut"].astype(str).str.lower().str.startswith("a")
    pres = pres.dropna(subset=["Date"])
    report.append((True, f"Pointage : {pres['Date'].nunique()} jour(s) d'historique"))

    sc = m["Scenarios"].copy()
    for c in ["Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"]:
        sc[c] = pd.to_numeric(sc[c], errors="coerce").fillna(0)
    sc["Scenario"] = sc["Scenario"].astype(str)

    if any(not ok for ok, _ in report):
        return None, report
    ids = dict(zip(opr["Nom"], opr["Matricule"].astype(str)))
    opr["Nom"] = opr["Nom"].map(ids)
    poly = poly.rename(index=ids)
    pres["Nom"] = pres["Nom"].map(ids)
    pres = pres.dropna(subset=["Nom"])
    for sh in ("Operateurs", "Polyvalence", "Presence"):
        xl[sh] = xl[sh].copy()
        xl[sh]["Nom"] = xl[sh]["Nom"].map(ids)
    params["Seuil_surcharge_pct"] = 100
    params["Seuil_sous_charge_pct"] = min(100, max(0, params["Seuil_sous_charge_pct"]))
    model = dict(projet=projet, params=params, postes=postes, ops=ops, opr=opr, poly=poly, pres=pres,
                 routines=m["Routines"].dropna(subset=["Point_de_controle"]), scenarios=sc,
                 raw={k: xl[k] for k in xl if k in SHEETS})
    return model, report


def source():
    """(contenu, nom, type) du fichier utilisé, selon l'ordre : import session > fichier site > exemple."""
    if "up_bytes" in st.session_state:
        return st.session_state["up_bytes"], st.session_state["up_name"], "Fichier importé"
    if DATA_FILE.exists():
        return DATA_FILE.read_bytes(), DATA_FILE.name, "Fichier du site"
    return template_bytes(), "Modèle (données d'exemple)", "Exemple"


def model():
    content, name, kind = source()
    m, rep = parse(content)
    if m is None and kind != "Exemple":
        st.error(f"Le fichier « {name} » contient des erreurs : retour aux données d'exemple. Voir l'onglet Données.")
        m, rep = parse(template_bytes()); name, kind = "Modèle (données d'exemple)", "Exemple"
    m["name"], m["kind"], m["report"] = name, kind, rep
    m["key"] = hashlib.md5(content).hexdigest()[:8]
    m["projet"].update(st.session_state.get("project_override", {}))
    override=st.session_state.get('roster_'+m['key'])
    if override is not None:
        m['opr'],m['poly']=override[0].copy(),override[1].copy()
        m['raw']['Operateurs']=m['opr'].copy()
        m['raw']['Polyvalence']=m['poly'].reset_index().rename(columns={'index':'Nom'})
    return m


def src_chip(m):
    return chip('DÉMONSTRATION' if m['kind']=='Exemple' else 'DOSSIER DE PRODUCTION', WARN if m['kind']=='Exemple' else BLUE)


def status_of(rate, p):
    if rate > 1: return "Surchargé"
    if rate >= p["Seuil_sous_charge_pct"] / 100: return "Bien chargé"
    return "Sous-chargé"


def polyvalents(m):
    p, pres = m["params"], m["pres"]
    n_post = int(m["postes"]["Nb_operateurs"].sum())
    by_rule = math.ceil(n_post * p["Taux_absenteisme_pct"] / 100 - 1e-9)
    daily = pres.groupby(["Date","Nom"])["Absent"].max().groupby(level=0).sum() if len(pres) else pd.Series(dtype=float)
    q = p["Couverture_absences_pct"] / 100
    by_hist = int(math.ceil(np.quantile(daily, q, method="inverted_cdf") - 1e-9)) if len(daily) else 0
    obs_rate = daily.mean() / max(1, pres["Nom"].nunique()) if len(daily) else 0
    dispo = max(0, len(m["opr"]) - n_post)
    return dict(n_post=n_post, by_rule=by_rule, by_hist=by_hist, need=by_hist if len(daily) else by_rule, dispo=dispo,
                days=len(daily), obs_rate=obs_rate, daily=daily)


def line_calc(m, demande=None, absent_pct=None, hs=0.0, ops=None, absents=None):
    p=m['params']; demande=int(p['Demande_jour'] if demande is None else demande)
    ops=active_ops(m) if ops is None else ops
    ouv0=p['Nb_shifts']*(p['Duree_shift_min']-p['Pause_min']); ouv=ouv0+hs
    takt=ouv0*60/demande
    ch=m['postes'].merge(ops.groupby('Poste')['Temps_s'].sum().rename('Charge_s'),on='Poste',how='left').fillna({'Charge_s':0})
    ch['Charge_op_s']=ch['Charge_s']/ch['Nb_operateurs']; ch['Taux']=ch['Charge_op_s']/takt
    ch['Statut']=ch['Taux'].map(lambda r: status_of(r,p))
    gi=ch['Charge_op_s'].idxmax(); goulot=ch.loc[gi,'Poste']; cyc0=float(ch.loc[gi,'Charge_op_s'])
    absents=[] if absents is None else absents
    plan,_,_=assign(m,absents); missing=int((plan.Statut=='Non tenu').sum())
    # Conservative serial line: a required unstaffed position blocks capacity.
    cyc=cyc0; cap=int(math.floor(ouv*60*p['Rendement']/cyc+1e-9)) if cyc>0 and not missing else 0
    eff=ch['Charge_s'].sum()/(ch['Nb_operateurs'].sum()*cyc0) if cyc0 else 0
    hs_need=max(0,math.ceil(demande*cyc/(60*p['Rendement'])-ouv-1e-9)) if cyc>0 and not missing else None
    return dict(demande=demande,absent=len(absents),hs=hs,ouv=ouv,takt=takt,ch=ch,goulot=goulot,cyc0=cyc0,cyc=cyc,cap=cap,couv=cap/demande,eff=eff,uncovered=missing,manque=max(0,demande-cap),hs_need=hs_need,missing=missing)


def active_ops(m):
    return st.session_state.get('approved_'+m['key'],m['ops'][['Poste','Operation','Temps_s']]).copy()


def scenario(m):
    return st.session_state.get('scenario_'+m['key'], {'dem':int(m['params']['Demande_jour']),'absents':[],'hs':0})


def balance_token(m, ops, dem):
    return hashlib.sha256((ops.to_json(orient='split')+str(dem)+str(m['params']['Rendement'])).encode()).hexdigest()


def reviewed(m,dem):
    ops=active_ops(m); draft=st.session_state.get('draft_'+m['key'],ops)
    return balance_token(m,draft,dem)==balance_token(m,ops,dem) and st.session_state.get('review_'+m['key'])==balance_token(m,ops,dem)


def assign(m, absents):
    """Maximum qualified coverage; preserve incumbents where possible, never double assign."""
    from scipy.optimize import linear_sum_assignment
    p,postes,opr,poly=m['params'],m['postes'],m['opr'],m['poly']
    lvl=max(2,int(p['Niveau_min_remplacement']))
    present=opr[~opr['Nom'].isin(absents)].reset_index(drop=True)
    slots=[r for _,r in postes.iterrows() for _ in range(int(r['Nb_operateurs']))]
    n=len(slots); k=len(present); score=np.full((n,k+n),-1e9); score[:,k:]=0
    for i,r in enumerate(slots):
        for j,o in present.iterrows():
            level=int(poly.loc[o['Nom'],r['Poste']])
            if level>=lvl and o['Contrainte_max']>=r['Contrainte_ergo']:
                score[i,j]=1000000*(n+1)+10000*int(r['Critique'])+100*int(o['Poste_habituel']==r['Poste'])+level
    ii,jj=linear_sum_assignment(score,maximize=True)
    rows=[]; used=set()
    for i,j in zip(ii,jj):
        r=slots[i]; poste=r['Poste']
        if j<k and score[i,j]>0:
            o=present.iloc[j]; nom=o['Nom']; used.add(nom)
            statut='Titulaire' if o['Poste_habituel']==poste else 'Affecté'
            rows.append(dict(Poste=poste,Operateur=nom,Statut=statut,Niveau=int(poly.loc[nom,poste]),Motif='Compétence et aptitude compatibles'))
        else: rows.append(dict(Poste=poste,Operateur='—',Statut='Non tenu',Niveau=0,Motif='Aucun opérateur qualifié disponible pour ce créneau'))
    plan=pd.DataFrame(rows).merge(postes[['Poste','Designation','Critique','Contrainte_ergo']],on='Poste',how='left')
    soutien=[o for o in present['Nom'] if o not in used]
    ergo=plan[(plan.Contrainte_ergo>=3)&(plan.Operateur!='—')]
    return plan,soutien,ergo


def coverage(m):
    lvl = int(m["params"]["Niveau_min_remplacement"])
    poly = m["poly"]
    per_post = (poly >= lvl).sum(axis=0).rename("Formés")
    per_op = (poly >= lvl).sum(axis=1).rename("Postes maîtrisés")
    return per_post, per_op


# ================================================================== WIDGETS COMMUNS
def scenario_controls(m, prefix):
    p=m['params']; k=prefix+'_'+m['key']; current=scenario(m)
    nominal={'dem':int(p['Demande_jour']),'absents':[],'hs':0}
    revision=hashlib.md5(repr(current).encode()).hexdigest()[:8]
    with st.container(border=True):
        mode=st.radio('Scénario',['Normal','Personnalisé'],index=0 if current==nominal else 1,
                      horizontal=True,key=k+'_mode_'+revision)
        locked=mode=='Normal'
        values=nominal if locked else current
        suffix=revision+'_'+mode
        a,b,c=st.columns(3)
        dem=a.number_input('Demande · pièces/j',min_value=1,value=int(values['dem']),step=1,disabled=locked,key=k+'_dem_'+suffix)
        hs=b.number_input('Heures sup. déjà prévues · min/j',min_value=0,value=int(values['hs']),step=15,disabled=locked,key=k+'_hs_'+suffix)
        ab=c.multiselect('Matricules absents',m['opr']['Nom'].tolist(),default=[x for x in values['absents'] if x in m['opr']['Nom'].tolist()],disabled=locked,key=k+'_ab_'+suffix)
        st.caption(f'{len(ab)} absent(s) · '+('Référence verrouillée' if locked else 'Simulation libre'))
        if st.button('Appliquer le scénario',type='primary',key=k+'_apply_'+suffix,icon=':material/tune:'):
            new=nominal.copy() if locked else {'dem':int(dem),'absents':ab,'hs':int(hs)}
            if new != current:
                st.session_state['scenario_'+m['key']]=new
                st.session_state.pop('review_'+m['key'],None)
            st.rerun()
        if (nominal if locked else {'dem':int(dem),'absents':ab,'hs':int(hs)})!=current:
            st.caption('Modifications non appliquées.')
    return current['dem'],current['absents'],current['hs']


def render_scenario_summary(m):
    sc=scenario(m)
    p=m['params']; nominal={'dem':int(p['Demande_jour']),'absents':[],'hs':0}
    with st.container(border=True):
        section('Scénario actif · lecture seule')
        a,b,c,d=st.columns(4)
        a.metric('Mode','Normal' if sc==nominal else 'Personnalisé')
        b.metric('Demande',f"{sc['dem']} pcs/j")
        c.metric('Temps ajouté',f"{sc['hs']} min/j")
        d.metric('Absents',len(sc['absents']))


def to_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY[1:])
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = max(12, min(45, max(len(str(x.value or "")) for x in col) + 2))
    return buf.getvalue()


def thresholds_legend(p):
    u = p["Seuil_sous_charge_pct"]
    return '<div class="thresholds">'+chip(f'Sous-chargé : &lt; {u:g} %', STATUS_COL['Sous-chargé'])+chip(f'Bien chargé : {u:g}–100 %', OK)+chip('Surchargé : &gt; 100 %', BAD)+'</div><div class="smallnote">Charge (%) = temps par opérateur / Takt Time × 100. Seuil bas configurable dans le classeur ; 85 % par défaut.</div>'


def yamazumi_legend(m, res):
    html(f'<div class="smallnote"><b>━━ Takt Time : {res["takt"]:.1f} s</b> · Seule ligne de référence</div>')


def yamazumi(m, res, ops=None, height=330):
    ops = m["ops"] if ops is None else ops
    p = m["params"]
    e = ops.merge(m["postes"][["Poste", "Nb_operateurs"]], on="Poste", how="left")
    e["Temps_op"] = e["Temps_s"] / e["Nb_operateurs"].fillna(1)
    e["Ordre"] = e.groupby("Poste").cumcount() + 1
    e["Rang"] = "Opération " + e["Ordre"].astype(str)
    plist = m["postes"]["Poste"].tolist()
    bars = alt.Chart(e).mark_bar(stroke="#fff", strokeWidth=1.2, cornerRadius=2).encode(
        x=alt.X("Poste:N", sort=plist, title=None, axis=alt.Axis(labelAngle=0, labelFontWeight=600)),
        y=alt.Y("sum(Temps_op):Q", title="Secondes par opérateur", axis=alt.Axis(grid=False)),
        color=alt.Color("Rang:N", legend=alt.Legend(orient="bottom", title=None),
                        scale=alt.Scale(range=[NAVY, BLUE, "#3B8FD9", "#7FB8E8", "#B9D7F2", "#DCEBFA"])),
        order=alt.Order("Ordre:Q", sort="ascending"), tooltip=["Poste", "Operation", alt.Tooltip("Temps_s:Q", title="Temps (s)"), alt.Tooltip("Temps_op:Q", title="Temps par opérateur (s)", format=".1f")])
    lines = pd.DataFrame({"y": [res["takt"]]})
    rule = alt.Chart(lines).mark_rule(color="#C2393D", strokeWidth=2.5, strokeDash=[7,4]).encode(y="y:Q", tooltip=[alt.Tooltip("y:Q", title="Takt Time (s)", format=".1f")])
    return (bars + rule).properties(height=height)


def footer(m):
    pj = m["projet"]
    html(f'<div class="foot">{pj.get("Site", "")} · {pj.get("Projet", "")} · {pj.get("Ligne", "")} · '
         f'Données : {m["name"]} · Production management</div>')


# ================================================================== PAGES
def candidate_table(m):
    rows=[]; lvl=max(2,int(m['params']['Niveau_min_remplacement']))
    for _,r in m['opr'].iterrows():
        skills=m['poly'].loc[r['Nom']]; eligible=[p for p in skills.index if p!=r['Poste_habituel'] and skills[p]>=lvl and r['Contrainte_max']>=m['postes'].set_index('Poste').loc[p,'Contrainte_ergo']]
        if eligible: rows.append({'Matricule':r['Nom'],'Poste actuel':r['Poste_habituel'],'Postes alternatifs':', '.join(eligible),'Couverture':len(eligible),'Niveau moyen':round(float(skills[eligible].mean()),2)})
    return pd.DataFrame(rows,columns=['Matricule','Poste actuel','Postes alternatifs','Couverture','Niveau moyen']).sort_values(['Couverture','Niveau moyen','Matricule'],ascending=[False,False,True])

def page_home():
    m = model(); pj = m["projet"]; res = line_calc(m)
    maj = pj.get("Mise_a_jour", "")
    maj = maj.strftime("%d/%m/%Y") if hasattr(maj, "strftime") else str(maj)
    wires = "".join(f'<path d="M0,{120 + i * 14} C180,{60 + i * 14} 320,{190 + i * 14} 520,{120 + i * 14} S820,{60 + i * 14} 980,{120 + i * 14}" '
                    f'fill="none" stroke="{c}" stroke-width="2.4" stroke-linecap="round"/>'
                    for i, c in enumerate([CYAN, "#FFFFFF", "#7FB8E8", CYAN, "#3B8FD9"]))
    html(f'<div class="hero"><svg class="w" viewBox="0 0 980 260">{wires}</svg>'
         f'<div style="position:relative">'
         f'<div class="t">Plateforme de pilotage de ligne</div>'
         f'<div class="d">Affectation selon les présents, capacité, équilibrage, routines de shift et tableau de bord, '
         f'calculés en temps réel à partir des données Excel de l\'usine.</div>'
         f'<div class="meta"><div>Projet<b>{pj.get("Projet", "-")}</b></div><div>Famille de câbles<b>{pj.get("Famille_cables", "-")}</b></div>'
         f'<div>Référence<b>{pj.get("Reference_cable", "-")}</b></div><div>Ligne<b>{pj.get("Ligne", "-")}</b></div>'
         f'<div>Mise à jour<b>{maj}</b></div></div></div></div>')
    st.write("")
    c = st.columns(4)
    c[0].markdown(kpi("Takt", f"{res['takt']:.0f}", "rythme demandé par le client", BLUE, icon="clock", unit="s"), unsafe_allow_html=True)
    c[1].markdown(kpi("Capacité", f"{res['cap']}", f"goulot {res['goulot']} · {res['cyc0']:.0f} s", OK if res["couv"] >= 1 else CRIT,
                      icon="gauge", unit="pcs/j"), unsafe_allow_html=True)
    c[2].markdown(kpi("Couverture", f"{res['couv']:.0%}", f"{res['cap'] - res['demande']:+d} pièces / jour",
                      OK if res["couv"] >= 1 else (CRIT if res["couv"] >= .9 else BAD), icon="trend"), unsafe_allow_html=True)
    c[3].markdown(kpi("Efficience", f"{res['eff']:.0%}", "équilibrage de la ligne", OK if res["eff"] >= .85 else CRIT, icon="layers"),
                  unsafe_allow_html=True)
    st.write("")
    section("Modules")
    mods = [("Répartition", "Affectation du jour par compétences, ergonomie et présence", PG["rep"]),
            ("Capacité", "Demande, capacité et scénarios de production", PG["cap"]),
            ("Concept Line", "Gamme, Yamazumi et rééquilibrage des postes", PG["cl"]),
            ("Routines", "Checklists de démarrage et suivi des écarts", PG["rout"])]
    cols = st.columns(4)
    for col, (t, d, pg) in zip(cols, mods):
        with col:
            html(f'<div class="card" style="min-height:96px"><div style="font-weight:700;color:{NAVY}">{t}</div>'
                 f'<div style="color:{MUTED};font-size:.84rem;margin-top:4px">{d}</div></div>')
            st.page_link(pg, label="Ouvrir", icon=":material/arrow_forward:")
    footer(m)


def page_data():
    m = model(); pj = m['projet']; k = m['key']
    page_header('Gestion des données', 'Données du projet', 'Identification, import et validation du dossier de production.')
    step = st.session_state.get('workflow', 1)
    html('<div class="workflow">'+''.join(f'<div class="{"active" if step==i else ""}"><b>{i:02}</b> {t}</div>' for i,t in enumerate(['Identification du projet','Import du fichier','Contrôle & validation','Analyse'],1))+'</div>')
    if step == 1:
        with st.form('project_'+k):
            a,b,c=st.columns(3)
            project=a.text_input('Nom du projet',str(pj.get('Projet','')))
            family=b.text_input('Famille de câbles',str(pj.get('Famille_cables','')))
            ref=c.text_input('Référence câble',str(pj.get('Reference_cable','')))
            a,b,c=st.columns(3)
            line=a.text_input('Ligne',str(pj.get('Ligne','')))
            day=b.date_input('Date de production')
            shift=c.selectbox('Shift',['Matin','Après-midi','Nuit'])
            if st.form_submit_button('Continuer vers l’import',type='primary'):
                if not all(x.strip() for x in (project,family,ref,line)): st.error('Tous les champs sont requis.')
                else:
                    st.session_state['project_override']={'Projet':project,'Famille_cables':family,'Reference_cable':ref,'Ligne':line,'Date':str(day),'Shift':shift}
                    st.session_state.workflow=2; st.rerun()
    elif step == 2:
        st.download_button('Modèle Excel',template_bytes(),'Modele_LEONI.xlsx')
        up=st.file_uploader('Classeur de production',type=['xlsx','xlsm'])
        if up is not None:
            mm,rep=parse(up.getvalue())
            if mm is None:
                for ok,msg in rep:
                    if not ok: st.error(msg)
            else:
                if st.button('Valider le fichier',type='primary'):
                    st.session_state.update(up_bytes=up.getvalue(),up_name=up.name,workflow=3); st.rerun()
        if st.button('Utiliser les données actuellement chargées'):
            st.session_state.workflow=3; st.rerun()
    elif step == 3:
        for ok,msg in m['report']: html(alert_box('ok' if ok else 'bad',msg))
        if all(ok for ok,_ in m['report']) and st.button('Confirmer et accéder à l’analyse',type='primary'):
            st.session_state.workflow=4; st.rerun()
    else:
        st.success('Dossier validé pour analyse.')
        st.page_link(PG['dash'],label='Ouvrir le tableau de bord')
    if step>1 and st.button('Étape précédente'):
        st.session_state.workflow=step-1; st.rerun()
    section('Dossier de production')
    c=st.columns(3)
    for col,label,key in zip(c,['Projet','Famille de câbles','Référence câble'],['Projet','Famille_cables','Reference_cable']):
        col.markdown(kpi(label,pj.get(key,'—')),unsafe_allow_html=True)
    with st.expander('Consulter les tables de production'):
        tabs=st.tabs(['Postes','Opérations','Opérateurs','Polyvalence','Présence'])
        for t,sh in zip(tabs,['Postes','Operations','Operateurs','Polyvalence','Presence']):
            t.dataframe(m['raw'][sh],hide_index=True,width='stretch')


def page_rep():
    m=model(); p=m['params']; pv=polyvalents(m); k=m['key']; current=scenario(m)
    page_header('WORKFORCE / 04','Affectation & polyvalence','Compétences et continuité de ligne.',src_chip(m))
    if m['kind']=='Exemple': st.info('M1082 et M1091 : opérateurs de démonstration, compétences à confirmer.')
    cols=st.columns(4)
    for col,label,value,sub in zip(cols,['Effectif total','Postes à tenir','Besoin statistique','Écart de dimensionnement'],[len(m['opr']),pv['n_post'],pv['need'],max(0,pv['n_post']+pv['need']-len(m['opr']))],['Tous opérateurs','Créneaux requis','Opérateurs supplémentaires recommandés','Effectif à compléter']): col.markdown(kpi(label,value,sub),unsafe_allow_html=True)
    with st.container(border=True):
        section('Dimensionnement statistique conservé')
        html(f'<div class="formula">Règle moyenne : ⌈{pv["n_post"]} × {p["Taux_absenteisme_pct"]:g} %⌉ = <b>{pv["by_rule"]}</b><br>Quantile empirique à {p["Couverture_absences_pct"]:g} % : <b>{pv["by_hist"]}</b> ({pv["days"]} jours)<br>Besoin retenu : <b>{pv["need"]}</b></div>')
        st.caption('Estimation historique, sans garantie de couverture future.')
        if pv['days']:
            dist=pv['daily'].value_counts().sort_index().rename_axis('Absents').reset_index(name='Jours')
            st.altair_chart(alt.Chart(dist).mark_bar(color=BLUE,cornerRadiusTopLeft=5,cornerRadiusTopRight=5).encode(x=alt.X('Absents:O',title='Opérateurs absents / jour'),y=alt.Y('Jours:Q',title='Nombre de jours'),tooltip=['Absents','Jours']).properties(height=180),width='stretch')
    section('Matrice unique — tous les opérateurs')
    st.caption('0 Non formé · 1 Formation · 2 Autonome · 3 Expert')
    matrix=m['opr'][['Nom','Poste_habituel','Contrainte_max','Restriction']].rename(columns={'Nom':'Matricule'}).merge(m['poly'].rename_axis('Matricule').reset_index(),on='Matricule',how='left')
    st.dataframe(matrix.style.background_gradient(cmap='Blues',subset=m['postes']['Poste'].tolist(),vmin=0,vmax=3),hide_index=True,width='stretch',row_height=40)
    with st.expander('Modifier les compétences ou ajouter un opérateur',expanded=False):
        st.caption('Compétences et aptitudes à valider par RH / formation.')
        conf={'Matricule':st.column_config.TextColumn(required=True),'Poste_habituel':st.column_config.SelectboxColumn('Poste habituel',options=m['postes']['Poste'].tolist()+['Non affecté','Polyvalent'],required=True),'Contrainte_max':st.column_config.NumberColumn('Aptitude maximale',min_value=1,max_value=3,step=1,required=True)}
        conf.update({x:st.column_config.NumberColumn(x,min_value=0,max_value=3,step=1) for x in m['postes']['Poste']})
        ed=st.data_editor(matrix,num_rows='dynamic',hide_index=True,width='stretch',column_config=conf,key='roster_editor_'+k+'_'+hashlib.md5(matrix.to_json().encode()).hexdigest()[:8])
        if st.button('Enregistrer la matrice',type='primary'):
            ids=ed.Matricule.fillna('').astype(str).str.strip(); aptitude=pd.to_numeric(ed.Contrainte_max,errors='coerce'); posts=m['postes']['Poste'].tolist(); skills=ed[posts].apply(pd.to_numeric,errors='coerce').fillna(0)
            if ids.eq('').any() or ids.duplicated().any() or aptitude.isna().any() or not aptitude.between(1,3).all() or not ed.Poste_habituel.isin(posts+['Non affecté','Polyvalent']).all() or not ((skills>=0)&(skills<=3)&(skills%1==0)).all().all(): st.error('Vérifiez les matricules uniques, aptitudes, postes et niveaux entiers de 0 à 3.')
            else:
                opr=pd.DataFrame({'Matricule':ids,'Nom':ids,'Poste_habituel':ed.Poste_habituel,'Contrainte_max':aptitude.astype(int),'Restriction':ed.Restriction.fillna('Non renseignée')}); skills.index=ids; skills.index.name='Nom'
                new_names=set(ids); old_names=set(m['opr']['Nom']); st.session_state['roster_'+k]=(opr.reset_index(drop=True),skills.astype(int)); st.session_state['scenario_'+k]={**current,'absents':sorted((set(current['absents']) & new_names) | (new_names-old_names))}; st.session_state.pop('review_'+k,None); st.rerun()
    section('Pointage et affectation du jour')
    dates=sorted(m['pres']['Date'].unique(),reverse=True)
    day=st.date_input('Date de référence',value=dates[0] if dates else dt.date.today(),min_value=dt.date(1900,1,1),max_value=dt.date(2100,12,31),format='DD/MM/YYYY',key='pointage_calendar_'+k)
    if day in dates:
        observed=m['pres'][m['pres']['Date']==day]; known=set(observed['Nom']); listed=set(m['opr']['Nom']); absent_set=set(observed[observed.Absent]['Nom']) & listed
        st.caption('Pointage enregistré : '+(', '.join(sorted(absent_set)) or 'Aucun absent enregistré')+'. Présences non pointées à confirmer.')
        if st.button('Utiliser ce pointage',key='use_pointage_'+k):
            st.session_state['scenario_'+k]={**current,'absents':sorted(absent_set | (listed-known))}; st.rerun()
    else:
        st.caption('Aucun pointage enregistré pour cette date. Confirmez les présences manuellement.')
    with st.form('attendance_'+k+'_'+hashlib.md5(repr(current).encode()).hexdigest()[:8]):
        absents=st.multiselect('Matricules absents ou indisponibles',m['opr']['Nom'].tolist(),default=[x for x in current['absents'] if x in m['opr']['Nom'].tolist()])
        if st.form_submit_button('Calculer et partager cette affectation',type='primary'):
            st.session_state['scenario_'+k]={**current,'absents':absents}; st.rerun()
    plan,free,_=assign(m,current['absents']); nt=int((plan.Statut=='Non tenu').sum())
    a,b,c=st.columns(3); a.metric('Absents',len(current['absents'])); b.metric('Créneaux non tenus',nt); c.metric('Disponibles non affectés',len(free))
    if nt: st.error('Affectation incomplète : ne pas promettre une capacité de ligne nominale.')
    else: st.success('Tous les créneaux sont couverts dans ce scénario, sous réserve de validation terrain.')
    st.dataframe(plan[['Poste','Designation','Operateur','Statut','Niveau','Motif']],hide_index=True,width='stretch')
    st.caption('Une affectation par opérateur. Aptitudes et restrictions à valider.')
    st.write('Opérateurs disponibles non affectés : '+(', '.join(free) if free else 'Aucun'))
    st.download_button('Exporter affectation et matrice',to_excel({'Affectation':plan,'Operateurs':m['opr'],'Polyvalence':m['poly'].reset_index(),'Historique_absences':pv['daily'].reset_index()}),'Affectation_LEONI.xlsx')
    st.page_link(PG['cap'],label='Recalculer la capacité avec cet effectif',icon=':material/arrow_forward:')
    footer(m)


def page_cap():
    m=model(); p=m['params']; k=m['key']
    page_header('CAPACITY / 03','Simulateur de capacité','Calcule automatiquement le temps supplémentaire nécessaire à la demande cible, avec ou sans rééquilibrage.',src_chip(m))
    dem,absents,hs=scenario_controls(m,'cap'); ops=active_ops(m)
    is_reviewed = reviewed(m,dem)
    if not is_reviewed:
        st.info('Estimation immédiate sur la dernière gamme appliquée. Vous pouvez affiner le résultat en étudiant puis validant la charge des postes.')
        st.page_link(PG['cl'],label='Étudier / optimiser la charge des postes',icon=':material/arrow_forward:')
    base=m['ops'][['Poste','Operation','Temps_s']].reset_index(drop=True)
    initial=line_calc(m,dem,hs=hs,ops=base,absents=absents); res=line_calc(m,dem,hs=hs,ops=ops,absents=absents)
    nominal=line_calc(m,dem,hs=0,ops=ops,absents=absents)
    total=nominal['hs_need']
    extra=res['hs_need']; after=line_calc(m,dem,hs=hs+extra,ops=ops,absents=absents) if extra is not None else None
    display='Non calculable' if extra is None else f'{extra//60} h {extra%60:02d}'
    render_deck([('target','Demande cible',dem,'pcs/j','Commande client',BLUE),('gauge','Capacité après équilibrage',res['cap'],'pcs/j','Avant temps supplémentaire résiduel',BLUE),('trend','Pièces manquantes',res['manque'],'pcs/j','Écart à la demande',OK if not res['manque'] else BAD),('clock','Temps résiduel',display,'','Minutes nettes pour la ligne',OK if extra==0 else CRIT)])
    if total is not None:
        with st.container(border=True):
            section('Heures supplémentaires nécessaires · calcul automatique')
            c1,c2,c3,c4=st.columns(4)
            c1.metric('Capacité sans heures sup.',f"{nominal['cap']} pcs/j")
            c2.metric('Besoin total',f'{total//60} h {total%60:02d}')
            c3.metric('Déjà planifiées',f'{hs//60} h {hs%60:02d}')
            c4.metric('Reste à ajouter',display)
            st.caption(f"Demande de référence : {int(p['Demande_jour'])} pcs/j · cible : {dem} pcs/j · écart : {dem-int(p['Demande_jour']):+d} pcs/j. Temps net de ligne, pas heures-personnes.")
            if extra and st.button('Appliquer les heures supplémentaires recommandées',type='primary',key='auto_hs_'+k):
                st.session_state['scenario_'+k]={'dem':dem,'absents':absents,'hs':hs+extra}
                st.rerun()
    a,b=st.columns([1.4,1])
    rows=[{'Scenario':'Sans heures sup.','Pieces':nominal['cap']},{'Scenario':'Avant équilibrage','Pieces':initial['cap']},{'Scenario':'Après équilibrage','Pieces':res['cap']}]
    if after: rows.append({'Scenario':'Après ajustement','Pieces':after['cap']})
    sdf=pd.DataFrame(rows)
    with a:
        with st.container(border=True):
            section('Comparaison des capacités')
            bars=alt.Chart(sdf).mark_bar(color=BLUE,cornerRadiusTopLeft=7,cornerRadiusTopRight=7).encode(x=alt.X('Scenario:N',sort=[x['Scenario'] for x in rows],title=None,axis=alt.Axis(labelAngle=0)),y=alt.Y('Pieces:Q',title='Pièces / jour'),tooltip=['Scenario','Pieces'])
            rule=alt.Chart(pd.DataFrame({'Demande':[dem]})).mark_rule(color=BAD,strokeDash=[6,4],strokeWidth=2).encode(y='Demande:Q',tooltip=['Demande'])
            st.altair_chart((bars+rule).properties(height=275),width='stretch')
            st.caption(f"Cycle initial : {initial['cyc0']:.1f} s → cycle de la gamme appliquée : {res['cyc0']:.1f} s · demande : {dem} pièces/j.")
    with b:
        with st.container(border=True):
            section('Plan de décision')
            if extra is None:
                st.error(f"{res['missing']} créneau(x) non tenu(s). Aucune capacité garantie pour cette ligne série. Les heures supplémentaires ne remplacent pas les compétences manquantes.")
                st.page_link(PG['rep'],label='Résoudre l’affectation',icon=':material/arrow_forward:')
            else:
                html(f'<div class="decisionhero"><small>TEMPS SUPPLÉMENTAIRE RÉSIDUEL</small><strong>{display}</strong><span>par jour · ligne entière</span></div>')
                st.write(f"**{extra} min** à ajouter aux {hs} min déjà planifiées. Capacité estimée : **{after['cap']} pièces/j**.")
                with st.expander('Hypothèses de calcul'):
                    st.caption('Minutes = max(0, demande × cycle / (60 × rendement) − temps disponible), arrondi au supérieur. Ne pas compter deux fois les pertes. Travail parallèle supposé équilibré.')
                if extra: st.warning('Estimation nette : horaires, sécurité et coût à valider.')
                else: st.success('La demande est couverte sans ajout supplémentaire.')
            st.write(f"Goulot résiduel : **{res['goulot']}** · Takt nominal : **{res['takt']:.1f} s**")
            st.caption('Revue : '+((st.session_state.get('reason_'+k) or 'Scénario examiné et accepté pour simulation.') if is_reviewed else 'Estimation provisoire, revue de charge non validée.'))
    plan,_,_=assign(m,absents)
    with st.expander('Vérifier les opérateurs affectés au scénario'):
        st.dataframe(plan,hide_index=True,width='stretch'); st.page_link(PG['rep'],label='Modifier les compétences et présences')
    st.download_button('Exporter la décision Excel',to_excel({'Comparaison':sdf,'Gamme_validee':ops,'Charge_postes':res['ch'],'Affectation':plan,'Plan':pd.DataFrame([{'Demande':dem,'Absents':len(absents),'HS_totales_necessaires_min':total,'HS_planifiees_min':hs,'HS_residuelles_min':extra,'Capacite_sans_HS':nominal['cap'],'Capacite_apres_HS':after['cap'] if after else None,'Revue_validee':is_reviewed,'Postes_non_tenus':res['missing']}])}),'Simulation_capacite_LEONI.xlsx')
    footer(m)


def optimize_balance(m, ops, allowed):
    """Exact minimax on user-authorized destinations; no precedence inferred."""
    from scipy.optimize import milp, Bounds, LinearConstraint
    ops=ops.reset_index(drop=True); plist=m['postes']['Poste'].tolist()
    counts=m['postes'].set_index('Poste')['Nb_operateurs']; orig=ops['Poste'].tolist()
    choices=[(i,p) for i in range(len(ops)) for p in plist if p==orig[i] or (i,p) in allowed]
    n=len(choices); mat=[]; lo=[]; hi=[]
    for i in range(len(ops)):
        mat.append([float(j==i) for j,p in choices]+[0]); lo.append(1); hi.append(1)
    for p in plist:
        mat.append([float(ops.loc[j,'Temps_s'])/counts[p] if q==p else 0 for j,q in choices]+[-1]); lo.append(-np.inf); hi.append(0)
        if p in orig:
            mat.append([float(q==p) for j,q in choices]+[0]); lo.append(1); hi.append(np.inf)
    A=np.asarray(mat); bounds=Bounds(np.zeros(n+1),np.r_[np.ones(n),np.inf]); integrality=np.r_[np.ones(n),0]
    constraints=LinearConstraint(A,lo,hi)
    result=milp(np.r_[np.zeros(n),1.],integrality=integrality,bounds=bounds,constraints=constraints,options={'time_limit':8})
    if not result.success: return None
    # Lexicographic tie-break: keep the minimum number of transfers at the optimal bottleneck.
    bound2=Bounds(np.zeros(n+1),np.r_[np.ones(n),float(result.x[-1])+1e-6])
    second=milp(np.r_[[float(p!=orig[i]) for i,p in choices],0.],integrality=integrality,bounds=bound2,constraints=constraints,options={'time_limit':8})
    sol=second.x if second.success else result.x
    out=ops.copy()
    for v,(i,p) in zip(sol,choices):
        if v>.5: out.loc[i,'Poste']=p
    return out


def render_charge_table(before, after):
    """Tableau HTML accessible, barres calculées sur le même scénario que le Yamazumi."""
    prev=before['ch'].set_index('Poste')
    scale=max(1.15,float(before['ch'].Taux.max())*1.08,float(after['ch'].Taux.max())*1.08)
    def cell(ratio,seconds,color):
        return (f'<div class="load-cell"><div class="load-numbers"><span>{seconds:.1f} s</span>'
                f'<strong style="color:{color}">{ratio:.1%}</strong></div>'
                f'<div class="charge-track" style="--takt:{100/scale:.4f}%" role="img" aria-label="Charge {ratio:.1%}, seuil 100 %">'
                f'<i style="width:{max(0,ratio/scale*100):.4f}%;background:{color}"></i></div></div>')
    rows=[]
    for r in after['ch'].itertuples():
        old=prev.loc[r.Poste]; color=STATUS_COL[r.Statut]; delta=r.Charge_op_s-float(old.Charge_op_s)
        rows.append(f'<tr><th scope="row">{escape(str(r.Poste))}</th><td>{escape(str(r.Designation))}</td>'
                    f'<td>{cell(float(old.Taux),float(old.Charge_op_s),STATUS_COL[old.Statut])}</td>'
                    f'<td>{cell(float(r.Taux),float(r.Charge_op_s),color)}</td>'
                    f'<td class="load-delta">{delta:+.1f} s</td><td><span class="load-status" style="--status:{color}">{escape(str(r.Statut))}</span></td></tr>')
    html('<div class="load-table-wrap"><table class="load-table"><thead><tr>'
         '<th>Poste</th><th>Opération / zone</th><th>Avant · référence</th><th>Après · simulation</th><th>Écart</th><th>Statut après</th>'
         '</tr></thead><tbody>'+''.join(rows)+'</tbody></table></div>')
    st.caption(f'Trait vertical : 100 % du takt ({after["takt"]:.1f} s).')


def page_cl():
    m=model(); p=m['params']; k=m['key']; current=scenario(m)
    page_header('LINE ENGINEERING / 02','Charge des postes','Équilibrage avant capacité.',src_chip(m))
    dem,absents,hs=current['dem'],current['absents'],current['hs']
    render_scenario_summary(m)
    st.page_link(PG['cap'],label='Modifier la demande et les paramètres dans Capacité',icon=':material/tune:')
    kb='draft_'+k; base=m['ops'][['Poste','Operation','Temps_s']].reset_index(drop=True)
    ops=st.session_state.get(kb,active_ops(m)).copy().reset_index(drop=True)
    before=line_calc(m,dem,hs=hs,ops=base,absents=absents); after=line_calc(m,dem,hs=hs,ops=ops,absents=absents)
    render_deck([('clock','Takt nominal',f"{after['takt']:.1f}",'s','Demande du scénario',BLUE),('target','Cycle initial',f"{before['cyc0']:.1f}",'s',f"Goulot {before['goulot']}",BAD),('target','Cycle proposé',f"{after['cyc0']:.1f}",'s',f"Goulot {after['goulot']}",OK if after['cyc0']<before['cyc0'] else BLUE),('layers','Efficience',f"{after['eff']:.1%}",'','Répartition proposée',BLUE)])
    if not len(ops): st.error('Aucune opération. Réimportez une gamme valide.'); return
    with st.container(border=True):
        section('Atelier de rééquilibrage — transferts autorisés uniquement')
        st.caption('Transferts compatibles uniquement.')
        plist=m['postes']['Poste'].tolist(); labels=[f'{r.Poste} · {r.Operation} ({r.Temps_s:g} s)' for r in ops.itertuples()]
        with st.form('move_'+k):
            a,b=st.columns([2,1]); i=a.selectbox('Opération à déplacer',range(len(labels)),format_func=lambda z:labels[z]); dest=b.selectbox('Poste destination',plist)
            allowed=st.checkbox('Compatibilité technique et sécurité vérifiées.')
            if st.form_submit_button('Simuler le transfert',type='primary'):
                if not allowed: st.warning('Confirmez la compatibilité du transfert avant la simulation.')
                elif dest==ops.loc[i,'Poste']: st.info('Le poste sélectionné est déjà celui de cette opération.')
                else:
                    new=ops.copy(); new.loc[i,'Poste']=dest; st.session_state[kb]=new; st.session_state.pop("review_"+k,None); st.rerun()
    with st.expander('Gamme détaillée — modifier les temps et opérations'):
        st.caption('Temps issus d’une gamme ou d’un chronométrage validé.')
        ed=st.data_editor(ops,hide_index=True,num_rows='dynamic',width='stretch',key='gamme_'+k+hashlib.md5(ops.to_json().encode()).hexdigest()[:8],column_config={'Poste':st.column_config.SelectboxColumn(options=plist,required=True),'Operation':st.column_config.TextColumn(required=True),'Temps_s':st.column_config.NumberColumn('Temps standard (s)',min_value=.01,step=.1,required=True)})
        confirmed=st.checkbox('Les temps et opérations modifiés ont été vérifiés par le service méthodes.',key='times_'+k)
        if st.button('Appliquer la gamme modifiée',disabled=not confirmed):
            tmp=ed.copy(); tmp['Temps_s']=pd.to_numeric(tmp['Temps_s'],errors='coerce')
            if tmp.empty or not tmp.Poste.isin(plist).all() or tmp.Operation.fillna('').astype(str).str.strip().eq('').any() or not np.isfinite(tmp.Temps_s).all() or (tmp.Temps_s<=0).any(): st.error('Vérifiez les opérations, les codes de postes et les temps strictement positifs.')
            else: st.session_state[kb]=tmp[['Poste','Operation','Temps_s']].reset_index(drop=True); st.session_state.pop('review_'+k,None); st.rerun()
    section('Yamazumi · affectation actuelle des opérations')
    st.altair_chart(yamazumi(m,after,ops,height=390),width='stretch')
    st.caption(f"Simulation en cours · Takt {after['takt']:.1f} s · Goulot {after['goulot']}")
    comp=before['ch'][['Poste','Charge_op_s']].rename(columns={'Charge_op_s':'Avant (s)'}).merge(after['ch'][['Poste','Charge_op_s','Statut']].rename(columns={'Charge_op_s':'Après (s)'}),on='Poste')
    comp['Écart (s)']=comp['Après (s)']-comp['Avant (s)']
    comp['Charge avant (%)']=comp['Avant (s)']/before['takt']*100
    comp['Charge après (%)']=comp['Après (s)']/after['takt']*100
    section('Charge par poste · avant / après')
    render_charge_table(before,after)
    st.caption(f"Charge totale avant : {base.Temps_s.sum():g} s · après : {ops.Temps_s.sum():g} s. Un transfert conserve le temps total de travail ; une modification de gamme peut le changer.")
    bound=float(ops.Temps_s.sum()/m['postes'].Nb_operateurs.sum())
    st.caption(f'Borne idéale du cycle : {bound:.1f} s (charge totale / nombre de créneaux). Si elle dépasse le takt, les seuls transferts ne suffiront pas.')
    if after['cyc0']>after['takt']: st.warning('Cycle > takt : justifiez les contraintes restantes.')
    else: st.success('Cycle compatible avec le takt nominal.')
    with st.container(border=True):
        section('Valider le scénario de charge')
        checked=st.checkbox('Je valide la revue de charge et les transferts.',key='approve_'+balance_token(m,ops,dem))
        reason=st.text_input('Justification / contraintes résiduelles',placeholder='Ex. contrôle électrique non transférable ; outillage fixe',key='reason_'+balance_token(m,ops,dem))
        if st.button('Valider et ouvrir la capacité',type='primary',disabled=not checked or (after['cyc0']>after['takt'] and not reason.strip())):
            st.session_state['approved_'+k]=ops.copy(); st.session_state['review_'+k]=balance_token(m,ops,dem); st.session_state['reason_'+k]=reason; st.switch_page(PG['cap'])
    st.download_button('Exporter le scénario de charge',to_excel({'Operations':ops,'Comparaison':comp}),'Concept_Line_LEONI.xlsx')
    footer(m)


def page_rout():
    m = model(); rout = m["routines"]
    page_header("Module 4", "Routines digitales", "Checklist de démarrage de shift. Chaque point non conforme devient un écart, "
                "visible immédiatement dans le tableau de bord.", src_chip(m))
    h1, h2, h3 = st.columns(3)
    day = h1.date_input("Date", dt.date.today(), format="DD/MM/YYYY")
    shift = h2.selectbox("Shift", ["Matin", "Après-midi", "Nuit"])
    resp = h3.selectbox("Responsable", ["Tous"] + sorted(rout["Responsable"].astype(str).unique()))
    sel = rout if resp == "Tous" else rout[rout["Responsable"].astype(str) == resp]
    a, b = st.columns([1.3, 1], gap="large")
    res_ = []
    with a:
        with st.container(border=True):
            for i, r in sel.reset_index(drop=True).iterrows():
                ok = st.toggle(str(r["Point_de_controle"]), value=True, key=f"rt_{m['key']}_{resp}_{i}")
                com = "" if ok else st.text_input("Écart", key=f"cm_{m['key']}_{resp}_{i}", placeholder="Décrire l'écart",
                                                  label_visibility="collapsed")
                res_.append(dict(Date=day, Shift=shift, Point_de_controle=r["Point_de_controle"], Responsable=r["Responsable"],
                                 Conforme="Oui" if ok else "Non", Commentaire=com))
    with b:
        rdf = pd.DataFrame(res_)
        n_ok = int((rdf["Conforme"] == "Oui").sum()) if len(rdf) else 0
        rate = n_ok / len(rdf) if len(rdf) else 0
        html(kpi("Conformité", f"{rate:.0%}", f"{n_ok} / {len(rdf)} points conformes", OK if rate == 1 else (CRIT if rate >= .8 else BAD), icon="check"))
        st.write("")
        ec = rdf[rdf["Conforme"] == "Non"] if len(rdf) else rdf
        html("".join(alert_box("bad", f"<b>{e['Point_de_controle']}</b> · {e['Responsable']}"
                                      f"{'<br>' + e['Commentaire'] if e['Commentaire'] else ''}") for _, e in ec.iterrows())
             or alert_box("ok", "Aucun écart : démarrage validé."))
        if st.button("Enregistrer la checklist", icon=":material/save:", type="primary", width="stretch"):
            st.session_state["hist"] = pd.concat([st.session_state.get("hist", pd.DataFrame()), rdf], ignore_index=True)
            st.toast("Checklist enregistrée", icon=":material/check:")
    hist = st.session_state.get("hist")
    if hist is not None and len(hist):
        with st.expander(f"Historique de la session ({len(hist)} lignes)", icon=":material/history:"):
            st.dataframe(hist, hide_index=True, width="stretch")
            st.download_button("Exporter l'historique (Excel)", to_excel({"Historique": hist, "Ecarts": hist[hist["Conforme"] == "Non"]}),
                               "Routines.xlsx", icon=":material/download:")
    footer(m)


def render_deck(cards):
    html('<div class="atlasdeck">'+''.join(f'<article class="atlascard" style="--accent:{color}"><div class="atlasicon">{svg(ic,color)}</div><div class="atlaslabel">{escape(str(label))}</div><div class="atlasvalue">{escape(str(value))}<small>{escape(str(unit))}</small></div><div class="atlassub">{escape(str(sub))}</div></article>' for ic,label,value,unit,sub,color in cards)+'</div>')

def page_dash():
    m=model(); p=m['params']; pj=m['projet']; pv=polyvalents(m)
    current=scenario(m); dem,ab,hs=current['dem'],current['absents'],current['hs']
    st.page_link(PG['cap'],label='Configurer le scénario',icon=':material/tune:')
    res=line_calc(m,dem,hs=hs,absents=ab); ch=res['ch'].copy()
    need=pv['need']
    overload=ch[ch['Taux']>1]; under=ch[ch['Taux']<p['Seuil_sous_charge_pct']/100]
    good=len(ch)-len(overload)-len(under)
    mode='DONNÉES DE DÉMONSTRATION' if m['kind']=='Exemple' else 'DOSSIER DE PRODUCTION'
    html(f'''<div class="commandhero"><svg class="harness-art" viewBox="0 0 600 240" fill="none" aria-hidden="true"><g stroke="#a7d9ff" stroke-width="1.2" opacity=".42"><path d="M-20 210 H110 Q150 210 180 170 L270 60 Q290 35 330 35 H600"/><path d="M-20 224 H125 Q165 224 195 184 L285 74 Q305 49 345 49 H600"/><path d="M-20 238 H140 Q180 238 210 198 L300 88 Q320 63 360 63 H600"/><path d="M190 184 H330 Q360 184 385 160 L455 90 Q480 65 510 65 H600"/><circle cx="270" cy="60" r="4"/><circle cx="385" cy="160" r="4"/><circle cx="455" cy="90" r="4"/><path d="M330 184 V215 H550" stroke-dasharray="3 5"/></g><g fill="#b9e7ff" opacity=".55"><circle cx="110" cy="210" r="2.5"/><circle cx="345" cy="49" r="2.5"/><circle cx="550" cy="215" r="3"/></g></svg><div class="hero-copy"><div class="eyebrow">PRODUCTION INTELLIGENCE / 01 &nbsp; · &nbsp; {mode}</div><h1>Tableau de <span>bord.</span></h1><p>{escape(str(pj.get('Projet','')))} &nbsp; / &nbsp; {escape(str(pj.get('Ligne','')))}</p><div class="projectref">{escape(str(pj.get('Famille_cables','')))} &nbsp; · &nbsp; {escape(str(pj.get('Reference_cable','')))}</div></div><div class="hero-score"><div class="ring" style="--progress:{min(100,max(0,res['couv']*100)):.2f}%"><div><strong>{res['couv']:.0%}</strong><small>COUVERTURE</small></div></div><div><div class="eyebrow">DEMANDE CLIENT</div><strong class="targetnum">{res['cap']:,} / {dem:,}</strong><p>pièces / jour · capacité estimée</p></div></div></div>''')
    cards=[('clock','Takt Time',f"{res['takt']:.1f}",'s','Cadence cible',BLUE),('target','Temps de cycle',f"{res['cyc']:.1f}",'s',f"Goulot {res['goulot']}",BAD if res['cyc']>res['takt'] else OK),('gauge','Capacité',res['cap'],'pcs/j','Capacité estimée',BLUE),('trend','Couverture',f"{res['couv']:.0%}",'',f"{res['cap']-dem:+d} pièces/j",OK if res['couv']>=1 else BAD),('layers','Efficience',f"{res['eff']:.0%}",'','Équilibrage de ligne',BLUE),('users','Remplaçants',need,'',f'Quantile historique · besoin',BLUE),('alert','Postes surchargés',len(overload),'',f'Sur {len(ch)} postes',BAD if len(overload) else OK),('clock','Heures sup. à ajouter',str(res['hs_need']) if res['hs_need'] is not None else 'Non calculable','min/j','Estimation du scénario',CRIT if res['hs_need'] else OK)]
    render_deck(cards)
    if not reviewed(m,dem):
        st.info('Indicateurs provisoires · charge à valider.')
        st.page_link(PG['cl'],label='Équilibrer la ligne',icon=':material/arrow_forward:')
    html(f'<div class="decisionstrip"><div><span>PRIORITÉ DE PRODUCTION</span><b>{escape(str(res["goulot"]))} · poste goulot</b></div><div><span>ÉCART AU TAKT</span><b>{res["cyc0"]-res["takt"]:+.1f} s</b></div><div><span>POSTES SURCHARGÉS</span><b>{len(overload)} / {len(ch)}</b></div><div><span>DEMANDE NON COUVERTE</span><b>{res["manque"]} pcs/j</b></div></div>')
    with st.container(border=True):
        html('<div class="panelhead"><span>01 / LOAD PROFILE</span><h3>Charge des postes</h3></div>')
        base=alt.Chart(ch).encode(y=alt.Y('Poste:N',sort=m['postes']['Poste'].tolist(),title=None,axis=alt.Axis(ticks=False,domain=False)))
        xmax=max(1.15,float(ch['Taux'].max())*1.16)
        bars=base.mark_bar(cornerRadiusEnd=7,size=17).encode(x=alt.X('Taux:Q',scale=alt.Scale(domain=[0,xmax]),axis=alt.Axis(format='%',grid=True),title=None),color=alt.Color('Statut:N',scale=alt.Scale(domain=list(STATUS_COL),range=list(STATUS_COL.values())),legend=None),tooltip=['Poste','Designation',alt.Tooltip('Taux:Q',format='.1%'),'Statut'])
        labels=base.mark_text(align='left',dx=7,color=NAVY,fontWeight=600).encode(x='Taux:Q',text=alt.Text('Taux:Q',format='.0%'))
        rule=alt.Chart(pd.DataFrame({'x':[1]})).mark_rule(color=NAVY,strokeDash=[4,4]).encode(x='x:Q')
        st.altair_chart((bars+labels+rule).properties(height=max(220,len(ch)*32)),width='stretch')
        html(f'<div class="loadkey"><div><b style="color:#b77916">{len(under):02}</b> Sous-chargés<br><small>&lt; {p["Seuil_sous_charge_pct"]:g} %</small></div><div><b style="color:#07866D">{good:02}</b> Bien chargés<br><small>{p["Seuil_sous_charge_pct"]:g}–100 %</small></div><div><b style="color:#D83F59">{len(overload):02}</b> Surchargés<br><small>&gt; 100 %</small></div></div>')
    st.download_button('Exporter les indicateurs',to_excel({'Charge':ch,'Candidats':candidate_table(m)}),'Tableau_de_bord.xlsx')


st.html("""<style>
.block-container{max-width:1700px!important;padding:2.7rem 2.1rem 2rem!important}
[data-testid="stSidebar"]{background:linear-gradient(160deg,#09264d,#064784);border-right:0}
[data-testid="stSidebar"] [data-testid="stSidebarNav"] a{color:white!important;border-radius:9px;margin:4px 9px;padding:12px}
[data-testid="stSidebar"] [data-testid="stSidebarNav"] a span{color:white!important;font-weight:600}
[data-testid="stSidebar"] [aria-current="page"]{background:#2169af!important}
[data-testid="stHeader"]{background:#fff!important;border-bottom:1px solid #dce5f0!important}
[data-testid="stHeader"] svg{fill:#17477c!important}
.stApp{background:linear-gradient(135deg,#f7faff,#eaf0f8)}
.kpi{border-radius:12px;min-height:105px;box-shadow:0 5px 18px #0b23410b}.kpi .v{font-size:2rem}
.ph h1{font-size:1.85rem;color:#09264d}.ph .k{letter-spacing:.14em}.ph{margin-bottom:.6rem}
.workflow{display:flex;gap:10px;margin:8px 0 20px;flex-wrap:wrap}.workflow div{flex:1;background:#fff;border:1px solid #d8e4f2;border-radius:30px;padding:12px 16px;font-weight:600;color:#365675}.workflow b{margin-right:8px}.workflow .active{background:#084886;color:white;border-color:#084886}
.thresholds{display:flex;gap:7px;flex-wrap:wrap;margin:5px 0}.smallnote{font-size:.8rem;color:#526782;margin:6px 0 10px}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input{background:white;color:#09264d;font-weight:600}
[data-testid="stVerticalBlockBorderWrapper"]{box-shadow:0 5px 20px #123b6410}
</style>""")

st.html('\n<style>\n[data-testid="stAppViewContainer"], [data-testid="stMain"]{background:#edf2f8!important}\n.block-container{max-width:1700px!important;padding:1.6rem 2.4rem 3rem!important}\n[data-testid="stHeader"]{background:#fff!important}\n[data-testid="stVerticalBlockBorderWrapper"]{background:#fff!important;border:1px solid #dce5f0!important;border-radius:18px!important;box-shadow:0 8px 28px #183a6810!important}\n.commandhero{display:flex;align-items:center;justify-content:space-between;gap:30px;overflow:hidden;position:relative;padding:30px 36px;border-radius:22px;background:radial-gradient(ellipse at 95% 0%,#1966ae 0%,transparent 55%),linear-gradient(125deg,#07182f,#0a3666);color:#fff;box-shadow:0 14px 32px #0a29482b;min-height:190px}\n.commandhero:before{content:\'\';position:absolute;inset:0;background:repeating-linear-gradient(120deg,transparent 0 45px,#8dbdf30b 46px 47px);pointer-events:none}\n.hero-copy,.hero-score{position:relative}.eyebrow{font-size:10px;letter-spacing:.19em;font-weight:700;color:#a7c9ef}.commandhero h1{font-size:clamp(32px,4vw,56px);line-height:1.05;color:white;margin:8px 0;font-weight:800;letter-spacing:-.045em}.commandhero h1 span{color:#68d7ff}.commandhero p{color:#d8e7fb;margin:4px 0;font-size:14px}.projectref{color:#a7c9ef;font-size:12px}.hero-score{display:flex;align-items:center;gap:22px}.ring{height:132px;width:132px;border-radius:50%;background:conic-gradient(#79d8ff var(--progress),#ffffff20 0);padding:8px;display:grid;place-items:center;flex:none}.ring>div{background:#103b68;width:100%;height:100%;border-radius:50%;display:flex;align-items:center;justify-content:center;flex-direction:column}.ring strong{font-size:32px;color:#fff}.ring small{font-size:9px;letter-spacing:.1em;color:#b5d4f5}.targetnum{font-size:24px;color:white;white-space:nowrap}\n.metricdeck{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:4px 0}.metriclux{background:#fff;border:1px solid #dce5f0;border-radius:17px;padding:18px 20px;position:relative;box-shadow:0 6px 18px #173b6410;overflow:hidden}.metriclux:nth-child(3){background:linear-gradient(145deg,#e0efff,#f8fbff);border-color:#bbd8f5}.metricindex{position:absolute;right:14px;top:12px;color:#a0b3ca;font-size:12px;font-weight:700}.metriclabel{font-size:10px;font-weight:800;letter-spacing:.13em;color:#526b87}.metricnumber{font-size:36px;line-height:1.3;font-weight:800;letter-spacing:-.045em;color:#09264d}.metricnumber small{font-size:13px;margin-left:6px;letter-spacing:0;color:#69809b}.metriccaption{font-size:12px;color:#526b87}.decisionstrip{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;background:#102d50;border-radius:13px;padding:13px 20px;color:#fff}.decisionstrip div{border-right:1px solid #ffffff20;padding-right:10px}.decisionstrip div:last-child{border:0}.decisionstrip span{display:block;font-size:9px;letter-spacing:.10em;color:#a9c4e2;font-weight:700}.decisionstrip b{display:block;font-size:15px;color:white;margin-top:3px}.panelhead span{font-size:10px;font-weight:800;color:#4475a8;letter-spacing:.15em}.panelhead h3{color:#102d50;font-size:21px;font-weight:750;margin:0;padding:3px 0 9px;letter-spacing:-.03em}.panelhead small{font-size:12px;color:#607995;font-weight:500}.loadkey{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;border-top:1px solid #e3ebf4;padding-top:12px;font-size:11px;color:#334e6b}.loadkey b{font-size:19px;margin-right:4px}.loadkey small{color:#637a95}.stationgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:10px}.station{background:#f5f8fc;border:1px solid #e1e9f3;border-top:3px solid var(--status);padding:12px;border-radius:12px}.stationcode{font-size:16px;font-weight:800;color:#12345a;display:flex;justify-content:space-between;gap:6px}.stationcode span{color:var(--status)}.stationname{font-size:12px;min-height:36px;color:#49627d;margin:5px 0}.stationtrack{height:5px;border-radius:8px;background:#dfe7f1;overflow:hidden;margin:8px 0}.stationtrack i{display:block;height:100%;background:var(--status)}.station small{font-size:10px;color:#526b87}\n@media(max-width:850px){.commandhero{flex-direction:column;align-items:flex-start;padding:22px}.metricdeck,.decisionstrip{grid-template-columns:repeat(2,1fr)}.block-container{padding:1rem!important}}\n</style>\n')
st.html("""<style>
[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at top right,#dbe9fa 0,transparent 45%),#f3f6fb!important}
.block-container{padding-top:3.8rem!important;max-width:1650px!important}
.atlasdeck{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:8px 0 15px}
.atlascard{position:relative;overflow:hidden;background:linear-gradient(155deg,#fff 65%,#eaf1fa);border:1px solid #dbe5f0;border-top:3px solid var(--accent);border-radius:17px;padding:19px 17px 16px;box-shadow:0 8px 22px #0b23410b;min-height:132px;transition:transform .2s,box-shadow .2s}
.atlascard:hover{transform:translateY(-3px);box-shadow:0 14px 30px #0b234120}
.atlasicon{position:absolute;right:13px;top:13px;width:43px;height:43px;border-radius:13px;background:color-mix(in srgb,var(--accent) 10%,white);display:grid;place-items:center}.atlasicon svg{width:25px;height:25px}
.atlaslabel{font-size:12px;color:#4b607c;font-weight:700;max-width:75%;min-height:30px}.atlasvalue{font-size:clamp(23px,2.7vw,38px);font-weight:800;color:#09264d;line-height:1.15;letter-spacing:-.05em}.atlasvalue small{font-size:12px;letter-spacing:0;margin-left:5px;color:#60738b}.atlassub{font-size:11px;color:#60738b;margin-top:9px}
.decisionhero{padding:24px;border-radius:18px;background:radial-gradient(ellipse at top right,#176eb4,transparent 70%),#09264d;color:white;display:flex;flex-direction:column;gap:8px}.decisionhero small{color:#b9d9f7;letter-spacing:.12em;font-size:10px}.decisionhero strong{font-size:40px;line-height:1.1}.decisionhero span{font-size:12px;color:#d8e8fa}
@media(max-width:900px){.atlasdeck{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:480px){.atlasdeck{grid-template-columns:1fr}}
</style>""")

st.html('\n<style>\n:root{--paper:#f4f7fb;--ink:#102e50;--accent-blue:#0057a4;--border-soft:#dde7f0}\n[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at 96% 4%,#dceaf8 0%,transparent 34%),radial-gradient(ellipse at 0% 72%,#e8f1fa 0%,transparent 30%),#f5f8fc!important;color:#102e50}\n.block-container{max-width:1540px!important;padding:3.4rem 2.6rem 2.8rem!important}\n[data-testid="stHeader"]{background:rgba(255,255,255,.97)!important;border-bottom:1px solid #e2eaf3!important}\n[data-testid="stVerticalBlockBorderWrapper"],[data-testid="stVerticalBlockBorderWrapper"]>div{border-color:#dce6f0!important;border-radius:20px!important}\n[data-testid="stVerticalBlockBorderWrapper"]{background:rgba(255,255,255,.98)!important;box-shadow:0 5px 22px #193d6310!important}\n.commandhero{min-height:188px;padding:28px 34px!important;border-radius:24px!important;background:linear-gradient(115deg,#0a2545 0%,#124e81 70%,#216fa7 100%)!important;box-shadow:0 13px 28px #113a6824!important;border:1px solid #ffffff20;isolation:isolate}\n.commandhero:before{background:radial-gradient(circle at 80% 8%,#d1eaff20,transparent 45%)!important}\n.harness-art{position:absolute;right:4%;bottom:-12%;width:55%;height:115%;pointer-events:none;z-index:-1;opacity:.66}\n.hero-copy,.hero-score{z-index:1}.commandhero h1{font-size:clamp(30px,3.4vw,48px)!important;letter-spacing:-.035em!important;font-weight:750!important}.commandhero h1 span{color:#99d8ff!important}\n.hero-score{padding:12px 18px;border-radius:20px;background:#092b4d65;border:1px solid #c4e7ff30;backdrop-filter:blur(8px)}\n.ring{width:110px!important;height:110px!important;padding:6px!important;background:conic-gradient(#a9dfff var(--progress),#c7ddf12b 0)!important}.ring>div{background:#123d61!important}.ring strong{font-size:29px!important}\n.atlasdeck{gap:13px!important;margin:12px 0 15px!important}\n.atlascard{min-height:125px!important;padding:17px 18px!important;border:1px solid #dbe6f0!important;border-top:1px solid #dbe6f0!important;border-radius:19px!important;background:#fff!important;box-shadow:0 5px 17px #173b640a!important;isolation:isolate}\n.atlascard:before{content:"";position:absolute;left:17px;top:0;width:37px;height:3px;background:var(--accent);border-radius:0 0 4px 4px}\n.atlascard:after{content:"";position:absolute;z-index:-1;right:-31px;bottom:-52px;width:125px;height:125px;border:1px solid #dce9f6;border-radius:50%;box-shadow:0 0 0 10px #eef4fa,0 0 0 11px #e0ebf5,0 0 0 21px #f6f9fc;opacity:.65;pointer-events:none}\n.atlascard:hover{transform:translateY(-2px)!important;box-shadow:0 9px 24px #163b6217!important}\n.atlasicon{width:39px!important;height:39px!important;border-radius:12px!important;right:14px!important;top:14px!important;border:1px solid color-mix(in srgb,var(--accent) 12%,white);background:color-mix(in srgb,var(--accent) 8%,white)!important}.atlasicon svg{width:22px!important;height:22px!important}\n.atlaslabel{font-size:12px!important;font-weight:650!important;color:#51677e!important;min-height:27px!important}.atlasvalue{font-size:clamp(23px,2.5vw,35px)!important;letter-spacing:-.035em!important;font-weight:750!important}.atlassub{font-size:11px!important;line-height:1.4;max-width:90%}\n.panelhead{padding:4px 0 10px!important;position:relative}.panelhead span{color:#537a9e!important;font-size:10px!important;letter-spacing:.13em!important}.panelhead h3{font-weight:700!important;color:#173b60!important;letter-spacing:-.02em!important}.panelhead:after{content:"";display:block;height:1px;margin-top:9px;background:linear-gradient(90deg,#b9d6ef,transparent 78%)}\n.decisionstrip{background:#e9f2fa!important;border:1px solid #d4e3f1!important;border-radius:16px!important;box-shadow:none!important}.decisionstrip b{color:#183e64!important}.decisionstrip span{color:#547390!important}\n.station{border-radius:15px!important;box-shadow:none!important;background:linear-gradient(160deg,#fff,#f3f8fc)!important}.stationtrack{height:6px!important;border-radius:10px!important}.stationtrack i{border-radius:10px!important}\n.decisionhero{background:linear-gradient(120deg,#123b60,#276b9e)!important;border-radius:20px!important;position:relative;overflow:hidden}.decisionhero:after{content:"";position:absolute;right:-30px;bottom:-65px;width:180px;height:180px;border-radius:50%;border:1px solid #ffffff35;box-shadow:0 0 0 15px #ffffff09,0 0 0 30px #ffffff07;pointer-events:none}\n.ph h1{font-weight:750!important;letter-spacing:-.035em!important}.workflow div{border-radius:13px!important}.workflow .active{background:#165a90!important}\n.stButton button,.stDownloadButton button{border-radius:11px!important;font-weight:600!important;transition:background .15s,border-color .15s}\n@media(max-width:900px){.block-container{padding:3rem 1rem 2rem!important}.commandhero{flex-wrap:wrap!important;padding:20px!important}.harness-art{width:95%;opacity:.35}.hero-score{width:100%;justify-content:flex-start}.atlasdeck{grid-template-columns:repeat(2,minmax(0,1fr))!important}}\n@media(max-width:480px){.atlasdeck{grid-template-columns:1fr!important}.hero-score{flex-wrap:wrap}.commandhero h1{font-size:32px!important}}\n@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transition:none!important}}\n</style>\n')

st.html('<style>\n:root{--royal:#101F50;--electric:#345DE0;--aqua:#00AFC1;--gold:#E5BB75}\n[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at 92% 0%,#DAE5FF 0,transparent 36%),radial-gradient(ellipse at 0% 75%,#DDF4F5 0,transparent 35%),#F5F7FD!important;color:#101F50}\n[data-testid="stHeader"]{background:#fff!important;border-bottom:1px solid #DEE5F5!important}\n[data-testid="stHeader"] a *,[data-testid="stHeader"] button *,[data-testid="stHeader"] span{color:#101F50!important}\n[data-testid="stHeader"] a[aria-current="page"]{background:#101F50!important}\n[data-testid="stHeader"] a[aria-current="page"] *{color:white!important}\n.commandhero{background:radial-gradient(ellipse at 85% 0%,#345DE0 0,transparent 60%),linear-gradient(115deg,#0A1539,#142B70 65%,#176A91)!important;border:1px solid #486AC0!important;box-shadow:0 16px 34px #101F5030!important}\n.commandhero:before{background:radial-gradient(circle at 70% 5%,#79DFF333,transparent 50%),repeating-linear-gradient(125deg,transparent 0 42px,#ffffff0b 43px 44px)!important}\n.commandhero h1 span{color:#6EE7E7!important}.harness-art{opacity:.85!important;filter:drop-shadow(0 0 5px #64E8E8)}\n.hero-score{background:#0A153980!important;border:1px solid #A5C6FF55!important}.ring{background:conic-gradient(#6EE7E7 var(--progress),#ffffff24 0)!important}.ring>div{background:#132758!important}\n.atlascard{background:linear-gradient(145deg,#fff 55%,#EEF3FF)!important;border-color:#DAE3F6!important;box-shadow:0 6px 20px #101F5010!important}\n.atlascard:before{width:52px!important;background:linear-gradient(90deg,var(--accent),color-mix(in srgb,var(--accent) 55%,white))!important}\n.atlascard:after{border-color:#C8D8FC!important;box-shadow:0 0 0 10px #E5EDFF,0 0 0 11px #D6E3FF,0 0 0 21px #F0F5FF!important}\n.atlascard:hover{transform:translateY(-4px)!important;box-shadow:0 12px 26px #294FC528!important;border-color:#A9BDF0!important}\n.atlasvalue{color:#101F50!important}.atlaslabel{color:#40547A!important}\n.atlasicon{background:color-mix(in srgb,var(--accent) 13%,white)!important}\n.panelhead h3,.ph h1{color:#101F50!important}.panelhead span{color:#294FC5!important}.panelhead:after{background:linear-gradient(90deg,#345DE0,#00AFC1,#E5BB75,transparent 90%)!important}\n.decisionstrip{background:linear-gradient(105deg,#101F50,#243D84)!important;border:1px solid #34539A!important;box-shadow:0 8px 18px #101F5020!important}.decisionstrip b{color:#FFFFFF!important}.decisionstrip span{color:#C6DAFF!important}\n.decisionhero{background:radial-gradient(ellipse at top right,#2C62C7,transparent 75%),#101F50!important}\n.station{background:linear-gradient(150deg,#fff,#EDF3FF)!important;border-color:#DCE5F5}.stationcode{color:#101F50!important}\n.workflow .active,button[kind="primary"]{background:#294FC5!important;border-color:#294FC5!important;color:#fff!important}\nbutton[kind="primary"]:hover{background:#101F50!important}.stTabs [data-testid="stTab"][aria-selected="true"]{background:#101F50!important}\n[data-testid="stVerticalBlockBorderWrapper"]{border-color:#DCE5F5!important;box-shadow:0 7px 22px #101F500C!important}\n@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transition:none!important}}\n</style>')

PG = {
"dash":st.Page(page_dash,title="Tableau de bord",default=True),
"data":st.Page(page_data,title="Données",url_path="donnees"),
"cl":st.Page(page_cl,title="Charge des postes",url_path="charge"),
"cap":st.Page(page_cap,title="Capacité",url_path="capacite"),
"rep":st.Page(page_rep,title="Affectation & polyvalence",url_path="affectation"),
"rout":st.Page(page_rout,title="Routines",url_path="routines"),
}
st.html("""<style>
[data-testid="stAppViewContainer"]{background:radial-gradient(ellipse at 96% 0%,#dbe9fd,transparent 38%),#f7f9fc!important}
[data-testid="stHeader"] a,[data-testid="stHeader"] a span{color:#183253!important;font-weight:650!important}
[data-testid="stHeader"] a[aria-current="page"] span{color:white!important}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input{border-radius:9px;color:#132d52!important}
[data-testid="stButton"] button:focus-visible,[data-testid="stDownloadButton"] button:focus-visible{outline:3px solid #00a8bf;outline-offset:3px}
[data-testid="stButton"] button:hover{border-color:#295dbe;box-shadow:0 3px 10px #193c661c}
.prestige-path{display:flex;gap:8px;flex-wrap:wrap;margin:10px 0 20px}.prestige-path span{flex:1;min-width:125px;background:white;border:1px solid #d6e2f1;border-radius:12px;padding:12px;color:#16355b;font-weight:650;font-size:13px}
</style>""")

st.html("""<style>
:root{--edition-navy:#10233f;--edition-blue:#1555a2;--edition-ink:#142c48;--edition-border:#dbe4ee}
[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:#f5f7fa!important;color:#142c48!important}
.block-container{max-width:1440px!important;padding:2.5rem 3rem 3rem!important}
[data-testid="stHeader"]{background:#f5f7fa!important;border-bottom:0!important}
[data-testid="stHeader"] button *,[data-testid="stHeader"] span{color:#263c56!important}
.st-key-edition_nav{background:#10233f;border-radius:22px;padding:18px 20px 20px;box-shadow:0 12px 32px #10233f20;margin-bottom:24px;border:1px solid #294665}
.edition-mast{display:flex;align-items:center;gap:12px;color:#b7c9dc;font-size:10px;letter-spacing:.16em;margin-bottom:13px}
.edition-mast b{color:#fff;font-weight:650}.edition-dot{width:8px;height:8px;border-radius:50%;background:#79d9d7;box-shadow:0 0 0 5px #79d9d719}.edition-divider{height:16px;width:1px;background:#59738f}
.st-key-edition_nav a{display:flex!important;align-items:center;min-height:65px;gap:8px;padding:12px!important;border:1px solid #36516e!important;border-radius:12px!important;background:#1c3654!important;color:#e0eaf5!important;transition:background .18s,transform .18s!important;white-space:normal!important}
.st-key-edition_nav a *{color:inherit!important;font-size:12px!important;font-weight:650!important;white-space:normal!important}
.st-key-edition_nav a [data-testid="stIconMaterial"]{font-size:23px!important;color:#9dc2e6!important}
.st-key-edition_nav a:hover{background:#2b527a!important;transform:translateY(-2px);border-color:#719bc7!important}
.st-key-edition_nav [class*="_active"] a{background:#fff!important;color:#10233f!important;border-color:#fff!important;box-shadow:0 6px 20px #0002}
.st-key-edition_nav [class*="_active"] a [data-testid="stIconMaterial"]{color:#1555a2!important}
.nav-index{color:#93acc5;font-size:9px;letter-spacing:.15em;padding:0 3px;text-align:right}
.ph{margin-bottom:22px;align-items:center}.ph h1{font-size:clamp(25px,2.4vw,35px)!important;color:#10233f!important}.ph p{font-size:13px;color:#536980!important}.ph .k{font-size:10px;color:#1555a2!important}
[data-testid="stVerticalBlockBorderWrapper"]{border-radius:18px!important;background:#fff!important;border-color:#dbe4ee!important;box-shadow:0 5px 20px #10233f08!important}
.atlascard,.kpi{background:#fff!important;border-radius:18px!important;border:1px solid #dbe4ee!important;box-shadow:0 6px 20px #10233f08!important;padding:20px!important;min-height:118px!important}
.atlascard:after{opacity:.38!important}.atlasvalue{color:#10233f!important}.atlaslabel{color:#52677e!important}.atlassub{font-size:12px!important}
.commandhero{background:linear-gradient(115deg,#10233f,#173d65 74%,#21648d)!important;border-color:#264869!important;border-radius:24px!important;box-shadow:0 12px 30px #10233f22!important}
.commandhero h1 span{color:#a2d5ef!important}.harness-art{filter:none!important;opacity:.5!important}.hero-score{background:#10233f80!important}.ring{background:conic-gradient(#a2d5ef var(--progress),#ffffff24 0)!important}
.stButton button,.stDownloadButton button,.stFormSubmitButton button{border-radius:11px!important;min-height:42px;transition:all .18s!important}
button[kind="primary"],button[kind="primaryFormSubmit"]{background:#1555a2!important;border-color:#1555a2!important;color:#fff!important}
button[kind="primary"]:hover,button[kind="primaryFormSubmit"]:hover{background:#10233f!important;transform:translateY(-1px)}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input{background:#fff!important;color:#142c48!important}
[data-testid="stNumberInput"] input:disabled{background:#edf1f5!important;color:#52677e!important;opacity:1!important}
[data-baseweb="select"]>div,[data-baseweb="input"]{border-radius:10px!important}
.st-title:before{background:#1555a2!important}.panelhead:after{background:linear-gradient(90deg,#92b5d9,transparent 80%)!important}
.stMarkdown p{line-height:1.55}.foot{color:#66758a!important}
@media(max-width:900px){.block-container{padding:2.5rem 1.2rem!important}.st-key-edition_nav{padding:14px}.st-key-edition_nav a{min-height:56px;padding:8px!important}}
@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transition:none!important}}
</style>""")


st.html("""<style>
/* Confort de lecture, pleine largeur, sans zoom navigateur. */
html{font-size:18px!important}
.block-container{width:100%!important;max-width:none!important;padding:2.7rem clamp(18px,2.4vw,46px) 3rem!important}
[data-testid="stMarkdownContainer"] p,[data-testid="stMarkdownContainer"] li,[data-testid="stWidgetLabel"] p,[data-testid="stRadio"] label p,[data-testid="stCheckbox"] label p{font-size:17px!important;line-height:1.55!important}
[data-testid="stCaptionContainer"] p, .smallnote,.foot{font-size:15px!important;line-height:1.5!important;color:#4b6078!important}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input,[data-testid="stDateInput"] input,[data-baseweb="select"] input,[data-baseweb="select"] [role="combobox"], [data-baseweb="select"] span:not([data-testid="stIconMaterial"]){font-size:17px!important}
[data-baseweb="select"]>div,[data-baseweb="input"]{min-height:48px!important}
.stButton button,.stDownloadButton button,.stFormSubmitButton button{min-height:48px!important;padding:.65rem 1rem!important}
.stButton button p,.stDownloadButton button p,.stFormSubmitButton button p,[data-testid="stPageLink"] p{font-size:16px!important}
.st-key-edition_nav{padding:20px 22px 22px!important}
.st-key-edition_nav a{min-height:76px!important;padding:12px 10px!important}
.st-key-edition_nav a *{font-size:16px!important;line-height:1.3!important}
.st-key-edition_nav a [data-testid="stIconMaterial"]{font-size:26px!important}
.edition-mast{font-size:13px!important}.nav-index{font-size:12px!important}
.ph h1{font-size:clamp(30px,2.7vw,44px)!important}.ph p{font-size:17px!important}.ph .k{font-size:13px!important}
.st-title{font-size:20px!important;margin:.4rem 0 .8rem!important}
.atlaslabel,.kpi .l{font-size:15px!important;line-height:1.4!important;min-height:34px!important}.atlassub,.kpi .s{font-size:15px!important;line-height:1.45!important}
.atlasvalue,.kpi .v{font-size:clamp(30px,3vw,46px)!important}.atlasvalue small,.kpi .v small{font-size:15px!important}
.atlascard,.kpi{min-height:145px!important;padding:22px!important}
.atlasicon{width:44px!important;height:44px!important}.atlaslabel{max-width:72%!important}
.panelhead span,.decisionstrip span,.decisionhero small{font-size:13px!important}.panelhead h3{font-size:25px!important}.decisionstrip b{font-size:19px!important}.decisionhero span{font-size:17px!important}
.stationname,.station small,.loadkey,.loadkey small,.formula,.legend,.alert,.chip{font-size:15px!important;line-height:1.45!important}.stationname{min-height:44px!important}.stationcode{font-size:19px!important}
[data-testid="stMetricLabel"] p{font-size:16px!important}[data-testid="stMetricValue"]{font-size:30px!important}
[data-testid="stExpander"] summary p{font-size:17px!important}
@media(max-width:1100px){.st-key-edition_nav [data-testid="stHorizontalBlock"]{flex-wrap:wrap!important}.st-key-edition_nav [data-testid="stColumn"]{flex:1 1 30%!important;min-width:140px!important}}
@media(max-width:600px){.block-container{padding:3rem 14px 2rem!important}.st-key-edition_nav [data-testid="stColumn"]{flex:1 1 45%!important}.st-key-edition_nav a *{font-size:14px!important}}
</style>""")

st.html("""<style>
.edition-mast{gap:20px!important;margin-bottom:18px!important;letter-spacing:.10em!important;min-height:44px}.edition-logo{display:block;flex-shrink:0;max-width:160px}.edition-site{margin-left:auto;color:#b7c9dc;font-size:13px}.edition-divider{height:30px!important}.st-key-edition_nav{margin-top:0!important}
.charge-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(205px,1fr));gap:16px;margin:12px 0 8px}.charge-card{background:linear-gradient(155deg,#fff,#f1f6fc);border:1px solid #dbe4ee;border-top:3px solid var(--status);border-radius:19px;padding:18px;min-width:0;box-shadow:0 5px 18px #10233f09;transition:transform .2s,box-shadow .2s}.charge-card:hover{transform:translateY(-3px);box-shadow:0 9px 22px #10233f16}.charge-head{display:flex;justify-content:space-between;align-items:center;gap:8px}.charge-head strong{font-size:22px;color:#10233f}.charge-head span{font-size:13px;background:#e9eff7;padding:4px 8px;border-radius:8px;color:#314c69}.charge-name{font-size:16px;color:#405774;min-height:52px;margin:7px 0 13px}.charge-label{display:flex;justify-content:space-between;font-size:16px;color:#3d536e;margin-top:10px}.charge-label strong{font-size:20px}.charge-track{position:relative;background:#e0e7ef;height:9px;border-radius:10px;margin:7px 0 4px}.charge-track i{height:100%;display:block;border-radius:10px}.charge-track:after{content:'';position:absolute;left:var(--takt);top:-3px;height:15px;border-left:2px solid #34455b}.charge-seconds{font-size:15px;color:#536980}.charge-status{font-size:15px;font-weight:700;margin-top:14px}.charge-card .charge-status{border-top:1px solid #dbe4ee;padding-top:10px}
@media(max-width:600px){.edition-site{display:none}.edition-mast{gap:10px!important}.edition-logo{max-width:110px}.charge-grid{grid-template-columns:repeat(auto-fit,minmax(150px,1fr))}.charge-card{padding:13px}}
</style>""")

st.html('<style>\n.load-table-wrap{overflow-x:auto;border:1px solid #dbe4ee;border-radius:17px;background:#fff;margin:14px 0 6px;box-shadow:0 5px 18px #10233f09}\n.load-table{width:100%;border-collapse:collapse;min-width:900px;font-size:16px;color:#10233f;table-layout:auto}.load-table th,.load-table td{padding:17px 18px;text-align:left;border-bottom:1px solid #e6edf4;vertical-align:middle}.load-table thead th{background:#eaf1fa;color:#23456b;font-size:15px;font-weight:700;white-space:nowrap}.load-table tbody th{font-size:18px;font-weight:750}.load-table tbody tr:last-child>*{border-bottom:none}.load-table tbody tr:hover{background:#f3f7fc}.load-cell{min-width:170px}.load-numbers{display:flex;justify-content:space-between;gap:12px;align-items:center;margin-bottom:7px;font-variant-numeric:tabular-nums}.load-numbers strong{font-size:18px}.load-cell .charge-track{height:10px;margin:4px 0}.load-cell .charge-track i{transition:width .25s ease}.load-status{color:var(--status);font-weight:700;white-space:nowrap}.load-delta{white-space:nowrap;font-variant-numeric:tabular-nums}\n</style>')

st.html("""<style>
/* Suppression du bandeau natif et de la marge supérieure. */
header[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDecoration"] {display:none!important;}
[data-testid="stMainBlockContainer"], .block-container {padding-top:0.35rem!important; margin-top:0!important;}
.st-key-edition_nav {margin-top:0!important;}
@media(max-width:600px){.block-container{padding-top:0.35rem!important;}}
</style>""")

nav = st.navigation(list(PG.values()),position="hidden")
# Navigation native Streamlit : les liens conservent l'état de session.
with st.container(key="edition_nav"):
    html(f'<div class="edition-mast">{logo_html(36)}<span class="edition-divider"></span><b>PILOTAGE DE PRODUCTION</b><span class="edition-site">BERCHID</span></div>')
    navcols=st.columns(6,gap="small")
    navitems=[('dash','Tableau de bord',':material/space_dashboard:'),('data','Données',':material/database:'),('cl','Charge des postes',':material/view_week:'),('cap','Capacité',':material/speed:'),('rep','Affectation & polyvalence',':material/hub:'),('rout','Routines',':material/fact_check:')]
    for i,(code,label,pictogram) in enumerate(navitems):
        with navcols[i]:
            with st.container(key='nav_'+code+('_active' if nav.url_path==PG[code].url_path else '')):
                st.page_link(PG[code],label=label,icon=pictogram,width='stretch')
                html(f'<div class="nav-index">{i+1:02d} / 06</div>')
nav.run()

