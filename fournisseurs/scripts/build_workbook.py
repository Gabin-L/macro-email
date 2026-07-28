"""
Etape 3/3 du pipeline (voir README.md) : genere le classeur Excel final
complet (4 feuilles) sur la base graphique de Fournisseurs_Fusion.xlsx
(bandeau bleu fonce FF1F4E79, police Arial, en-tete blanc gras centre,
filtres, volets figes).

Usage : python3 build_workbook.py (apres parse_sources.py + build_directory.py)
Ecrit fournisseurs/output/Annuaire_Fournisseurs_STIA.xlsx -- puis lancer
scripts/office/soffice.py ou recalc.py (skill xlsx) pour calculer les
formules de la feuille Synthese avant diffusion.
"""
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
SCRATCH = ROOT / "output" / "_intermediate"
companies = json.loads(SCRATCH.joinpath("companies.json").read_text())
records = json.loads(SCRATCH.joinpath("records_raw.json").read_text())

TODAY = date.today()
OUT_PATH = ROOT / "output" / "Annuaire_Fournisseurs_STIA.xlsx"

DARK_BLUE = "FF1F4E79"
GRAY_TEXT = "FF404040"
WHITE = "FFFFFFFF"
LIGHT_BAND = "FFF2F6FA"
AMBER = "FFFCE4B0"
FONT_NAME = "Arial"

title_font = Font(name=FONT_NAME, size=13, bold=True, color=WHITE)
subtitle_font = Font(name=FONT_NAME, size=10, color=GRAY_TEXT, italic=True)
header_font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
body_font = Font(name=FONT_NAME, size=10)
body_font_bold = Font(name=FONT_NAME, size=10, bold=True)

title_fill = PatternFill("solid", fgColor=DARK_BLUE)
band_fill = PatternFill("solid", fgColor=LIGHT_BAND)
amber_fill = PatternFill("solid", fgColor=AMBER)

thin = Side(style="thin", color="FFD9D9D9")
cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

top_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
center_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_center = Alignment(horizontal="left", vertical="center")


def style_title_row(ws, row, ncols, text, height=28):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = title_font
    c.fill = title_fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = title_fill
    ws.row_dimensions[row].height = height


def style_subtitle_row(ws, row, ncols, text, height=16):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = subtitle_font
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = height


def style_header_row(ws, row, headers, height=20):
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = header_font
        c.fill = title_fill
        c.alignment = center_wrap
        c.border = cell_border
    ws.row_dimensions[row].height = height


PRETTY_SECTOR = {
    "Decoupe laser": "Découpe laser",
    "Metaux d'apport de soudage": "Métaux d'apport de soudage",
    "Controle non destructif (CND)": "Contrôle non destructif (CND)",
    "Cryogenie / Fluides cryogeniques": "Cryogénie / Fluides cryogéniques",
    "Genie civil / Carottage": "Génie civil / Carottage",
    "Geometre / Topographe": "Géomètre / Topographe",
    "Instrumentation / Regulation": "Instrumentation / Régulation",
    "Joints d'etancheite": "Joints d'étanchéité",
    "Matiere plastique": "Matière plastique",
    "Non categorise - a verifier": "Non catégorisé - à vérifier",
    "Sous-traitance industrielle (metallerie/soudure)": "Sous-traitance industrielle (métallerie/soudure)",
    "Cintrage / Faconnage tube": "Cintrage / Façonnage tube",
    "Elec / Automatisme": "Élec. / Automatisme",
    "Air comprime / Pneumatique": "Air comprimé / Pneumatique",
}


def pretty_sector(s):
    return PRETTY_SECTOR.get(s, s)


SOURCE_LABELS = {
    "Listing_Fournisseur": "Listing Fournisseurs/Sous-traitants",
    "Contacts_Anthony": "Contacts fournisseurs (Anthony)",
    "Fusion_SousTraitantsDerval": "Fournisseurs Fusion – Sous-traitants Derval",
    "Fusion_Annuaire": "Fournisseurs Fusion – Annuaire",
}


def pretty_sources(srcs):
    return "\n".join(SOURCE_LABELS.get(s, s) for s in srcs)


wb = Workbook()

# ===========================================================================
# Feuille 1 : Annuaire Fournisseurs
# ===========================================================================
ws = wb.active
ws.title = "Annuaire Fournisseurs"
NCOLS = 10
HEADERS = [
    "Entreprise", "Contact(s)", "Email(s)", "Téléphone(s)",
    "Secteur d'activité", "Spécificité / Domaine de compétences",
    "Type", "Localisation (sous-traitants)", "Sources", "Notes de vérification",
]
style_title_row(ws, 1, NCOLS, "ANNUAIRE FOURNISSEURS — BE STIA (fusion Listing + Contacts Anthony + Fournisseurs Fusion)")
style_subtitle_row(
    ws, 2, NCOLS,
    f"{len(companies)} fournisseurs / sous-traitants / prestataires consolidés sans doublon "
    f"— mise à jour du {TODAY.strftime('%d/%m/%Y')}. Vérification croisée détaillée en feuille "
    "«Vérification croisée».",
)
ws.row_dimensions[3].height = 6
style_header_row(ws, 4, HEADERS)

col_widths = [26, 24, 30, 16, 22, 42, 18, 22, 26, 40]
for i, w in enumerate(col_widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

start_row = 5
for i, c in enumerate(companies):
    r = start_row + i
    contacts_txt = "\n".join(c["contacts"])
    emails_txt = "\n".join(c["emails"])
    phones_txt = "\n".join(c["phones_fmt"])
    sectors_txt = "\n".join(pretty_sector(s) for s in c["secteurs"])
    spec_txt = "\n".join(f"• {p}" for p in c["specificite"]) if c["specificite"] else ""
    notes_txt = "\n".join(c["notes"])

    values = [
        c["entreprise"], contacts_txt, emails_txt, phones_txt,
        sectors_txt, spec_txt, c["type"], c["localisation"],
        pretty_sources(c["sources"]), notes_txt,
    ]
    max_lines = max(v.count("\n") + 1 for v in values if isinstance(v, str)) if values else 1
    ws.row_dimensions[r].height = max(15, min(max_lines, 8) * 13.5)

    for col, val in enumerate(values, start=1):
        cell = ws.cell(row=r, column=col, value=val or None)
        cell.font = body_font_bold if col == 1 else body_font
        cell.alignment = top_left
        cell.border = cell_border
        if i % 2 == 1:
            cell.fill = band_fill
    if c["notes"]:
        ws.cell(row=r, column=10).fill = amber_fill

end_row = start_row + len(companies) - 1
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:{get_column_letter(NCOLS)}{end_row}"
ws.sheet_view.showGridLines = False

# ===========================================================================
# Feuille 2 : Synthese par secteur
# ===========================================================================
ws2 = wb.create_sheet("Synthèse par secteur")
NCOLS2 = 3
style_title_row(ws2, 1, NCOLS2, "SYNTHÈSE — Fournisseurs par secteur d'activité")
style_subtitle_row(
    ws2, 2, NCOLS2,
    "Comptage automatique (formule) sur la colonne Secteur d'activité de la feuille "
    "«Annuaire Fournisseurs» — une fiche peut compter dans plusieurs secteurs.",
)
ws2.row_dimensions[3].height = 6
style_header_row(ws2, 4, ["Secteur d'activité", "Nombre de fournisseurs", "Part (/ total fiches)"])
ws2.column_dimensions["A"].width = 40
ws2.column_dimensions["B"].width = 22
ws2.column_dimensions["C"].width = 20

sector_counts = {}
for c in companies:
    for s in c["secteurs"]:
        sector_counts[pretty_sector(s)] = sector_counts.get(pretty_sector(s), 0) + 1
sector_order = sorted(sector_counts.items(), key=lambda kv: (-kv[1], kv[0]))

data_range = f"'Annuaire Fournisseurs'!$E${start_row}:$E${end_row}"
r2 = 5
for sector, _ in sector_order:
    ws2.cell(row=r2, column=1, value=sector).font = body_font
    ws2.cell(row=r2, column=1).border = cell_border
    ws2.cell(row=r2, column=1).alignment = left_center
    f_cell = ws2.cell(row=r2, column=2, value=f'=SUMPRODUCT(--ISNUMBER(SEARCH(A{r2},{data_range})))')
    f_cell.font = body_font
    f_cell.alignment = Alignment(horizontal="center", vertical="center")
    f_cell.border = cell_border
    p_cell = ws2.cell(row=r2, column=3, value=f"=B{r2}/{len(companies)}")
    p_cell.number_format = "0.0%"
    p_cell.font = body_font
    p_cell.alignment = Alignment(horizontal="center", vertical="center")
    p_cell.border = cell_border
    if (r2 - 5) % 2 == 1:
        for col in (1, 2, 3):
            ws2.cell(row=r2, column=col).fill = band_fill
    r2 += 1
end_row2 = r2 - 1
total_row = r2 + 1
ws2.cell(row=total_row, column=1, value="Total fiches fournisseur (Annuaire)").font = body_font_bold
ws2.cell(row=total_row, column=2, value=len(companies)).font = body_font_bold
ws2.cell(row=total_row, column=2).alignment = Alignment(horizontal="center")
ws2.freeze_panes = "A5"
ws2.auto_filter.ref = f"A4:C{end_row2}"
ws2.sheet_view.showGridLines = False

# ===========================================================================
# Feuille 3 : Sous-traitants - Procedes (matrice, + Mecatlantique recoupe)
# ===========================================================================
derval_rows = [r for r in records if r["source"] == "Fusion_SousTraitantsDerval"]
MECATLANTIQUE_EXTRA = {
    "raison_sociale": "MECATLANTIQUE (Meca Atlantique)",
    "ville": "Saint-Herblain", "dept": "44", "distance": "n.c.",
    "laser": "X", "pliage": "X", "usinage": "X", "cintrage": "", "emboutissage": "",
    "metallerie": "Laser, pliage, soudure, chaudronnerie",
    "certif": "Contact Philippe BESNIER — 02 40 28 23 63 — philippe.besnier@meca-atlantique.fr "
              "(recoupé avec Listing_Fournisseurs, absent du tableau procédés d'origine).",
}

ws3d = wb.create_sheet("Sous-traitants – Procédés")
NCOLS3D = 12
style_title_row(ws3d, 1, NCOLS3D, "SOUS-TRAITANTS INDUSTRIELS — Matrice des procédés (zone Derval 44)")
style_subtitle_row(
    ws3d, 2, NCOLS3D,
    "Tous procédés confondus : découpe laser · pliage · usinage · cintrage · emboutissage · "
    "métallerie/soudure — repris de Fournisseurs_Fusion.xlsx et complété (13e ligne recoupée "
    "avec Listing_Fournisseurs).",
)
ws3d.row_dimensions[3].height = 6
headers3d = ["N°", "Raison sociale", "Ville / Commune", "Dép.", "Distance Derval",
             "Laser", "Pliage", "Usinage", "Cintrage", "Emboutissage",
             "Métallerie / Soudure", "Certification / Note"]
style_header_row(ws3d, 4, headers3d)
widths3d = [6, 34, 20, 8, 14, 8, 8, 8, 9, 12, 30, 44]
for i, w in enumerate(widths3d, start=1):
    ws3d.column_dimensions[get_column_letter(i)].width = w

r = 5
n = 1
for rec in derval_rows:
    rs = rec["company_raw"]
    ville_full = rec["locality"].split(" - ~")[0].split(" - ")[0] if rec["locality"] else ""
    distance = rec["locality"].split(" - ")[-1] if " - " in rec["locality"] else ""
    procedes = {p.lower() for p in rec["produits"]}
    metallerie_txt = next((p for p in rec["produits"] if p.lower() not in
                            {"decoupe laser", "pliage", "usinage", "cintrage", "emboutissage"}), "")
    vals = [
        n, rs, ville_full, "44" if "(44)" in rec["locality"] else "49", distance,
        "X" if "decoupe laser" in procedes else "",
        "X" if "pliage" in procedes else "",
        "X" if "usinage" in procedes else "",
        "X" if "cintrage" in procedes else "",
        "X" if "emboutissage" in procedes else "",
        metallerie_txt, rec["extra_notes"],
    ]
    for col, v in enumerate(vals, start=1):
        cc = ws3d.cell(row=r, column=col, value=v if v != "" else None)
        cc.font = body_font_bold if col == 2 else body_font
        cc.alignment = center_wrap if col in (1, 4, 5, 6, 7, 8, 9, 10) else top_left
        cc.border = cell_border
        if (n - 1) % 2 == 1:
            cc.fill = band_fill
    ws3d.row_dimensions[r].height = 28
    r += 1
    n += 1

extra = MECATLANTIQUE_EXTRA
vals = [
    n, extra["raison_sociale"], extra["ville"], extra["dept"], extra["distance"],
    extra["laser"], extra["pliage"], extra["usinage"], extra["cintrage"], extra["emboutissage"],
    extra["metallerie"], extra["certif"],
]
for col, v in enumerate(vals, start=1):
    cc = ws3d.cell(row=r, column=col, value=v if v != "" else None)
    cc.font = body_font_bold if col == 2 else body_font
    cc.alignment = center_wrap if col in (1, 4, 5, 6, 7, 8, 9, 10) else top_left
    cc.border = cell_border
    cc.fill = band_fill
ws3d.row_dimensions[r].height = 30
end_row3d = r

ws3d.freeze_panes = "A5"
ws3d.auto_filter.ref = f"A4:{get_column_letter(NCOLS3D)}{end_row3d}"
ws3d.sheet_view.showGridLines = False

# ===========================================================================
# Feuille 4 : Verification croisee
# ===========================================================================
ws4 = wb.create_sheet("Vérification croisée")
NCOLS4 = 2
style_title_row(ws4, 1, NCOLS4, "VÉRIFICATION CROISÉE — Méthode, fusions et corrections apportées")
style_subtitle_row(
    ws4, 2, NCOLS4,
    "Recoupement des 3 fichiers sources (nom d'entreprise, email, téléphone, domaine mail) "
    "pour fusionner sans doublon et corriger les incohérences détectées.",
)
ws4.row_dimensions[3].height = 6
ws4.column_dimensions["A"].width = 95
ws4.column_dimensions["B"].width = 20

with_notes = [c for c in companies if c["notes"]]
n_secret = sum(1 for c in companies if any("identifiant/mot de passe" in n for n in c["notes"]))
n_typo = sum(1 for c in companies if any("Correction" in n for n in c["notes"]))
n_alias = sum(1 for c in companies if any("Fusionné avec la variante" in n for n in c["notes"]))
n_flag = sum(1 for c in companies if any("vérifier" in n.lower() for n in c["notes"]))

method_lines = [
    ("section", "Méthode de fusion", 12),
    ("step", "1. Regroupement — chaque ligne source est rattachée à une fiche par nom d'entreprise "
     "normalisé (accents/casse/espaces ignorés).", 14),
    ("step", "2. Fusion automatique — deux fiches de noms différents sont fusionnées automatiquement "
     "si elles partagent un email strictement identique (ex CAMPBON MECANIQUE / MECANIQUE CAMPBON, "
     "DELTA MECA / DELTAMECA, SERIC / SERIC TECHNOLOGIE, MECA PROTEC / MECAPROTEC, MECATLANTIQUE / "
     "Meca Atlantique).", 28),
    ("step", "3. Recoupement domaine + téléphone — les domaines mail non génériques et les téléphones "
     "partagés par plusieurs fiches de noms différents ont été passés en revue un par un : fusionnés "
     "quand la correspondance était confirmée, sinon signalés pour vérification manuelle plutôt que "
     "fusionnés à tort.", 28),
    ("step", "4. Rapprochement orthographique — comparaison de similarité entre les 179 noms normalisés "
     "pour détecter des variantes non repérées par les étapes 2-3 ; les faux positifs (ex ACM Atlantique "
     "/ Mecatlantique, LC Technologies / Soliso Technologies — sociétés distinctes) ont été explicitement "
     "écartés, pas fusionnés.", 28),
    ("step", "5. Sécurité — les cellules contenant un identifiant/mot de passe (portail transporteur, "
     "ligne GEODIS) ont été détectées et exclues de l'annuaire plutôt que diffusées.", 14),
    ("blank", "", 6),
    ("section", f"Résultat — {len(companies)} fiches fournisseur uniques (451 lignes sources fusionnées)", 14),
    ("step", f"— Fusions nom/email/domaine confirmées : {n_alias} fiches concernées", 14),
    ("step", f"— Corrections de coquille (contact/texte) : {n_typo} fiches concernées", 14),
    ("step", f"— Identifiant/mot de passe exclu de la diffusion : {n_secret} fiche (GEODIS)", 14),
    ("step", f"— Signalements à vérifier manuellement (non fusionnés faute de certitude) : {n_flag} fiches", 14),
]

r = 4
for kind, text, height in method_lines:
    c1 = ws4.cell(row=r, column=1, value=text or None)
    if kind == "section":
        c1.font = Font(name=FONT_NAME, size=11, bold=True, color=GRAY_TEXT)
    else:
        c1.font = Font(name=FONT_NAME, size=10, color=GRAY_TEXT)
    c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=(0 if kind == "section" else 1))
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws4.row_dimensions[r].height = height
    r += 1

r += 1
table_start = r
style_header_row(ws4, table_start, ["Entreprise", "Note de vérification (fusion / correction / à vérifier)"], height=20)
r = table_start + 1
for i, c in enumerate(with_notes):
    ws4.cell(row=r, column=1, value=c["entreprise"]).font = body_font_bold
    note_cell = ws4.cell(row=r, column=2, value="\n".join(f"• {n}" for n in c["notes"]))
    note_cell.font = body_font
    note_cell.alignment = top_left
    ws4.cell(row=r, column=1).alignment = top_left
    ws4.cell(row=r, column=1).border = cell_border
    note_cell.border = cell_border
    n_lines = sum(n.count("\n") + 2 for n in c["notes"])
    ws4.row_dimensions[r].height = max(15, min(n_lines, 6) * 13.5)
    if i % 2 == 1:
        ws4.cell(row=r, column=1).fill = band_fill
        note_cell.fill = band_fill
    r += 1
table_end = r - 1
ws4.freeze_panes = f"A{table_start + 1}"
ws4.auto_filter.ref = f"A{table_start}:B{table_end}"
ws4.sheet_view.showGridLines = False

# ===========================================================================
wb["Annuaire Fournisseurs"].sheet_view.tabSelected = True
wb.active = 0
wb.save(str(OUT_PATH))
print(f"Classeur ecrit : {OUT_PATH}")
print(f"  Annuaire Fournisseurs : {len(companies)} lignes ({start_row}-{end_row})")
print(f"  Synthese par secteur : {len(sector_order)} secteurs")
print(f"  Sous-traitants - Procedes : {end_row3d-4} lignes")
print(f"  Verification croisee : {len(with_notes)} fiches avec note")
