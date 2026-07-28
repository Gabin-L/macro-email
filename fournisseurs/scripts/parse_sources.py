"""
Etape 1/3 du pipeline (voir README.md) : parsing brut des 4 tables sources
vers une liste de "SourceRow" normalisees, sans encore regrouper/
dedupliquer (etape 2 : build_directory.py).

Usage :
    python3 parse_sources.py [listing.xlsx] [contacts.xlsx] [fusion.xlsx]

Sans argument, cherche les 3 fichiers sous fournisseurs/input/ (a y copier
depuis vos exports). Ecrit fournisseurs/output/_intermediate/records_raw.json.
"""
import json
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
INPUT = ROOT / "input"
OUT = ROOT / "output" / "_intermediate"
OUT.mkdir(parents=True, exist_ok=True)

LISTING = Path(sys.argv[1]) if len(sys.argv) > 1 else INPUT / "Listing_Fournisseur__Sous_traitant.xlsx"
CONTACTS = Path(sys.argv[2]) if len(sys.argv) > 2 else INPUT / "Contacts_fournisseurs_Anthony.xlsx"
FUSION = Path(sys.argv[3]) if len(sys.argv) > 3 else INPUT / "Fournisseurs_Fusion.xlsx"

for _f in (LISTING, CONTACTS, FUSION):
    if not _f.exists():
        sys.exit(f"Fichier introuvable : {_f}\n"
                  f"Copiez les 3 fichiers source dans {INPUT} (ou passez leurs chemins en argument).")

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+33|0033)?[\s.\-]?\(?0?\)?[\s.\-]?[1-9](?:[\s.\-]?\d{2}){4}")
SECRET_RE = re.compile(r"(?i)\bmdp\b|\bmot de passe\b|\bpassword\b|^id\s*:")


def v(ws, r, c):
    val = ws.cell(row=r, column=c).value
    if val is None:
        return ""
    return str(val).strip()


def extract_emails(raw):
    if not raw:
        return []
    out = []
    for m in EMAIL_RE.finditer(str(raw)):
        e = m.group(0).rstrip(".,;>").lower()
        out.append(e)
    seen = set()
    res = []
    for e in out:
        if e not in seen:
            seen.add(e)
            res.append(e)
    return res


def extract_name_before_email(raw):
    if not raw:
        return None
    raw = str(raw)
    m = re.match(r"^\s*([^<>@]+?)\s*<", raw)
    if m:
        cand = m.group(1).strip(" -\t")
        if cand and "@" not in cand and len(cand) > 1:
            return cand
    return None


PHONE_TOKEN_RE = re.compile(r"\+?\d[\d\s.\-]{6,}\d")


def extract_phones(raw):
    # Un "token" telephone est une plage contigue de chiffres/espaces/points/
    # tirets : une lettre, une virgule, un "/" ou un ":" suivi de texte
    # delimite naturellement deux numeros distincts dans la meme cellule
    # (ex "Phone: +333... ,Mobile: +336..." ou ".../...`). On neutralise
    # d'abord la convention francaise "(0)" (a ignorer, pas un chiffre reel).
    if not raw:
        return []
    text = str(raw).replace("(0)", " ")
    tokens = PHONE_TOKEN_RE.findall(text)
    if not tokens:
        # repli : cellule a un seul numero mis en forme de facon inhabituelle
        # (ex virgules utilisees comme separateurs de paires : "02,23,35,44,80")
        digits_all = re.sub(r"\D", "", text)
        if 9 <= len(digits_all) <= 13:
            tokens = [digits_all]
    out = []
    for tok in tokens:
        digits = re.sub(r"\D", "", tok)
        if not (9 <= len(digits) <= 14):
            continue
        digits = "0" + digits[-9:]
        out.append(digits)
    seen = set()
    res = []
    for d in out:
        if d not in seen:
            seen.add(d)
            res.append(d)
    return res


def fmt_phone(digits):
    return " ".join(digits[i:i + 2] for i in range(0, 10, 2))


def is_secret(*vals):
    for val in vals:
        if val and SECRET_RE.search(str(val)):
            return True
    return False


def split_respecting_parens(text, sep):
    # Ne coupe pas sur `sep` s'il se trouve a l'interieur de parentheses
    # (ex "Aude MALEVIALLE (DDP/Cde)" est UN seul contact, pas deux).
    parts = []
    depth = 0
    current = []
    for ch in text:
        if ch == "(":
            depth += 1
            current.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            current.append(ch)
        elif ch == sep and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(ch)
    parts.append("".join(current))
    return parts


def split_multi(raw, seps=(";", ",", "/", "\n")):
    if not raw:
        return []
    parts = [str(raw)]
    for sep in seps:
        new_parts = []
        for p in parts:
            new_parts.extend(split_respecting_parens(p, sep))
        parts = new_parts
    return [p.strip() for p in parts if p.strip()]


records = []


def add_record(source, sheet, row_ref, company_raw, contact_raw, email_raw, phone_raw,
                produits_raw, sector_raw="", extra_notes="", type_hint="", locality=""):
    if not company_raw or not str(company_raw).strip():
        return
    emails = []
    for chunk in split_multi(email_raw, seps=(",", "/", "\n")):
        emails.extend(extract_emails(chunk))
    if not emails and email_raw:
        emails.extend(extract_emails(email_raw))

    role_note = ""
    if not emails and email_raw and "@" not in str(email_raw) and len(str(email_raw)) < 40:
        # La colonne Email contient en fait un intitule de poste/role
        # (erreur de saisie source) : on le rattache au contact au lieu
        # de le perdre silencieusement.
        role_note = str(email_raw).strip()

    contacts = []
    name_from_email = extract_name_before_email(email_raw)
    if name_from_email:
        contacts.append(name_from_email)
    if contact_raw:
        for c in split_multi(contact_raw, seps=(",", "/", "\n")):
            c_clean = extract_name_before_email(c) or c
            if c_clean and "@" not in c_clean:
                if role_note:
                    c_clean = f"{c_clean} ({role_note})"
                contacts.append(c_clean)
    elif role_note:
        contacts.append(f"({role_note})")

    phones = extract_phones(phone_raw)

    secret = is_secret(contact_raw, email_raw, phone_raw)

    rec = {
        "source": source,
        "sheet": sheet,
        "row_ref": row_ref,
        "company_raw": str(company_raw).strip(),
        "contacts": contacts,
        "emails": emails,
        "phones": phones,
        "produits": [p for p in split_multi(produits_raw, seps=(";", "\n")) if p],
        "sector_raw": str(sector_raw).strip() if sector_raw else "",
        "extra_notes": str(extra_notes).strip() if extra_notes else "",
        "type_hint": type_hint,
        "locality": locality,
        "secret_redacted": secret,
        "raw_contact": contact_raw,
        "raw_email": email_raw,
        "raw_phone": phone_raw,
    }
    if secret:
        rec["contacts"] = []
        rec["emails"] = []
        rec["phones"] = []
    records.append(rec)


# ---------------------------------------------------------------------------
# Source A: Listing_Fournisseur__Sous_traitant.xlsx / Feuil2
# ---------------------------------------------------------------------------
wb = openpyxl.load_workbook(LISTING, data_only=True)
ws = wb["Feuil2"]
for r in range(3, ws.max_row + 1):
    fournisseur = v(ws, r, 3)
    if not fournisseur:
        continue
    specialite = v(ws, r, 2)
    prestation = v(ws, r, 4)
    email = v(ws, r, 5)
    contact = v(ws, r, 6)
    tel = v(ws, r, 7)
    descr = v(ws, r, 8)
    site = v(ws, r, 9)
    groupe_artis = v(ws, r, 14)
    commentaire = v(ws, r, 15)
    notes = []
    if site:
        notes.append(f"Site web: {site}")
    if groupe_artis:
        notes.append(f"Groupe Artis: {groupe_artis}")
    if commentaire:
        notes.append(commentaire)
    add_record(
        source="Listing_Fournisseur",
        sheet="Feuil2",
        row_ref=f"Feuil2!R{r}",
        company_raw=fournisseur,
        contact_raw=contact,
        email_raw=email,
        phone_raw=tel,
        produits_raw=" ; ".join(p for p in [prestation, descr] if p),
        sector_raw=specialite,
        extra_notes=" | ".join(notes),
        type_hint=prestation,
    )

# ---------------------------------------------------------------------------
# Source B: Contacts_fournisseurs_Anthony.xlsx / Feuil1  (blocs multi-lignes)
# ---------------------------------------------------------------------------
wb = openpyxl.load_workbook(CONTACTS, data_only=True)
ws = wb["Feuil1"]
current_company = None
block_idx = 0
for r in range(7, ws.max_row + 1):
    a = v(ws, r, 1)
    c = v(ws, r, 3)
    e = v(ws, r, 5)
    g = v(ws, r, 7)
    i = v(ws, r, 9)
    if a:
        current_company = a
        block_idx += 1
    if not current_company:
        continue
    if c or e or g or i:
        add_record(
            source="Contacts_Anthony",
            sheet="Feuil1",
            row_ref=f"Feuil1!R{r}",
            company_raw=current_company,
            contact_raw=c,
            email_raw=e,
            phone_raw=g,
            produits_raw=i,
        )

# ---------------------------------------------------------------------------
# Source C: Fournisseurs_Fusion.xlsx / Sous-traitants Derval (matrice procedes)
# ---------------------------------------------------------------------------
wb = openpyxl.load_workbook(FUSION, data_only=True)
ws = wb["Sous-traitants Derval"]
PROC_COLS = {6: "Decoupe laser", 7: "Pliage", 8: "Usinage", 9: "Cintrage", 10: "Emboutissage"}
for r in range(5, ws.max_row + 1):
    n = v(ws, r, 1)
    if not n or not n.isdigit():
        continue
    raison_sociale = v(ws, r, 2)
    ville = v(ws, r, 3)
    dept = v(ws, r, 4)
    distance = v(ws, r, 5)
    metallerie = v(ws, r, 11)
    certif = v(ws, r, 12)
    procedes = [label for col, label in PROC_COLS.items() if v(ws, r, col) == "X"]
    produits = procedes + ([metallerie] if metallerie else [])
    ville_disp = ville if re.search(re.escape(f"({dept})"), ville) else f"{ville} ({dept})"
    locality = f"{ville_disp} - {distance}".strip()
    add_record(
        source="Fusion_SousTraitantsDerval",
        sheet="Sous-traitants Derval",
        row_ref=f"SousTraitantsDerval!R{r}",
        company_raw=raison_sociale,
        contact_raw="",
        email_raw="",
        phone_raw="",
        produits_raw=" ; ".join(produits),
        sector_raw="Sous-traitance industrielle (metallerie/soudure)",
        extra_notes=certif,
        type_hint="Sous-traitant",
        locality=locality,
    )

# ---------------------------------------------------------------------------
# Source D: Fournisseurs_Fusion.xlsx / Annuaire Fournisseurs (deja fusionne)
# ---------------------------------------------------------------------------
ws = wb["Annuaire Fournisseurs"]
current_company = None
for r in range(5, ws.max_row + 1):
    a = v(ws, r, 1)
    contact = v(ws, r, 2)
    email = v(ws, r, 3)
    tel = v(ws, r, 4)
    produits = v(ws, r, 5)
    type_ = v(ws, r, 6)
    if a:
        current_company = a
    if not current_company:
        continue
    if contact or email or tel or produits:
        is_derval = "Derval" in type_
        add_record(
            source="Fusion_Annuaire",
            sheet="Annuaire Fournisseurs",
            row_ref=f"AnnuaireFournisseurs!R{r}",
            company_raw=current_company,
            contact_raw="" if is_derval else contact,
            email_raw=email,
            phone_raw=tel,
            produits_raw=produits,
            type_hint=type_,
            locality=contact if is_derval else "",
        )

OUT.joinpath("records_raw.json").write_text(json.dumps(records, ensure_ascii=False, indent=1))
print(f"Total records parsed: {len(records)}")
from collections import Counter
print(Counter(r["source"] for r in records))
print(f"Secrets redacted: {sum(1 for r in records if r['secret_redacted'])}")
for r in records:
    if r["secret_redacted"]:
        print("  REDACTED:", r["source"], r["row_ref"], r["company_raw"], r["raw_contact"], r["raw_email"], r["raw_phone"])
