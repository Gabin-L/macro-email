"""
Etape 2/3 du pipeline (voir README.md) : construction des fiches
Fournisseur finales (une par cluster) : nom canonique, contacts/emails/
telephones deduplique, secteur d'activite, specificite/competences, type,
localisation, sources, notes de verification.

Usage : python3 build_directory.py (apres parse_sources.py)
Lit fournisseurs/output/_intermediate/records_raw.json, ecrit companies.json
dans le meme dossier.
"""
import json
import re
import unicodedata
from collections import defaultdict
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "output" / "_intermediate"
records = json.loads(OUT.joinpath("records_raw.json").read_text())


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def norm_name(s):
    if not s:
        return ""
    s = strip_accents(str(s)).upper().replace("\xa0", " ")
    s = re.sub(r"[^A-Z0-9&]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------------------
# Alias manuels confirmes lors de la revue croisee (meme entreprise, nom
# orthographie/saisi differemment, pas d'email strictement identique pour
# permettre une fusion automatique). Justification de chacun -> log.
# ---------------------------------------------------------------------------
ALIAS_REASON = {
    "DOLOGRAPHIC": ("HD SIGNALETIQUE",
        "Même domaine mail hd-signaletique.fr (Harmonie et Dylan Hamon) ; "
        "DOLOGRAPHIC semble être l'ancien nom commercial."),
    "FRANS BOHNOMME": ("CHAUSSON",
        "Même domaine mail chausson.fr ; FRANS BOHNOMME semble être un ancien "
        "nom/marque, contact et produit (Tube PVC) identiques."),
    "SONAFI": ("TRANSFLEX",
        "Même contact (MOUEZY Pascal), même téléphone (02 40 86 19 19) et même "
        "domaine mail transflex.fr ; SONAFI est une agence/marque locale de TRANSFLEX "
        "(confirmé par la fiche TRANSFLEX elle-même qui mentionne \"Sonafi\" en produit)."),
    "MICHAUD CHAILLY": ("MICHAUD & CHAILLY",
        "Même domaine mail michaud-chailly.fr ; deux agences (Nantes / Compiègne) "
        "de la même entreprise."),
    "NEWLOK": ("NEW LOC NORD SUR ERDRE",
        "Même domaine mail newloc.fr ; \"NEWLOK\" est une coquille pour \"NEW LOC\" "
        "(agences Ancenis / Nord-sur-Erdre)."),
    "TEKNI LEV": ("TECKNI LEV",
        "Même domaine mail tecknilev.fr et MÊME téléphone (02 40 36 75 02) ; "
        "variante orthographique de TECKNI-LEV."),
}
ALIAS = {norm_name(k): norm_name(v[0]) for k, v in ALIAS_REASON.items()}

# Correction de saisie confirmee (le nom "FRIGENT" n'apparait nulle part
# ailleurs dans les 3 fichiers ; l'email david.prigent@mecaprotec.com et les
# 2 autres occurrences de "PRIGENT David"/"David PRIGENT" confirment la faute).
CONTACT_TYPO_FIXES = [
    (re.compile(r"(?i)\bFRIGENT\b"), "PRIGENT"),
    (re.compile(r"\bBUFFARDThierry\b"), "BUFFARD Thierry"),
]

# Noms canoniques d'affichage preferes (l'alias fusionne peut recevoir un nom
# plus lisible que la 1ere variante rencontree alphabetiquement).
DISPLAY_NAME_OVERRIDE = {
    norm_name("NEW LOC NORD SUR ERDRE"): "NEW LOC",
    norm_name("MECATLANTIQUE"): "MECATLANTIQUE (Meca Atlantique)",
}

# Cas revus et VOLONTAIREMENT NON fusionnes (nom proche / domaine partage)
# -> ajoutes en note sur les fiches concernees plutot qu'en fusion, faute de
# certitude suffisante (voir cluster.py / rapport domaines+telephones+difflib).
MANUAL_FLAGS = {
    norm_name("EMILE MAURIN ACIER"): "Fait probablement partie du groupe Émile Maurin "
        "(cf. MAURIN Fixations et Émile Maurin/ESM, même domaine emile-maurin.fr) mais "
        "contact et spécialité distincts -> fiche séparée, non fusionnée.",
    norm_name("MAURIN FIXATIONS"): "Fait probablement partie du groupe Émile Maurin "
        "(cf. Émile Maurin ACIER et Émile Maurin/ESM, même domaine emile-maurin.fr) mais "
        "contact et spécialité distincts -> fiche séparée, non fusionnée.",
    norm_name("EMILE MAURIN"): "Fait probablement partie du groupe Émile Maurin "
        "(cf. Émile Maurin ACIER et MAURIN Fixations, même domaine emile-maurin.fr) ; "
        "cette fiche correspond à la division ESM (Composants mécaniques) -> fiche séparée.",
    norm_name("DIS ACIER"): "Même domaine mail prolians.eu que PROLIANS VAMA : vérifier "
        "s'il s'agit de la même agence ou d'une agence Prolians distincte avant de fusionner.",
    norm_name("PROLIANS VAMA"): "Même domaine mail prolians.eu que DIS ACIER : vérifier "
        "s'il s'agit de la même agence ou d'une agence Prolians distincte avant de fusionner.",
    norm_name("OREXAD ALBAULT VILETTE"): "Orexad est l'ancien nom de marque de Rubix "
        "(même domaine mail rubix.com que la fiche RUBIX) : vérifier s'il s'agit du même "
        "interlocuteur/agence avant de fusionner.",
    norm_name("RUBIX"): "Voir OREXAD/ALBAULT VILETTE (même domaine rubix.com, ancien nom "
        "de marque Orexad) : vérifier s'il s'agit du même interlocuteur/agence.",
    norm_name("GODET"): "Une des 3 lignes sources utilise un domaine mail différent "
        "(ouest@rgcube.eu au lieu de godet.fr) : vérifier si RG Cube est un distributeur/"
        "partenaire de GODET ou si la ligne est mal étiquetée.",
    norm_name("ACM ATLANTIQUE"): "Nom proche de MECATLANTIQUE (Meca Atlantique) mais "
        "sociétés distinctes (pas d'email/téléphone commun) -> vérifié, non fusionné.",
}

GENERIC_DOMAINS = {
    "gmail.com", "outlook.fr", "outlook.com", "wanadoo.fr", "orange.fr",
    "hotmail.fr", "hotmail.com", "yahoo.fr", "yahoo.com", "free.fr",
    "laposte.net", "sfr.fr", "onmicrosoft.com", "live.fr", "aol.com",
}


def base_key(rec):
    k = norm_name(rec["company_raw"])
    return ALIAS.get(k, k)


parent = {}


def find(x):
    parent.setdefault(x, x)
    root = x
    while parent[root] != root:
        root = parent[root]
    while parent[x] != root:
        parent[x], x = root, parent[x]
    return root


def union(a, b):
    ra, rb = find(a), find(b)
    if ra != rb:
        parent[ra] = rb


for r in records:
    find(base_key(r))

email_to_keys = defaultdict(set)
for r in records:
    for e in r["emails"]:
        email_to_keys[e].add(base_key(r))
for e, keys in email_to_keys.items():
    keys = list(keys)
    for other in keys[1:]:
        union(keys[0], other)

clusters = defaultdict(list)
for r in records:
    clusters[find(base_key(r))].append(r)

print(f"Nombre de fiches fournisseur uniques : {len(clusters)}")

# ---------------------------------------------------------------------------
# Deduplication des contacts (regroupement par ensemble de mots, insensible
# a la casse/accents/ordre ; une variante sous-ensemble d'une autre = meme
# personne, ex "David PRIGENT" == "PRIGENT David").
# ---------------------------------------------------------------------------


def contact_tokens(s):
    s2 = strip_accents(s).upper().replace("\xa0", " ")
    s2 = re.sub(r"[^A-Z ]", " ", s2)
    return frozenset(t for t in s2.split() if len(t) > 1)


def normalize_free_text(s):
    return re.sub(r"\s+", " ", strip_accents(s).lower()).strip(" .;-|")


def collapse_substrings(items):
    """Deduplique une liste de textes : supprime les variantes qui ne sont
    qu'un sous-ensemble (accents/casse pres) d'un autre element deja garde,
    et corrige le doublon "(44) (44)" issu d'une concatenation ville+dept
    deja presente dans la cellule source."""
    cleaned = []
    for it in items:
        it2 = re.sub(r"(\(\d{2}\))\s*\1", r"\1", it)
        it2 = it2.replace("—", "-")
        it2 = re.sub(r"\s+", " ", it2).strip(" .;-|")
        if it2:
            cleaned.append(it2)
    cleaned = sorted(set(cleaned), key=len, reverse=True)
    kept = []
    kept_norm = []
    for it in cleaned:
        n = normalize_free_text(it)
        if any(n in kn for kn in kept_norm):
            continue
        kept.append(it)
        kept_norm.append(n)
    return list(reversed(kept))


def dedup_contacts(raw_list):
    fixed = []
    for c in raw_list:
        for pat, repl in CONTACT_TYPO_FIXES:
            c = pat.sub(repl, c)
        fixed.append(c.replace("\xa0", " ").strip())
    groups = []
    for c in fixed:
        if not c:
            continue
        ts = contact_tokens(c)
        if not ts:
            continue
        placed = False
        for g in groups:
            if ts <= g[0] or g[0] <= ts:
                if len(ts) > len(g[0]):
                    g[0] = ts
                g[1].append(c)
                placed = True
                break
        if not placed:
            groups.append([ts, [c]])
    result = []
    for ts, members in groups:
        best = min(members, key=lambda m: (len(m), m.isupper(), m))
        result.append(best)
    return result


# ---------------------------------------------------------------------------
# Classification secteur d'activite (taxonomie = Specialites du fichier
# Listing, completee par mots-cles pour les fiches issues des autres sources)
# ---------------------------------------------------------------------------
CANON_SECTOR = {
    "ACIER ALU INOX": "Acier - Alu - Inox",
    "DECOUPE LASER": "Decoupe laser",
    "CHAUDRONNERIE SERRURIE": "Chaudronnerie / Serrurerie",
    "USINEUR": "Usinage",
    "TRAITEMENT DE SURFACE": "Traitement de surface",
    "MATIERE PLASTIQUE": "Matiere plastique",
    "IMPRESSION": "Impression",
    "VISSERIE ACCASTILLAGE": "Visserie / Accastillage",
    "LEVAGE ENGINS DE LOCATION": "Levage, engins de location",
    "QUINCAILLERIE": "Quincaillerie",
    "BOIS": "Bois",
    "ACCESSOIRE LEVAGE": "Accessoires de levage",
    "BE ASSISTANCE TECHNIQUE": "BE / Assistance technique",
    "POMPES": "Pompes",
    "METAUX D APPORT DE SOUDAGE": "Metaux d'apport de soudage",
    "TRAITEMENT": "Traitement de surface",
    "RACCORDS FLEXIBLES": "Raccords / Flexibles",
    "VANNE ET ACCESOIRS": "Robinetterie / Vannes",
    "ELEC AUTOMATISME": "Elec / Automatisme",
    "GEOMETRE TOPOGRAPHE": "Geometre / Topographe",
    "TRANSPORT": "Transport / Logistique",
}

KEYWORD_SECTORS = [
    ("robinetterie", "Robinetterie / Vannes"),
    ("vanne", "Robinetterie / Vannes"),
    ("flexible", "Raccords / Flexibles"),
    ("raccord", "Raccords / Flexibles"),
    ("stauff", "Raccords / Flexibles"),
    ("calorifuge", "Calorifuge / Isolation"),
    ("isolation", "Calorifuge / Isolation"),
    ("peinture", "Traitement de surface"),
    ("thermolaqu", "Traitement de surface"),
    ("galvanis", "Traitement de surface"),
    ("zingu", "Traitement de surface"),
    ("zingage", "Traitement de surface"),
    ("passivation", "Traitement de surface"),
    ("degraissage", "Traitement de surface"),
    ("air comprime", "Air comprime / Pneumatique"),
    ("air industriel", "Air comprime / Pneumatique"),
    ("pneumatique", "Air comprime / Pneumatique"),
    ("air respirable", "Air comprime / Pneumatique"),
    ("nacelle", "Levage, engins de location"),
    ("grutage", "Levage, engins de location"),
    ("grue mobile", "Levage, engins de location"),
    ("echelle", "Levage, engins de location"),
    ("transport", "Transport / Logistique"),
    ("affretement", "Transport / Logistique"),
    ("fret", "Transport / Logistique"),
    ("pompe", "Pompes"),
    ("decoupe laser", "Decoupe laser"),
    ("laser", "Decoupe laser"),
    ("pliage", "Chaudronnerie / Serrurerie"),
    ("usinage", "Usinage"),
    ("decolletage", "Usinage"),
    ("cintrage", "Cintrage / Faconnage tube"),
    ("roulage", "Cintrage / Faconnage tube"),
    ("emboutissage", "Emboutissage"),
    ("poinconnage", "Emboutissage"),
    ("soudure", "Metaux d'apport de soudage"),
    ("soudage", "Metaux d'apport de soudage"),
    ("metal d apport", "Metaux d'apport de soudage"),
    ("mecano soudure", "Chaudronnerie / Serrurerie"),
    ("chaudronnerie", "Chaudronnerie / Serrurerie"),
    ("metallerie", "Chaudronnerie / Serrurerie"),
    ("charpente", "Chaudronnerie / Serrurerie"),
    ("tuyauterie", "Tuyauterie industrielle"),
    ("instrumentation", "Instrumentation / Regulation"),
    ("regulation", "Instrumentation / Regulation"),
    ("adoucisseur", "Traitement de l'eau"),
    ("joint", "Joints d'etancheite"),
    ("cable", "Accessoires de levage"),
    ("chaine", "Accessoires de levage"),
    ("poulie", "Accessoires de levage"),
    ("elingue", "Accessoires de levage"),
    ("cryo", "Cryogenie / Fluides cryogeniques"),
    ("gaz", "Gaz industriels / Fluides"),
    ("electricite", "Elec / Automatisme"),
    ("automatisme", "Elec / Automatisme"),
    ("mano", "Elec / Automatisme"),
    ("outillage", "Outillage industriel"),
    ("supportage", "Supportage tuyauterie"),
    ("ressuage", "Controle non destructif (CND)"),
    ("cnd", "Controle non destructif (CND)"),
    ("topograph", "Geometre / Topographe"),
    ("carto", "Geometre / Topographe"),
    ("emballage", "Emballage"),
    ("caisse en bois", "Bois"),
    ("signaletique", "Signaletique / Marquage"),
    ("etiquette", "Signaletique / Marquage"),
    ("carottage", "Genie civil / Carottage"),
    ("fournitures industrielles", "Quincaillerie"),
    ("boulonnerie", "Visserie / Accastillage"),
    ("visserie", "Visserie / Accastillage"),
    ("fixation", "Visserie / Accastillage"),
    ("inox", "Acier - Alu - Inox"),
    ("tube", "Acier - Alu - Inox"),
    ("acier", "Acier - Alu - Inox"),
    ("pvc", "Matiere plastique"),
    ("plastique", "Matiere plastique"),
    ("echangeur", "Pompes"),
    ("double bague", "Raccords / Flexibles"),
    ("fitok", "Raccords / Flexibles"),
    ("graco", "Raccords / Flexibles"),
    ("vapeur", "Robinetterie / Vannes"),
    ("cuivre", "Acier - Alu - Inox"),
    ("quincaillerie", "Quincaillerie"),
    ("echelle", "Levage, engins de location"),
]

# Corrections de coquilles source reperees pendant la classification (le mot
# ne matchait aucun mot-cle a cause de la faute de frappe) -> appliquees au
# texte affiche ET au texte utilise pour la classification.
TEXT_TYPO_FIXES = [
    (re.compile(r"(?i)\bRobinetterrie\b"), "Robinetterie"),
]

# Marques reconnues sans texte produit exploitable dans les sources : classees
# par connaissance metier (marques industrielles connues), pas par mot-cle
# trouve dans les fichiers -> notee explicitement pour tracabilite.
COMPANY_SECTOR_OVERRIDE = {
    "AIR LIQUIDE": ("Gaz industriels / Fluides",
        "Secteur déduit du nom (Air Liquide, gaz industriels) : aucune description produit "
        "dans les sources."),
    "DONALDSON": ("Filtration industrielle",
        "Secteur déduit de la marque (Donaldson, filtration air/huile/hydraulique) : aucune "
        "description produit dans les sources."),
    "MUPRO": ("Supportage tuyauterie",
        "Secteur déduit de la marque (MUPRO, colliers et systèmes de supportage) : aucune "
        "description produit dans les sources -> à confirmer."),
    "STAUBLI": ("Raccords / Flexibles",
        "Secteur déduit de la marque (Staubli, raccords rapides) : aucune description produit "
        "dans les sources -> à confirmer."),
    "TRANSFLEX": ("Raccords / Flexibles",
        "Secteur déduit du nom (Transflex) et du voisinage (flexibles/transmissions) : aucune "
        "description produit exploitable dans les sources -> à confirmer auprès du fournisseur."),
}


def apply_typo_fixes(text):
    for pat, repl in TEXT_TYPO_FIXES:
        text = pat.sub(repl, text)
    return text


def classify_sectors(company_records, extra_text=""):
    sectors = set()
    text_parts = []
    for r in company_records:
        if r["sector_raw"]:
            k = norm_name(r["sector_raw"]).replace("  ", " ")
            k2 = re.sub(r"\s+", " ", k).strip()
            if k2 in CANON_SECTOR:
                sectors.add(CANON_SECTOR[k2])
            elif r["sector_raw"].strip():
                sectors.add(apply_typo_fixes(r["sector_raw"].strip()).capitalize())
        text_parts.extend(r["produits"])
        if r["extra_notes"]:
            text_parts.append(r["extra_notes"])
    text_parts.append(extra_text)
    blob = strip_accents(" ; ".join(text_parts)).lower()
    blob = apply_typo_fixes(blob).lower()
    blob = blob.replace("'", " ").replace("’", " ")
    for kw, label in KEYWORD_SECTORS:
        if kw in blob:
            sectors.add(label)
    if not sectors:
        sectors.add("Non categorise - a verifier")
    return sectors


def classify_type(company_records):
    hints = [r["type_hint"] for r in company_records if r["type_hint"]]
    joined = " ".join(hints).lower()
    if any(r["source"] == "Fusion_SousTraitantsDerval" for r in company_records):
        return "Sous-traitant industriel"
    if "sous-traitant" in joined:
        return "Sous-traitant industriel"
    if "transport" in joined or any("Transport" in s for r in company_records for s in ([r["sector_raw"]] if r["sector_raw"] else [])):
        pass
    if "prestation" in joined and "fourniture" not in joined:
        return "Prestataire de service"
    return "Fournisseur"


companies = []
corrections_log = []

def alnum(s):
    return re.sub(r"[^a-z0-9]", "", strip_accents(s).lower())


for root, recs in clusters.items():
    company_names_seen = [r["company_raw"] for r in recs]
    display = DISPLAY_NAME_OVERRIDE.get(root)
    if not display:
        counts = defaultdict(int)
        for n in company_names_seen:
            counts[n.strip()] += 1
        domain_counts = defaultdict(int)
        for r in recs:
            for e in r["emails"]:
                domain_counts[e.split("@")[-1].lower().split(".")[0]] += 1
        display_candidates = None
        if domain_counts:
            best_domain = max(domain_counts.items(), key=lambda kv: kv[1])[0]
            display_candidates = [n for n in counts if alnum(n) == best_domain]
        if display_candidates:
            display = max(display_candidates, key=lambda n: (counts[n], len(n)))
        else:
            display = max(counts.items(), key=lambda kv: (kv[1], len(kv[0])))[0]
        display = display.strip()

    all_contacts_raw = [c for r in recs for c in r["contacts"]]
    contacts = dedup_contacts(all_contacts_raw)

    emails = sorted({e.lower() for r in recs for e in r["emails"]})

    phones_set = {p for r in recs for p in r["phones"]}
    phones = sorted(phones_set)

    sectors = classify_sectors(recs, extra_text=display)
    override_note = None
    if display.upper() in COMPANY_SECTOR_OVERRIDE:
        ov_sector, ov_note = COMPANY_SECTOR_OVERRIDE[display.upper()]
        if list(sectors) == ["Non categorise - a verifier"]:
            sectors = {ov_sector}
        else:
            sectors.add(ov_sector)
        override_note = ov_note

    produits_raw_all = []
    for r in recs:
        for p in r["produits"]:
            p = apply_typo_fixes(p)
            if p and p not in produits_raw_all:
                produits_raw_all.append(p)
    produits_all = collapse_substrings(produits_raw_all)
    extra_notes_all = [r["extra_notes"] for r in recs if r["extra_notes"]]

    localities = collapse_substrings([r["locality"] for r in recs if r["locality"]])
    ctype = classify_type(recs)

    sources = sorted({r["source"] for r in recs})
    row_refs = [f"{r['source']}:{r['row_ref']}" for r in recs]

    notes = []
    if override_note:
        notes.append(override_note)
    if root in MANUAL_FLAGS:
        notes.append(MANUAL_FLAGS[root])
    variant_names = sorted({n.strip() for n in company_names_seen if n.strip().upper() != display.upper()})
    for vn in variant_names:
        vn_key = norm_name(vn)
        if vn_key in ALIAS_REASON:
            notes.append(f"Fusionné avec la variante '{vn}' : {ALIAS_REASON[vn_key][1]}")
        elif vn.upper() != display.upper():
            notes.append(f"Variante de nom rencontrée dans les sources : '{vn}'.")
    if any(r["secret_redacted"] for r in recs):
        notes.append("ATTENTION : une ligne source contenait un identifiant/mot de passe interne "
                      "(portail transporteur) mêlé aux contacts -> exclu de cet annuaire, à ne pas diffuser.")
    if any("FRIGENT" in c.upper() for r in recs for c in r["contacts"]):
        notes.append("Correction : le contact était orthographié 'FRIGENT David' dans Contacts Anthony / "
                      "Fusion (coquille) ; corrigé en 'PRIGENT David' (confirmé par 2 occurrences concordantes "
                      "dans Listing_Fournisseur et par l'email david.prigent@mecaprotec.com).")

    companies.append({
        "cluster_key": root,
        "entreprise": display,
        "contacts": contacts,
        "emails": emails,
        "phones": phones,
        "phones_fmt": [" ".join(p[i:i+2] for i in range(0, 10, 2)) for p in phones],
        "secteurs": sorted(sectors),
        "specificite": produits_all,
        "extra_notes": extra_notes_all,
        "type": ctype,
        "localisation": " | ".join(localities),
        "sources": sources,
        "row_refs": row_refs,
        "notes": notes,
    })

companies.sort(key=lambda c: strip_accents(c["entreprise"]).upper())

OUT.joinpath("companies.json").write_text(json.dumps(companies, ensure_ascii=False, indent=1))

print(f"Total fiches : {len(companies)}")
uncategorized = [c["entreprise"] for c in companies if "Non categorise" in c["secteurs"]]
print(f"Non categorises ({len(uncategorized)}): {uncategorized}")
no_email = [c["entreprise"] for c in companies if not c["emails"]]
print(f"Sans email ({len(no_email)}): {no_email}")
no_phone = [c["entreprise"] for c in companies if not c["phones"]]
print(f"Sans telephone ({len(no_phone)}): {no_phone}")
no_contact = [c["entreprise"] for c in companies if not c["contacts"]]
print(f"Sans nom de contact ({len(no_contact)}): {no_contact}")
