#!/usr/bin/env python3
"""
FURETEUR DE CONTRATS PUBLICS
============================
Trouve les contrats attribués à la suite d'appels d'offres publics et sort, pour chacun :
donneur d'ouvrage, adjudicataire (gagnant), valeur, dates de début/fin, contact du décideur.

Catégories par défaut :
  - nettoyage      : conciergerie / entretien ménager / janitorial   -> Alberta
  - soudure        : soudure / welding (services et équipements)    -> Alberta
  - centres_appels : centres d'appels / de contact (EN, FR, bilingue) -> tout le Canada
  - prise_rdv      : prise de rendez-vous / appointment setting          -> tout le Canada
  - cours_francais : cours de français / FSL / francisation              -> tout le Canada
  - tef_tcf        : préparation TEF Canada / TCF Canada                 -> tout le Canada

Onglet « Demandes actives » : appels d'offres publics ouverts + demandes privées récentes
(Freelancer.com, Reddit, flux RSS / Google Alertes listés dans flux_rss.txt).

Sources (toutes publiques, sans clé d'API) :
  1. CanadaBuys – avis d'attribution (fédéral)          : gagnant, valeur, dates, contact acheteur
  2. CanadaBuys – historique des contrats (fédéral)     : idem, inclut les modifications
  3. Divulgation proactive des contrats > 10 000 $      : gagnant, valeur, date de fin, acheteur
  4. CanadaBuys – avis d'appel d'offres "AB-..."        : avis de l'Alberta Purchasing Connection
     (APC) repris par CanadaBuys -> contact du décideur ; puis interrogation de l'APC pour
     l'attribution (gagnant, montant) quand l'APC répond.
  5. Alberta – contrats de service sans appel d'offres (sole-source), à titre de complément
  6. Nouvelle-Écosse – appels d'offres attribués (centres d'appels)
  7. Québec – SEAO (format OCDS) (centres d'appels)

Fonctionnement 24/7 : voir LISEZMOI.md (GitHub Actions, courriel des 10 meilleures offres chaque heure).

Utilisation :
  pip install pandas requests openpyxl
  python fureteur.py                         # toutes les catégories, toutes les sources
  python fureteur.py -c soudure nettoyage    # seulement certaines catégories
  python fureteur.py --depuis 2021-01-01     # contrats se terminant après cette date
  python fureteur.py --sans seao proactive   # désactiver des sources lentes
  python fureteur.py --seao-mois 24          # nb de mois SEAO à télécharger (défaut 12)

Les fichiers téléchargés sont gardés dans ./cache_fureteur (supprime-le pour rafraîchir).
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import time
import unicodedata
import warnings
from pathlib import Path

import pandas as pd

try:
    import requests
except ImportError:  # pragma: no cover
    requests = None

# ----------------------------------------------------------------------------
# 1. CONFIGURATION DES CATÉGORIES (modifiable)
# ----------------------------------------------------------------------------
# scope : "AB" = Alberta seulement ; "CA" = tout le Canada
CATEGORIES = {
    "nettoyage": {
        "label": "Nettoyage / conciergerie",
        "scope": "AB",
        "keywords": [
            r"janitor", r"custodial", r"cleaning services?", r"cleaning contract",
            r"office cleaning", r"building cleaning", r"commercial cleaning",
            r"housekeeping", r"\bcleaning\b", r"nettoyage", r"entretien menager",
            r"conciergerie", r"concierge services?",
        ],
        "exclude": [
            r"cleaning (supplies|products|chemicals|equipment)", r"produits? (de )?nettoyage",
            r"janitorial (products|supplies|paper|equipment)", r"paper products",
            r"custodial (supplies|products|equipment)",
            r"dry cleaning", r"pipeline cleaning", r"sewer", r"\bpigging\b",
        ],
        "unspsc_prefixes": ["7611"],  # 7611 = Cleaning and janitorial services
    },
    "soudure": {
        "label": "Soudure / welding",
        "scope": "AB",
        "keywords": [
            r"\bweld", r"\bsoudure", r"\bsoudage", r"\bsoudeur", r"\bbrazing",
            r"\bfabrication (and|&) welding",
        ],
        "exclude": [],
        "unspsc_prefixes": ["2327"],  # 2327 = welding/soldering/brazing machinery & accessories
    },
    "centres_appels": {
        "label": "Centres d'appels",
        "scope": "CA",
        "keywords": [
            r"call cent(re|er)s?", r"contact cent(re|er)s?", r"centres? d.appels?",
            r"centres? de contact", r"answering services?", r"telephone answering",
            r"service de reponse telephonique", r"inbound call", r"outbound call",
            r"telephone (support|enquiry|inquiry) services?", r"telemarketing",
            r"teleservice",
        ],
        "exclude": [],
        "unspsc_prefixes": [],
        "search": ['"call center"', '"call centre"', '"contact center"', '"answering service"',
                   '"customer support agent"', '"centre d\'appels"'],
        "subreddits": ["smallbusinesscanada", "smallbusiness", "Entrepreneur", "alberta",
                       "Edmonton", "Calgary", "quebec", "montreal", "ottawa", "toronto"],
    },
    "prise_rdv": {
        "label": "Prise de rendez-vous",
        "scope": "CA",
        "keywords": [
            r"appointment (booking|scheduling|setting|setter)s?", r"appointment setters?",
            r"prise de rendez.vous", r"\bbooking agents?", r"scheduling (services?|assistant)",
            r"virtual receptionist", r"receptionniste virtuel", r"lead (booking|setting)",
            r"book(ing)? (sales )?(meetings|appointments|calls)",
        ],
        "exclude": [r"medical appointment for me", r"passport appointment"],
        "unspsc_prefixes": [],
        "search": ['"appointment setter"', '"appointment setting"', '"virtual receptionist"',
                   '"appointment booking"', '"prise de rendez-vous"'],
        "subreddits": ["smallbusinesscanada", "smallbusiness", "Entrepreneur", "alberta",
                       "Edmonton", "Calgary", "realtors", "PersonalFinanceCanada"],
    },
    "cours_francais": {
        "label": "Cours de français",
        "scope": "CA",
        "keywords": [
            r"french (language )?(training|courses?|class(es)?|lessons?|tutor(ing)?|teachers?|"
            r"instruction|instructor|coach(ing)?)", r"cours de francais",
            r"formation linguistique", r"french as a second language", r"\bfsl\b",
            r"(second |official )?languages? training", r"second (official )?language",
            r"langue seconde", r"\bu099d\b",
            r"francisation", r"francais langue seconde", r"tuteur de francais",
            r"(learn|learning|improve) (my )?french", r"apprendre le francais",
        ],
        "exclude": [],
        "unspsc_prefixes": [],
        "search": ['"french tutor"', '"french teacher"', '"french lessons"', '"french classes"',
                   '"cours de français"', '"learn french"'],
        "subreddits": ["learnfrench", "French", "alberta", "Edmonton", "Calgary",
                       "ImmigrationCanada", "canadaexpressentry", "ottawa", "toronto",
                       "vancouver", "ontario"],
    },
    "tef_tcf": {
        "label": "Préparation TEF / TCF Canada",
        "scope": "CA",
        "keywords": [
            r"\btef\b", r"\btcf\b", r"test d.evaluation de francais",
            r"test de connaissance du francais", r"french (language )?test prep",
            r"\bnclc\b",
        ],
        "exclude": [],
        "unspsc_prefixes": [],
        "search": ['"TEF Canada"', '"TCF Canada"', 'TEF tutor', 'TCF tutor', '"TEF preparation"',
                   '"TCF preparation"'],
        "subreddits": ["canadaexpressentry", "ImmigrationCanada", "learnfrench", "French",
                       "CanadaImmigrants", "alberta", "Edmonton", "Calgary"],
    },
}

# Termes de recherche / communautés pour les catégories qui n'en ont pas encore
CATEGORIES["nettoyage"].update({
    "search": ['"cleaning service"', 'cleaner', 'janitorial', '"commercial cleaning"',
               '"office cleaning"', '"move out cleaning"', 'ménage'],
    "subreddits": ["alberta", "Edmonton", "Calgary", "RedDeer", "Lethbridge", "FortMcMurray",
                   "GrandePrairie", "StAlbert", "Airdrie", "Okotoks"],
})
CATEGORIES["soudure"].update({
    "search": ['welder', 'welding', '"mobile welding"', 'fabrication', 'soudeur'],
    "subreddits": ["alberta", "Edmonton", "Calgary", "RedDeer", "Lethbridge", "FortMcMurray",
                   "GrandePrairie", "Welding", "farming", "StAlbert"],
})

# Une publication privée n'est retenue que si elle exprime une demande (cherche, besoin, etc.)
# Nettoyage commercial et industriel dans la région de Calgary
VILLES = ["Calgary", "Airdrie", "Okotoks", "Banff", "Canmore", "Strathmore"]
VILLES_RE = re.compile(r"\b(" + "|".join(VILLES) + r")\b", re.I)
# Codes postaux (3 premiers caractères) de ces villes, pour les données sans lieu de livraison
VILLES_POSTAL = {"T2": "Calgary", "T3": "Calgary", "T4B": "Airdrie", "T1S": "Okotoks",
                 "T1L": "Banff", "T1W": "Canmore", "T1P": "Strathmore"}
CATEGORIES["nettoyage_calgary"] = {
    "label": "Nettoyage commercial et industriel – Calgary et environs",
    "scope": "VILLES",
    "keywords": CATEGORIES["nettoyage"]["keywords"] + [
        r"caretak", r"industrial cleaning", r"facility cleaning", r"pressure washing",
        r"power washing", r"window (cleaning|washing)", r"carpet cleaning", r"floor (care|cleaning)",
        r"post.construction clean", r"duct cleaning", r"hydro.?vac", r"sanitation services",
        r"nettoyage industriel", r"entretien des (immeubles|batiments|locaux)",
    ],
    "exclude": CATEGORIES["nettoyage"]["exclude"] + [r"street sweeping equipment"],
    "unspsc_prefixes": ["7611", "7612"],
    "search": ['"commercial cleaning"', 'janitorial', '"office cleaning"', '"industrial cleaning"',
               '"cleaning company"', '"cleaning service"'],
    "subreddits": ["Calgary", "Airdrie", "Okotoks", "Banff", "Canmore", "alberta"],
}
for _w in (r"caretak", r"facility cleaning"):
    CATEGORIES["nettoyage"]["keywords"].append(_w)


def city_text(df: pd.DataFrame) -> pd.Series:
    """Texte des colonnes qui décrivent un lieu (ville, adresse, région, organisme, titre)."""
    keys = ("city", "ville", "address", "adresse", "region", "entity", "entite", "title", "titre",
            "organization", "organisation")
    cols = [c for c in df.columns if any(k in ncol(c) for k in keys)]
    if not cols:
        return pd.Series("", index=df.index)
    return df[cols].fillna("").astype(str).agg(" ".join, axis=1)


def ville_of(text) -> str:
    m = VILLES_RE.search(str(text or ""))
    return m.group(1).capitalize() if m else ""


def postal_ville(code) -> str:
    c = re.sub(r"\s", "", str(code or "")).upper()
    for pre in sorted(VILLES_POSTAL, key=len, reverse=True):
        if c.startswith(pre):
            return VILLES_POSTAL[pre]
    return ""


# Projets de développement logiciel ou d'audio : ce ne sont pas des demandes de SERVICE
DEV_EXCLUDE = [
    r"\b(app|apps|application|website|web ?site|landing page|saas|software|bot|chatbot|"
    r"plugin|platform|api|wordpress|shopify|crm|dashboard|ui|ux)\b.{0,40}"
    r"\b(develop\w*|build\w*|design\w*|creat\w*|integrat\w*|review)\b",
    r"\b(develop\w*|build|building|design|create|creating|integrat\w*)\b.{0,40}"
    r"\b(app|apps|application|website|web ?site|saas|software|bot|chatbot|platform|system|tool)\b",
    r"google ads|facebook ads|\bseo\b|voice.?over|audio data|dialogue recording|transcription",
    r"\btranslator\b|recruiters? needed|\bbot\b|booked flight|profit share",
]
for _k in ("centres_appels", "prise_rdv", "cours_francais", "tef_tcf"):
    CATEGORIES[_k]["exclude"] = CATEGORIES[_k]["exclude"] + DEV_EXCLUDE

# Offres payées seulement à la commission (ou sans rémunération garantie) : écartées.
# Signes forts : toujours écartés. Signes faibles (« commission-based », « % des ventes ») :
# écartés sauf si l'offre mentionne aussi une paie garantie (taux horaire, salaire de base...).
COMMISSION_STRONG = re.compile(
    r"commission.{0,3}only|(100\s?%|purely|strictly|straight|solely|only)\s+(on\s+)?commission|"
    r"commission\s+(pay|compensation|payment)s?\s+only|no\s+(base|fixed|hourly)\s+"
    r"(pay|salary|rate|wage)|without\s+(a\s+)?(base|fixed)\s+(pay|salary)|\bunpaid\b|"
    r"\b(revenue|rev|profit)[\s-]share|equity[\s-]only|uniquement\s+(a|à)\s+(la\s+)?commission|"
    r"sans\s+salaire\s+(de\s+base|fixe)|commission\s+seulement", re.I)
COMMISSION_WEAK = re.compile(
    r"commission.{0,3}(based|basis|structure)|paid\s+(on|by|in|via|through)\s+commission|"
    r"percentage\s+of\s+(each\s+)?(sale|sales|deal|revenue)|%\s+of\s+(each\s+)?"
    r"(sale|sales|deal|closed)|r(e|é)mun(e|é)r(e|é)\s+(a|à)\s+la\s+commission", re.I)
GUARANTEED_PAY = re.compile(
    r"hourly|per\s+hour|/\s?(hr|hour|h)\b|base\s+(pay|salary)|salary|fixed\s+(pay|rate|fee)|"
    r"taux\s+horaire|salaire|\$\s?\d+\s?(/|per)\s?(h|hr|hour)", re.I)


def commission_only(text: str) -> bool:
    t = norm(text)
    if COMMISSION_STRONG.search(t):
        return True
    return bool(COMMISSION_WEAK.search(t)) and not GUARANTEED_PAY.search(t)


INTENT_RE = re.compile(
    r"looking for|\bneed(s|ed|ing)?\b|seeking|searching for|\bwanted\b|\bhiring\b|"
    r"recommend|anyone know|does anyone|who (does|can|do)|\bquote\b|\bwtb\b|\biso\b|"
    r"\bcherche|\brecherche|besoin|qui (peut|fait|connait)|recommand|\bembauche|soumission",
    re.I)

ALL_SOURCES = ["ouverts", "freelancer", "reddit", "rss", "canadabuys_awards", "canadabuys_history", "proactive", "apc",
               "alberta_solesource", "novascotia", "seao"]

CACHE = Path("cache_fureteur")
UA = {"User-Agent": "Mozilla/5.0 (fureteur-contrats; usage public open data)"}
TODAY = pd.Timestamp(dt.date.today())
warnings.filterwarnings("ignore", message="This pattern is interpreted as a regular expression")

REC_COLS = [
    "Nouveau", "Catégorie", "Source", "Donneur d'ouvrage", "Adjudicataire (gagnant)",
    "Autres soumissionnaires",
    "Titre / description", "Valeur ($)", "Date début", "Date fin", "Jours restants",
    "Contact décideur – nom", "Contact – courriel", "Contact – téléphone",
    "Région / province", "Langue", "Type", "Référence", "Lien",
]

# ----------------------------------------------------------------------------
# 2. OUTILS
# ----------------------------------------------------------------------------

def log(msg: str) -> None:
    print(f"[{dt.datetime.now():%H:%M:%S}] {msg}", flush=True)


def norm(s) -> str:
    """minuscules, sans accents (pour comparer du texte FR/EN)."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def ncol(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", norm(name))


def find_col(df: pd.DataFrame, *needles, exclude=()) -> str | None:
    """Trouve la 1re colonne dont le nom normalisé contient un des 'needles' (dans l'ordre)."""
    cols = {c: ncol(c) for c in df.columns}
    for n in needles:
        n = ncol(n)
        for c, nc in cols.items():
            if n in nc and not any(ncol(e) in nc for e in exclude):
                return c
    return None


def get(df: pd.DataFrame, col: str | None) -> pd.Series:
    if col is None or col not in df.columns:
        return pd.Series([""] * len(df), index=df.index, dtype=object)
    return df[col].fillna("").astype(str)


def to_date(s: pd.Series) -> pd.Series:
    s = s.replace({"": None})
    try:  # utc=True : accepte les dates avec et sans fuseau horaire dans la même colonne
        return pd.to_datetime(s, errors="coerce", format="mixed", utc=True).dt.tz_localize(None)
    except (TypeError, ValueError):
        out = pd.to_datetime(s, errors="coerce")
        try:
            return out.dt.tz_localize(None)
        except (TypeError, AttributeError):
            return out


def to_money(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.astype(str).str.replace(r"[^0-9.\-]", "", regex=True)
                         .replace({"": None, "-": None, ".": None}), errors="coerce")


def compile_cat(cat: dict):
    kw = re.compile("|".join(f"(?:{k})" for k in cat["keywords"]), re.I)
    ex = re.compile("|".join(f"(?:{k})" for k in cat["exclude"]), re.I) if cat["exclude"] else None
    return kw, ex


def match_mask(text: pd.Series, unspsc: pd.Series | None, cat: dict) -> pd.Series:
    kw, ex = compile_cat(cat)
    t = text.map(norm)
    m = t.str.contains(kw, na=False)
    if ex is not None:
        m &= ~t.str.contains(ex, na=False)
    if unspsc is not None and cat["unspsc_prefixes"]:
        u = unspsc.fillna("").astype(str)
        um = pd.Series(False, index=u.index)
        for p in cat["unspsc_prefixes"]:
            um |= u.str.contains(rf"(?:^|[^0-9]){p}", regex=True, na=False)
        m |= um
    return m


AB_RE = re.compile(r"\balberta\b|\bab\b", re.I)


def is_alberta(region: pd.Series) -> pd.Series:
    return region.map(norm).str.contains(AB_RE, na=False)


def langue(text: str) -> str:
    t = norm(text)
    fr = bool(re.search(r"francais|french|francophone|\bfr\b", t))
    en = bool(re.search(r"anglais|english|anglophone", t))
    if re.search(r"bilingu", t) or (fr and en):
        return "Bilingue"
    if fr:
        return "Francophone"
    return "Anglophone (présumé)"


# ----------------------------------------------------------------------------
# 3. TÉLÉCHARGEMENT
# ----------------------------------------------------------------------------

def session():
    if requests is None:
        sys.exit("Installe d'abord : pip install requests pandas openpyxl")
    s = requests.Session()
    s.headers.update(UA)
    return s


def download(url: str, name: str, sess=None, retries=3, max_age_h: float = 20) -> Path | None:
    """Télécharge avec cache intelligent :
    - copie locale plus récente que max_age_h -> réutilisée sans appel réseau ;
    - sinon requête conditionnelle (ETag / Last-Modified) : rien n'est retéléchargé
      si le fichier n'a pas changé sur le serveur ;
    - si le site est en panne, la dernière copie connue est utilisée."""
    CACHE.mkdir(exist_ok=True)
    path = CACHE / name
    meta_p = CACHE / (name + ".meta.json")
    have = path.exists() and path.stat().st_size > 0
    if have and (time.time() - path.stat().st_mtime) < max_age_h * 3600:
        return path
    headers = {}
    if have and meta_p.exists():
        try:
            m = json.loads(meta_p.read_text())
            if m.get("etag"):
                headers["If-None-Match"] = m["etag"]
            if m.get("last_modified"):
                headers["If-Modified-Since"] = m["last_modified"]
        except ValueError:
            pass
    sess = sess or session()
    for i in range(retries):
        try:
            log(f"Téléchargement {url}")
            with sess.get(url, stream=True, timeout=180, headers=headers) as r:
                if r.status_code == 304 and have:
                    path.touch()
                    log("  inchangé depuis la dernière fois (cache)")
                    return path
                r.raise_for_status()
                tmp = path.with_suffix(path.suffix + ".part")
                with open(tmp, "wb") as f:
                    for chunk in r.iter_content(1 << 20):
                        f.write(chunk)
                tmp.replace(path)
                meta_p.write_text(json.dumps({"etag": r.headers.get("ETag"),
                                              "last_modified": r.headers.get("Last-Modified")}))
            return path
        except Exception as e:  # noqa: BLE001
            log(f"  échec ({e}); essai {i + 1}/{retries}")
            code = getattr(getattr(e, "response", None), "status_code", None)
            if code in (400, 401, 403, 404, 410):  # erreur définitive : inutile de réessayer
                break
            time.sleep(3 * (i + 1))
    if have:
        log("  source injoignable : utilisation de la dernière copie en cache")
        return path
    return None


def ckan_resources(api: str, package_id: str, sess) -> list[dict]:
    try:
        r = sess.get(f"{api}/package_show", params={"id": package_id}, timeout=60)
        r.raise_for_status()
        return r.json()["result"]["resources"]
    except Exception as e:  # noqa: BLE001
        log(f"  CKAN indisponible pour {package_id}: {e}")
        return []


def read_csv(path: Path, **kw) -> pd.DataFrame:
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, encoding=enc, on_bad_lines="skip",
                               low_memory=False, **kw)
        except UnicodeDecodeError:
            continue
    return pd.DataFrame()


# ----------------------------------------------------------------------------
# 4. COLLECTEURS (un par source) -> DataFrame au format REC_COLS
# ----------------------------------------------------------------------------
OPEN_CANADA = "https://open.canada.ca/data/api/action"
CB = "https://canadabuys.canada.ca/opendata/pub"


def make_records(df, cat_key, source, *, buyer, supplier, title, value, start, end,
                 cname, cemail, cphone, region, ref, link, typ=None, lang_text=None,
                 bidders=None, city=None):
    cat = CATEGORIES[cat_key]
    out = pd.DataFrame({
        "Catégorie": cat["label"],
        "Source": source,
        "Donneur d'ouvrage": buyer,
        "Adjudicataire (gagnant)": supplier,
        "Autres soumissionnaires": bidders if bidders is not None else "",
        "Titre / description": title.str.slice(0, 500),
        "Valeur ($)": to_money(value) if value is not None else None,
        "Date début": to_date(start) if start is not None else pd.NaT,
        "Date fin": to_date(end) if end is not None else pd.NaT,
        "Contact décideur – nom": cname,
        "Contact – courriel": cemail,
        "Contact – téléphone": cphone,
        "Région / province": (city.where(city != "", region) if (city is not None) else region),
        "Langue": (lang_text.map(langue) if (lang_text is not None and cat_key == "centres_appels")
                   else ""),
        "Type": typ if typ is not None else "",
        "Référence": ref,
        "Lien": link,
    }, index=df.index)
    return out


def collect_canadabuys(kind: str, cats: list[str], years: int, sess) -> list[pd.DataFrame]:
    """kind = 'awards' ou 'history'."""
    if kind == "awards":
        complete = ("awardNoticeComplete-avisAttributionComplet.csv",
                    "awardNotice-avisAttribution.csv")
        pkg, label = "a1acb126-9ce8-40a9-b889-5da2b1dd20cb", "CanadaBuys – avis d'attribution"
    else:
        complete = ("contractHistoryComplete-contratsOctroyesComplet.csv",
                    "contractHistory-contratsOctroyes.csv")
        pkg, label = "4fe645a1-ffcd-40c1-9385-2c771be956a4", "CanadaBuys – historique des contrats"

    path = download(f"{CB}/{complete[0]}", f"cb_{kind}_complete.csv", sess)
    paths = [path] if path else []
    if not paths:  # repli : fichiers annuels via le catalogue
        for res in ckan_resources(OPEN_CANADA, pkg, sess):
            url = res.get("url", "")
            m = re.search(r"(\d{4})-(\d{4})-" + re.escape(complete[1]), url)
            if m and int(m.group(2)) >= TODAY.year - years:
                p = download(url, f"cb_{kind}_{m.group(1)}.csv", sess)
                if p:
                    paths.append(p)
    frames = []
    for p in paths:
        df = read_csv(p)
        if df.empty:
            continue
        c = {
            "title": find_col(df, "title-titre-eng", "titre"),
            "desc": find_col(df, "awardDescription-descriptionAttribution-eng", "description-eng",
                             "description"),
            "unspsc": find_col(df, "unspsc", exclude=["description"]),
            "unspscd": find_col(df, "unspscDescription-eng", "unspscdescription"),
            "gsind": find_col(df, "gsinDescription-nibsDescription-eng", "gsindescription"),
            "supplier": find_col(df, "supplierLegalName-nomLegalFournisseur-eng",
                                 "supplierStandardizedName", "supplierOperatingName", "supplier"),
            "value": find_col(df, "totalContractValue", "contractAmount", "montant"),
            "start": find_col(df, "contractStartDate", "contractAwardDate"),
            "end": find_col(df, "contractEndDate", "datefincontrat"),
            "buyer": find_col(df, "contractingEntityName-nomEntitContractante-eng",
                              "endUserEntitiesName", "contractingEntity"),
            "cname": find_col(df, "contactInfoName"),
            "cemail": find_col(df, "contactInfoEmail"),
            "cphone": find_col(df, "contactInfoPhone"),
            "region": find_col(df, "regionsOfDelivery-regionsLivraison-eng", "regionsofdelivery"),
            "ref": find_col(df, "referenceNumber", "contractNumber", "solicitationNumber"),
            "link": find_col(df, "noticeURL", "url"),
            "cat": find_col(df, "procurementCategory", "categorie"),
        }
        text = (get(df, c["title"]) + " " + get(df, c["desc"]) + " " +
                get(df, c["unspscd"]) + " " + get(df, c["gsind"]))
        strong = get(df, c["title"]) + " " + get(df, c["unspscd"]) + " " + get(df, c["gsind"])
        for k in cats:
            cat = CATEGORIES[k]
            m = match_mask(strong, get(df, c["unspsc"]), cat)
            if cat["scope"] == "AB":
                m &= is_alberta(get(df, c["region"]))
            elif cat["scope"] == "VILLES":
                m &= city_text(df).str.contains(VILLES_RE, na=False)
            sub = df[m]
            if sub.empty:
                continue
            g = lambda key: get(sub, c[key])  # noqa: E731
            frames.append(make_records(
                sub, k, label, buyer=g("buyer"), supplier=g("supplier"),
                title=(g("title") + " — " + g("desc")).str.strip(" —"), value=g("value"),
                start=g("start"), end=g("end"), cname=g("cname"), cemail=g("cemail"),
                cphone=g("cphone"), region=g("region"), ref=g("ref"), link=g("link"),
                typ=g("cat"), lang_text=text.loc[sub.index],
                city=(city_text(sub).map(ville_of) if cat["scope"] == "VILLES" else None)))
    return frames


def collect_proactive(cats: list[str], sess) -> list[pd.DataFrame]:
    """Divulgation proactive des contrats de plus de 10 000 $ (Secrétariat du Conseil du Trésor)."""
    url = None
    for res in ckan_resources(OPEN_CANADA, "d8f85d91-7dec-4fd1-8055-483b77225d8b", sess):
        if res.get("id") == "fac950c0-00d5-4ec1-a4d3-9cbebf98a305":
            url = res.get("url")
    url = url or ("https://open.canada.ca/data/dataset/d8f85d91-7dec-4fd1-8055-483b77225d8b/"
                  "resource/fac950c0-00d5-4ec1-a4d3-9cbebf98a305/download/contracts.csv")
    path = download(url, "proactive_contracts.csv", sess)
    if not path:
        return []
    frames = []
    needed = {"reference_number", "vendor_name", "vendor_postal_code", "buyer_name",
              "description_en", "description_fr", "comments_en", "comments_fr",
              "contract_period_start", "delivery_date", "contract_value", "owner_org_title",
              "commodity_type", "commodity_code"}
    reader = pd.read_csv(path, dtype=str, encoding="utf-8-sig", on_bad_lines="skip",
                         chunksize=250_000, low_memory=False, usecols=lambda c: c in needed)
    for chunk in reader:
        # description seulement : les commentaires citent souvent d'autres services en passant
        text = get(chunk, "description_en") + " " + get(chunk, "description_fr")
        for k in cats:
            cat = CATEGORIES[k]
            m = match_mask(text, None, cat)
            if cat["scope"] == "AB":  # pas de lieu de livraison : code postal du fournisseur
                m &= get(chunk, "vendor_postal_code").str.upper().str.startswith("T")
            elif cat["scope"] == "VILLES":
                m &= get(chunk, "vendor_postal_code").map(postal_ville) != ""
            sub = chunk[m]
            if sub.empty:
                continue
            g = lambda col: get(sub, col)  # noqa: E731
            region = g("vendor_postal_code").where(g("vendor_postal_code") == "",
                                                   "Fournisseur " + g("vendor_postal_code"))
            if cat["scope"] == "VILLES":
                region = "Fournisseur à " + g("vendor_postal_code").map(postal_ville)
            frames.append(make_records(
                sub, k, "Divulgation proactive (> 10 k$)",
                buyer=g("owner_org_title"), supplier=g("vendor_name"),
                title=g("description_en"), value=g("contract_value"),
                start=g("contract_period_start"), end=g("delivery_date"),
                cname=g("buyer_name"), cemail=pd.Series("", index=sub.index),
                cphone=pd.Series("", index=sub.index), region=region,
                ref=g("reference_number"), link=pd.Series("", index=sub.index),
                typ=g("commodity_type"), lang_text=text.loc[sub.index]))
    return frames


# ---- Alberta Purchasing Connection (via avis "AB-" repris par CanadaBuys) -----

APC = "https://purchasing.alberta.ca"
_APC_LOCK = None
_APC_LAST = [0.0]


def apc_call(sess, method: str, url: str, **kw):
    """Requête à l'APC avec un rythme poli (≥ 0,4 s entre deux appels) et des reprises
    automatiques quand l'APC répond 429 (trop de requêtes)."""
    import threading
    global _APC_LOCK
    if _APC_LOCK is None:
        _APC_LOCK = threading.Lock()
    r = None
    for i in range(5):
        with _APC_LOCK:
            wait = 0.4 - (time.time() - _APC_LAST[0])
            if wait > 0:
                time.sleep(wait)
            _APC_LAST[0] = time.time()
        r = getattr(sess, method)(url, timeout=45, headers={"Accept": "application/json"}, **kw)
        if getattr(r, "status_code", 200) != 429:
            return r
        try:
            delay = float(r.headers.get("Retry-After", 0)) or 10 * (i + 1)
        except (TypeError, ValueError, AttributeError):
            delay = 10 * (i + 1)
        time.sleep(min(delay, 60))
    return r


def _walk(obj, keys):
    """Cherche récursivement la 1re valeur dont la clé contient un des mots."""
    if isinstance(obj, dict):
        for k, v in obj.items():
            if any(w in k.lower() for w in keys) and isinstance(v, (str, int, float)) and v != "":
                return v
        for v in obj.values():
            r = _walk(v, keys)
            if r not in (None, ""):
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = _walk(v, keys)
            if r not in (None, ""):
                return r
    return None


def apc_award(ref: str, sess) -> dict:
    """Interroge l'APC pour un avis AB-AAAA-NNNNN : gagnant, montant, dates, contact,
    autres soumissionnaires et ville."""
    m = re.match(r"AB-(\d{4})-(\d+)", str(ref).upper())
    if not m:
        return {}
    cache = CACHE / "apc" / f"{m.group(0)}.json"
    data = None
    if cache.exists():
        try:
            data = json.loads(cache.read_text())
        except ValueError:
            data = None
        # Une attribution publiée ne change plus ; sinon on revérifie après 24 h
        if data is not None and not data.get("awards") and \
                time.time() - cache.stat().st_mtime > 86400:
            data = None
    if data is None:
        try:
            r = apc_call(sess, "get", f"{APC}/api/opportunity/public/{m.group(1)}/{m.group(2)}")
            if not r.ok:
                return {}
            data = r.json()
            cache.parent.mkdir(parents=True, exist_ok=True)
            cache.write_text(json.dumps(data))
        except Exception:  # noqa: BLE001
            return {}
    opp = data.get("opportunity") or {}
    awards = data.get("awards") or opp.get("awards") or []
    names, amount, award_date = [], 0.0, ""
    for a in awards:
        n = a.get("alternativeSupplierDisplayName") or a.get("operatingOrTradeName") or ""
        city = (a.get("address") or {}).get("city") or ""
        if n:
            names.append(f"{n} ({city})" if city else n)
        try:
            amount += float(a.get("amount") or 0)
        except (TypeError, ValueError):
            pass
        award_date = award_date or (a.get("awardDate") or "")[:10]
    winners = {x.split(" (")[0] for x in names}
    bidders = [b.get("alternativeSupplierDisplayName") or b.get("operatingOrTradeName") or ""
               for b in (data.get("bidders") or [])]
    others = [b for b in dict.fromkeys(bidders) if b and b not in winners]
    ci = opp.get("contactInformation") or {}
    addr = (data.get("contractingEntityContactInformation") or {}).get("addresses") or []
    cities = " ".join([opp.get("regionOfDelivery") or "", ci.get("city") or ""] +
                      [x.get("city") or "" for x in addr])
    status = {"AWARD": "Attribué", "OPEN": "Ouvert", "CLOSED": "Fermé", "EVALUATION": "Évaluation",
              "CANCELLED": "Annulé", "UNAWARDABLE": "Non attribuable", "EXPIRED": "Expiré",
              "SELECTION": "Sélection"}.get(opp.get("statusCode") or "", opp.get("statusCode") or "")
    return {
        "supplier": "; ".join(dict.fromkeys(names)),
        "value": amount or opp.get("actualValue") or "",
        "end": (opp.get("deliveryEndDate") or "")[:10],
        "close": (opp.get("closeDateTime") or "")[:19],
        "start": (opp.get("deliveryStartDate") or "")[:10],
        "status": status + (f" le {award_date}" if award_date else ""),
        "cname": " ".join(x for x in (ci.get("firstName"), ci.get("lastName")) if x),
        "cemail": ci.get("emailAddress") or "",
        "cphone": ci.get("phoneNumber") or "",
        "bidders": ", ".join(others),
        "city": cities,
    }


# Mots cherchés directement dans l'Alberta Purchasing Connection, par catégorie
APC_TERMS = {
    "nettoyage": ["janitorial", "custodial", "cleaning", "caretaking"],
    "nettoyage_calgary": ["janitorial", "custodial", "cleaning", "caretaking", "pressure washing",
                          "window washing"],
    "soudure": ["welding", "welder"],
    "centres_appels": ["call centre", "call center", "contact centre", "answering service"],
    "prise_rdv": ["appointment booking", "appointment scheduling", "virtual receptionist"],
    "cours_francais": ["language training", "French language", "French as a second language"],
    "tef_tcf": ["TEF", "TCF"],
}


def apc_search(term: str, status: str, sess, max_items: int = 600) -> list[dict]:
    """Recherche publique de l'APC (statut OPEN ou AWARD), toutes pages."""
    out, offset, limit = [], 0, 50
    while offset < max_items:
        body = {"query": term, "limit": limit, "offset": offset,
                "filter": {"statuses": [{"value": status, "selected": True}],
                           "postDateRange": "$$custom", "closeDateRange": "$$custom",
                           "deliveryRegion": ""}}
        try:
            r = apc_call(sess, "post", f"{APC}/api/opportunity/search", json=body)
            r.raise_for_status()
            vals = r.json().get("values") or []
        except Exception as e:  # noqa: BLE001
            log(f"  APC recherche « {term} » ({status}) : {str(e)[:80]}")
            break
        out += vals
        if len(vals) < limit:
            break
        offset += limit
    return out


def _apc_candidates(cats, status, sess):
    """{(catégorie, référence): élément de liste} pour les avis APC qui correspondent."""
    found = {}
    cutoff = str((TODAY - pd.Timedelta(days=365 * 6)).date())
    for k in cats:
        for term in APC_TERMS.get(k, []):
            for v in apc_search(term, status, sess):
                ref = str(v.get("referenceNumber") or "")
                if not ref or (k, ref) in found:
                    continue
                if status == "AWARD" and str(v.get("postDateTime") or "9999")[:10] < cutoff:
                    continue  # trop ancien pour être encore en cours
                title = f"{v.get('title') or ''} {v.get('shortTitle') or ''}"
                if categorize(title, [k]):
                    found[(k, ref)] = v
    return found


def _apc_details(refs, sess):
    from concurrent.futures import ThreadPoolExecutor
    refs = list(dict.fromkeys(refs))
    with ThreadPoolExecutor(max_workers=2) as pool:  # rythme limité par apc_call
        return dict(zip(refs, pool.map(lambda r: apc_award(r, sess), refs)))


def collect_apc(cats: list[str], sess, skip_api=False) -> list[pd.DataFrame]:
    """Contrats ATTRIBUÉS sur l'Alberta Purchasing Connection (municipalités, écoles, santé,
    gouvernement de l'Alberta) : gagnant, montant, dates, contact, autres soumissionnaires."""
    cand = _apc_candidates(cats, "AWARD", sess)
    log(f"  APC : {len(cand)} contrats attribués correspondants -> lecture des détails")
    det = {} if skip_api else _apc_details([r for _, r in cand], sess)
    rows = []
    for (k, ref), v in cand.items():
        d = det.get(ref) or {}
        city = ville_of(" ".join([d.get("city", ""), v.get("title") or "",
                                  v.get("contractingOrganization") or ""]))
        if CATEGORIES[k]["scope"] == "VILLES" and not city:
            continue
        rows.append({"k": k, "buyer": v.get("contractingOrganization") or "",
                     "supplier": d.get("supplier") or "À vérifier sur l'APC (attribution non lue)",
                     "title": v.get("title") or v.get("shortTitle") or "",
                     "value": str(d.get("value") or ""), "start": d.get("start", ""),
                     "end": d.get("end", ""), "cname": d.get("cname", ""),
                     "cemail": d.get("cemail", ""), "cphone": d.get("cphone", ""),
                     "region": city or "Alberta", "ref": ref,
                     "link": f"{APC}/posting/{ref}", "typ": d.get("status", "Attribué"),
                     "bidders": d.get("bidders", "")})
    if not rows:
        return []
    df = pd.DataFrame(rows)
    frames = []
    for k, sub in df.groupby("k"):
        g = lambda col: sub[col].astype(str)  # noqa: E731
        frames.append(make_records(
            sub, k, "Alberta Purchasing Connection", buyer=g("buyer"), supplier=g("supplier"),
            title=g("title"), value=g("value"), start=g("start"), end=g("end"),
            cname=g("cname"), cemail=g("cemail"), cphone=g("cphone"), region=g("region"),
            ref=g("ref"), link=g("link"), typ=g("typ"), lang_text=g("title"),
            bidders=g("bidders")))
    return frames


def collect_apc_open(cats: list[str], sess) -> pd.DataFrame:
    """Appels d'offres OUVERTS sur l'APC, au format de l'onglet des offres ouvertes."""
    cand = _apc_candidates(cats, "OPEN", sess)
    det = _apc_details([r for _, r in cand], sess)
    rows = []
    for (k, ref), v in cand.items():
        d = det.get(ref) or {}
        city = ville_of(" ".join([d.get("city", ""), v.get("title") or "",
                                  v.get("contractingOrganization") or ""]))
        if CATEGORIES[k]["scope"] == "VILLES" and not city:
            continue
        close = to_date(pd.Series([v.get("closeDateTime") or d.get("close") or ""])).iloc[0]
        if pd.notna(close) and close < TODAY:
            continue
        rows.append({
            "Catégorie": CATEGORIES[k]["label"], "Donneur d'ouvrage": v.get("contractingOrganization") or "",
            "Titre / description": (f"{v.get('title') or ''} — "
                                    f"{str(v.get('projectDescription') or '')[:300]}").strip(" —"),
            "Date de clôture": close, "Jours avant clôture": (close - TODAY).days if pd.notna(close) else None,
            "Date de publication": to_date(pd.Series([v.get("postDateTime") or ""])).iloc[0],
            "Début contrat prévu": to_date(pd.Series([d.get("start", "")])).iloc[0],
            "Fin contrat prévue": to_date(pd.Series([d.get("end", "")])).iloc[0],
            "Contact décideur – nom": d.get("cname", ""), "Contact – courriel": d.get("cemail", ""),
            "Contact – téléphone": d.get("cphone", ""), "Région / province": city or "Alberta",
            "Langue": langue(v.get("title") or "") if k == "centres_appels" else "",
            "Référence": ref, "Lien": f"{APC}/posting/{ref}"})
    return pd.DataFrame(rows, columns=OPEN_COLS)


def collect_ab_solesource(cats: list[str], sess) -> list[pd.DataFrame]:
    path = download("https://sole-source.dataservices.alberta.ca/SoleSourceDataService.svc/"
                    "file.exportcsv", "alberta_solesource.csv", sess)
    if not path:
        return []
    df = read_csv(path)
    if df.empty:
        return []
    c = {
        "vendor": find_col(df, "vendorname", "vendor", "fournisseur"),
        "desc": find_col(df, "servicescontracted", "description", "services"),
        "dept": find_col(df, "ministry", "department", "ministere"),
        "start": find_col(df, "startdate", "start"),
        "end": find_col(df, "enddate", "end"),
        "amount": find_col(df, "amount", "value", "montant"),
        "ref": find_col(df, "contractnumber", "contract"),
        "city": find_col(df, "city", "ville"),
    }
    frames = []
    text = get(df, c["desc"])
    for k in cats:
        mk = match_mask(text, None, CATEGORIES[k])
        if CATEGORIES[k]["scope"] == "VILLES":
            mk &= get(df, c["city"]).str.contains(VILLES_RE, na=False)
        sub = df[mk]
        if sub.empty:
            continue
        g = lambda key: get(sub, c[key])  # noqa: E731
        frames.append(make_records(
            sub, k, "Alberta – contrat sans appel d'offres (sole-source)",
            buyer="Gouv. de l'Alberta – " + g("dept"), supplier=g("vendor"), title=g("desc"),
            value=g("amount"), start=g("start"), end=g("end"),
            cname=pd.Series("Corporate.Purchasing@gov.ab.ca (général)", index=sub.index),
            cemail=pd.Series("Corporate.Purchasing@gov.ab.ca", index=sub.index),
            cphone=pd.Series("", index=sub.index), region=("Alberta " + g("city")).str.strip(),
            ref=g("ref"), link=pd.Series("https://www.alberta.ca/sole-source-contracts",
                                         index=sub.index),
            typ=pd.Series("Gré à gré", index=sub.index), lang_text=text.loc[sub.index]))
    return frames


def collect_novascotia(cats: list[str], sess) -> list[pd.DataFrame]:
    cats = [k for k in cats if CATEGORIES[k]["scope"] == "CA"]
    if not cats:
        return []
    path = download("https://data.novascotia.ca/api/views/m6ps-8j6u/rows.csv?accessType=DOWNLOAD",
                    "novascotia_awards.csv", sess)
    if not path:
        return []
    df = read_csv(path)
    if df.empty:
        return []
    c = {
        "title": find_col(df, "tenderdescription", "description", "title"),
        "vendor": find_col(df, "vendor", "supplier"),
        "entity": find_col(df, "entity", "department", "organization"),
        "amount": find_col(df, "amount", "value"),
        "start": find_col(df, "startdate", "start"),
        "end": find_col(df, "enddate", "end"),
        "ref": find_col(df, "tenderid", "id"),
        "contact": find_col(df, "contact"),
    }
    frames = []
    text = get(df, c["title"])
    for k in cats:
        sub = df[match_mask(text, None, CATEGORIES[k])]
        if sub.empty:
            continue
        g = lambda key: get(sub, c[key])  # noqa: E731
        frames.append(make_records(
            sub, k, "Nouvelle-Écosse – appels d'offres attribués",
            buyer=g("entity"), supplier=g("vendor"), title=g("title"), value=g("amount"),
            start=g("start"), end=g("end"), cname=g("contact"),
            cemail=pd.Series("ptenders@novascotia.ca (général)", index=sub.index),
            cphone=pd.Series("902-424-3333 (général)", index=sub.index),
            region=pd.Series("Nouvelle-Écosse", index=sub.index), ref=g("ref"),
            link=pd.Series("https://procurement-portal.novascotia.ca", index=sub.index),
            lang_text=text.loc[sub.index]))
    return frames


def parse_ocds(data: dict, cats: list[str]) -> list[dict]:
    rows = []
    releases = data.get("releases", []) if isinstance(data, dict) else []
    for r in releases:
        tender = r.get("tender") or {}
        title = f"{tender.get('title', '')} — {tender.get('description', '')}".strip(" —")
        parties = r.get("parties") or []
        buyer_p = next((p for p in parties if "buyer" in (p.get("roles") or [])
                        or "procuringEntity" in (p.get("roles") or [])), {})
        buyer = (r.get("buyer") or {}).get("name") or buyer_p.get("name", "")
        cp = buyer_p.get("contactPoint") or {}
        awards = r.get("awards") or []
        contracts = r.get("contracts") or []
        sup_names = [s.get("name", "") for a in awards for s in (a.get("suppliers") or [])]
        if not sup_names:
            sup_names = [p.get("name", "") for p in parties if "supplier" in (p.get("roles") or [])]
        val = sum(float((a.get("value") or {}).get("amount") or 0) for a in awards) or \
            sum(float((c.get("value") or {}).get("amount") or 0) for c in contracts)
        period = next((c.get("period") for c in contracts if c.get("period")), None) or \
            next((a.get("contractPeriod") for a in awards if a.get("contractPeriod")), None) or \
            tender.get("contractPeriod") or {}
        region = (buyer_p.get("address") or {}).get("region", "") or "Québec"
        rows.append({
            "title": title, "buyer": buyer, "supplier": "; ".join(dict.fromkeys(filter(None, sup_names))),
            "value": val or "", "start": period.get("startDate", ""), "end": period.get("endDate", ""),
            "cname": cp.get("name", ""), "cemail": cp.get("email", ""),
            "cphone": cp.get("telephone", ""), "region": region, "ref": r.get("ocid", ""),
            "unspsc": " ".join(str(i.get("classification", {}).get("id", ""))
                               for i in (tender.get("items") or [])),
            "has_award": bool(awards or contracts),
        })
    return rows


def collect_seao(cats: list[str], months: int, sess) -> list[pd.DataFrame]:
    cats = [k for k in cats if CATEGORIES[k]["scope"] == "CA"]
    if not cats or months <= 0:
        return []
    res = ckan_resources("https://www.donneesquebec.ca/recherche/api/3/action",
                         "systeme-electronique-dappel-doffres-seao", sess)
    monthly = []
    for x in res:
        m = re.search(r"mensuel_(\d{8})_(\d{8})\.json", x.get("url", "") + x.get("name", ""))
        if m:
            monthly.append((m.group(1), x["url"]))
    monthly = sorted(set(monthly))[-months:]
    allrows = []
    for start, url in monthly:
        p = download(url, f"seao_mensuel_{start}.json", sess, max_age_h=24 * 3650)
        if not p:
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8-sig"))
        except Exception as e:  # noqa: BLE001
            log(f"  SEAO {start} illisible : {e}")
            continue
        allrows += parse_ocds(data, cats)
    if not allrows:
        return []
    df = pd.DataFrame(allrows)
    df = df[df["has_award"]]
    frames = []
    for k in cats:
        sub = df[match_mask(df["title"], df["unspsc"], CATEGORIES[k])]
        if sub.empty:
            continue
        frames.append(make_records(
            sub, k, "Québec – SEAO", buyer=sub["buyer"], supplier=sub["supplier"],
            title=sub["title"], value=sub["value"].astype(str), start=sub["start"],
            end=sub["end"], cname=sub["cname"], cemail=sub["cemail"], cphone=sub["cphone"],
            region=sub["region"], ref=sub["ref"],
            link=pd.Series("https://www.seao.gouv.qc.ca", index=sub.index),
            lang_text=sub["title"]))
    return frames


OPEN_COLS = ["Catégorie", "Donneur d'ouvrage", "Titre / description", "Date de clôture",
             "Jours avant clôture", "Date de publication", "Début contrat prévu",
             "Fin contrat prévue", "Contact décideur – nom", "Contact – courriel",
             "Contact – téléphone", "Région / province", "Langue", "Référence", "Lien"]


def collect_open(cats: list[str], sess) -> pd.DataFrame:
    """Appels d'offres ACTIFS (ouverts) : fédéral + avis provinciaux/municipaux repris
    par CanadaBuys (dont tous les avis de l'Alberta Purchasing Connection 'AB-...')."""
    path = download(f"{CB}/openTenderNotice-ouvertAvisAppelOffres.csv",
                    "cb_open.csv", sess, max_age_h=0.9)
    if not path:
        return pd.DataFrame(columns=OPEN_COLS)
    df = read_csv(path)
    if df.empty:
        return pd.DataFrame(columns=OPEN_COLS)
    c = {
        "title": find_col(df, "title-titre-eng", "titre"),
        "desc": find_col(df, "tenderDescription-descriptionAppelOffres-eng", "description",
                         exclude=["unspsc", "gsin"]),
        "unspsc": find_col(df, "unspsc", exclude=["description"]),
        "unspscd": find_col(df, "unspscDescription-eng"),
        "gsind": find_col(df, "gsinDescription-nibsDescription-eng"),
        "buyer": find_col(df, "contractingEntityName-nomEntitContractante-eng",
                          "endUserEntitiesName", "contractingEntity"),
        "close": find_col(df, "tenderClosingDate", "closingDate", "datecloture"),
        "pub": find_col(df, "publicationDate", "datepublication"),
        "start": find_col(df, "expectedContractStartDate", "contractStartDate"),
        "end": find_col(df, "expectedContractEndDate", "contractEndDate"),
        "cname": find_col(df, "contactInfoName"), "cemail": find_col(df, "contactInfoEmail"),
        "cphone": find_col(df, "contactInfoPhone"),
        "region": find_col(df, "regionsOfDelivery-regionsLivraison-eng", "regionsofdelivery"),
        "ref": find_col(df, "referenceNumber", "solicitationNumber"),
        "link": find_col(df, "noticeURL", "url"),
    }
    text = (get(df, c["title"]) + " " + get(df, c["desc"]) + " " +
            get(df, c["unspscd"]) + " " + get(df, c["gsind"]))
    # Le classement se fait sur le titre et la catégorie de bien/service, pas sur la longue
    # description (qui mentionne souvent « nettoyage » ou « centre d'appels » en passant).
    strong = get(df, c["title"]) + " " + get(df, c["unspscd"]) + " " + get(df, c["gsind"])
    ref = get(df, c["ref"])
    sol_c = find_col(df, "solicitationNumber")
    if sol_c:  # les avis de l'APC portent leur n° « AB-… » comme n° de sollicitation
        sol = get(df, sol_c).str.upper().str.strip()
        ref = ref.where(~sol.str.match(r"AB-\d{4}-\d+"), sol)
    df = df.assign(_ref=ref)
    c["ref"] = "_ref"
    region = get(df, c["region"])
    region = region.where(~(ref.str.upper().str.startswith("AB-") & (region == "")), "Alberta")
    out = []
    for k in cats:
        cat = CATEGORIES[k]
        m = match_mask(strong, get(df, c["unspsc"]), cat)
        if cat["scope"] == "AB":
            m &= is_alberta(region) | ref.str.upper().str.startswith("AB-")
        elif cat["scope"] == "VILLES":
            m &= city_text(df).str.contains(VILLES_RE, na=False)
        sub = df[m]
        if sub.empty:
            continue
        g = lambda key: get(sub, c[key])  # noqa: E731
        link = g("link")
        link = link.where(link != "", "https://canadabuys.canada.ca/en/tender-opportunities/"
                          "tender-notice/" + g("ref").str.lower())
        link = link.where(~g("ref").str.upper().str.startswith("AB-"),
                          APC + "/posting/" + g("ref").str.upper())
        close = to_date(g("close"))
        out.append(pd.DataFrame({
            "Catégorie": cat["label"], "Donneur d'ouvrage": g("buyer"),
            "Titre / description": (g("title") + " — " + g("desc").str.slice(0, 300)).str.strip(" —"),
            "Date de clôture": close, "Jours avant clôture": (close - TODAY).dt.days,
            "Date de publication": to_date(g("pub")), "Début contrat prévu": to_date(g("start")),
            "Fin contrat prévue": to_date(g("end")), "Contact décideur – nom": g("cname"),
            "Contact – courriel": g("cemail"), "Contact – téléphone": g("cphone"),
            "Région / province": (city_text(sub).map(ville_of) if cat["scope"] == "VILLES"
                                  else region.loc[sub.index]),
            "Langue": text.loc[sub.index].map(langue) if k == "centres_appels" else "",
            "Référence": g("ref"), "Lien": link,
        }, index=sub.index))
    if not out:
        return pd.DataFrame(columns=OPEN_COLS)
    res = pd.concat(out)
    res = res[res["Date de clôture"].isna() | (res["Date de clôture"] >= TODAY)]
    return res.drop_duplicates(["Catégorie", "Référence"]).sort_values(
        "Date de clôture", na_position="last")[OPEN_COLS]


# ----------------------------------------------------------------------------
# 4b. DEMANDES ACTIVES PRIVÉES (n'importe qui) : Freelancer, Reddit, flux RSS
# ----------------------------------------------------------------------------
DEM_COLS = ["Nouveau", "Pertinence", "Catégorie", "Public / Privé", "Source", "Titre", "Extrait", "Publié le",
            "Âge (jours)", "Échéance / clôture", "Budget", "Lieu", "Demandeur",
            "Contact", "Lien"]


def strip_html(s: str) -> str:
    import html
    s = re.sub(r"<[^>]+>", " ", s or "")
    return re.sub(r"\s+", " ", html.unescape(s)).strip()


def categorize(text: str, cats: list[str]) -> list[str]:
    out = []
    for k in cats:
        kw, ex = compile_cat(CATEGORIES[k])
        t = norm(text)
        if kw.search(t) and not (ex and ex.search(t)):
            out.append(k)
    return out


def collect_freelancer(cats: list[str], sess, max_age: int) -> list[dict]:
    """Projets ACTIFS publiés sur Freelancer.com (API publique, sans compte).
    Utile pour les services qui se font à distance : centre d'appels, prise de rendez-vous,
    cours de français, préparation TEF/TCF. (Le nom du client n'est pas public.)"""
    remote = [k for k in cats if k in ("centres_appels", "prise_rdv", "cours_francais", "tef_tcf")]
    rows, seen = [], set()

    def fetch(q):
        try:
            r = sess.get("https://www.freelancer.com/api/projects/0.1/projects/active/",
                         params={"query": q.replace('"', ""), "limit": 50,
                                 "full_description": "true", "job_details": "true",
                                 "sort_field": "time_updated"}, timeout=30)
            r.raise_for_status()
            return (r.json().get("result") or {}).get("projects") or []
        except Exception as e:  # noqa: BLE001
            log(f"  Freelancer '{q}' : {e}")
            return []

    queries = list(dict.fromkeys(q for k in remote for q in CATEGORIES[k].get("search", [])))
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=4) as pool:
        results = list(pool.map(fetch, queries))
    for k in remote[:1]:
        for projects in results:
            for p in projects:
                pid = p.get("id")
                text = f"{p.get('title', '')} {p.get('description') or p.get('preview_description', '')}"
                found = [c for c in categorize(text, remote) if (c, pid) not in seen]
                if not found or commission_only(text):
                    continue
                ts = p.get("time_submitted") or p.get("submitdate")
                when = pd.to_datetime(ts, unit="s", errors="coerce") if ts else pd.NaT
                if pd.notna(when) and (TODAY - when).days > max_age:
                    continue
                seen.update((c, pid) for c in found)
                b = p.get("budget") or {}
                cur = (p.get("currency") or {}).get("code", "")
                budget = " – ".join(str(int(x)) for x in (b.get("minimum"), b.get("maximum")) if x)
                loc = p.get("location") or {}
                lieu = ", ".join(filter(None, [(loc.get("city") or ""),
                                               ((loc.get("country") or {}).get("name") or "")]))
                rows += [{
                    "Catégorie": CATEGORIES[c]["label"], "Public / Privé": "Privé",
                    "Source": "Freelancer.com", "Titre": p.get("title", ""),
                    "Extrait": strip_html(p.get("preview_description") or p.get("description", ""))[:400],
                    "Publié le": when, "Échéance / clôture": pd.NaT,
                    "Budget": f"{budget} {cur} ({p.get('type', '')})".strip(" ()"),
                    "Lieu": lieu or "En ligne", "Demandeur": "Client Freelancer (nom non public)",
                    "Contact": "Soumissionner sur la page du projet",
                    "Lien": f"https://www.freelancer.com/projects/{p.get('seo_url', pid)}",
                } for c in found]
    return rows


def parse_feed(xml_text: str) -> list[dict]:
    """Lit un flux RSS 2.0 ou Atom ; retourne titre, lien, date, auteur, contenu."""
    import xml.etree.ElementTree as ET
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return []
    ns = {"a": "http://www.w3.org/2005/Atom"}
    items = []
    for e in root.findall(".//a:entry", ns):
        link = e.find("a:link", ns)
        items.append({
            "title": (e.findtext("a:title", "", ns) or "").strip(),
            "link": link.get("href", "") if link is not None else "",
            "date": e.findtext("a:published", "", ns) or e.findtext("a:updated", "", ns),
            "author": e.findtext("a:author/a:name", "", ns),
            "content": e.findtext("a:content", "", ns) or e.findtext("a:summary", "", ns),
        })
    for it in root.findall(".//item"):
        items.append({
            "title": (it.findtext("title") or "").strip(), "link": it.findtext("link") or "",
            "date": it.findtext("pubDate") or it.findtext("{http://purl.org/dc/elements/1.1/}date") or "",
            "author": it.findtext("author") or it.findtext("{http://purl.org/dc/elements/1.1/}creator") or "",
            "content": it.findtext("description") or "",
        })
    return items


def feed_rows(items, source, cats, max_age, need_intent=True, lieu="") -> list[dict]:
    rows = []
    for it in items:
        content = strip_html(it["content"])
        text = f"{it['title']} {content}"
        found = categorize(text, cats)
        if not found or (need_intent and not INTENT_RE.search(norm(text))) or commission_only(text):
            continue
        when = to_date(pd.Series([it["date"]])).iloc[0]
        if pd.notna(when) and (TODAY - when).days > max_age:
            continue
        for k in found:
            rows.append({
                "Catégorie": CATEGORIES[k]["label"], "Public / Privé": "Privé", "Source": source,
                "Titre": it["title"], "Extrait": content[:400], "Publié le": when,
                "Échéance / clôture": pd.NaT, "Budget": "", "Lieu": lieu,
                "Demandeur": it["author"], "Contact": "Répondre via le lien",
                "Lien": it["link"],
            })
    return rows


def collect_reddit(cats: list[str], sess, max_age: int) -> list[dict]:
    """Publications Reddit récentes où quelqu'un CHERCHE un de ces services
    (flux RSS publics de recherche, un par communauté)."""
    import os
    from urllib.parse import quote
    if os.environ.get("GITHUB_ACTIONS") == "true" and os.environ.get("FORCER_REDDIT") != "1":
        log("  Reddit ignoré : Reddit bloque les serveurs de GitHub (utilise Google Alertes).")
        return []
    rows, fails = [], 0
    for k in cats:
        cat = CATEGORIES[k]
        terms = cat.get("search") or []
        if not terms:
            continue
        q = " OR ".join(terms)
        for sub in cat.get("subreddits", []):
            url = (f"https://www.reddit.com/r/{sub}/search.rss?q={quote(q)}"
                   f"&restrict_sr=1&sort=new&t=month&type=link")
            try:
                r = sess.get(url, timeout=30)
                if r.status_code == 429:
                    time.sleep(10)
                    r = sess.get(url, timeout=30)
                r.raise_for_status()
            except Exception as e:  # noqa: BLE001
                log(f"  Reddit r/{sub} : {str(e)[:60]}")
                fails += 1
                if fails >= 3:
                    log("  Reddit refuse les requêtes : source abandonnée pour cette exécution.")
                    return rows
                continue
            fails = 0
            time.sleep(2.5)  # politesse envers Reddit
            lieu = "Alberta" if sub.lower() in {
                "alberta", "edmonton", "calgary", "reddeer", "lethbridge", "fortmcmurray",
                "grandeprairie", "stalbert", "airdrie", "okotoks"} else ""
            rows += feed_rows(parse_feed(r.text), f"Reddit r/{sub}", [k], max_age, True,
                              lieu or f"r/{sub}")
    return rows


def collect_rss_custom(cats: list[str], sess, max_age: int, path: Path) -> list[dict]:
    """Flux RSS ajoutés par l'utilisateur dans flux_rss.txt (ex. Google Alertes,
    babillards, portails municipaux). Une URL par ligne ; '#' = commentaire."""
    if not path.exists():
        path.write_text(
            "# Une adresse de flux RSS par ligne. Exemples :\n"
            "# - Google Alertes (google.com/alerts > Diffuser sur : Flux RSS), p. ex. une alerte\n"
            "#   sur : \"cherche soudeur\" Alberta   ou   \"looking for cleaner\" Edmonton\n"
            "#   ou : site:kijiji.ca \"looking for\" welder Alberta\n"
            "# - Tout autre site qui offre un flux RSS de demandes ou d'appels d'offres.\n",
            encoding="utf-8")
        return []
    rows = []
    for line in path.read_text(encoding="utf-8").splitlines():
        url = line.strip()
        if not url or url.startswith("#"):
            continue
        try:
            r = sess.get(url, timeout=30)
            r.raise_for_status()
        except Exception as e:  # noqa: BLE001
            log(f"  Flux {url[:60]} : {e}")
            continue
        host = re.sub(r"^https?://(www\.)?([^/]+).*", r"\2", url)
        # Pour les alertes Google, le mot-clé est déjà une demande : pas de filtre d'intention
        rows += feed_rows(parse_feed(r.text), f"Flux RSS ({host})", cats, max_age,
                          need_intent="google." not in host)
    return rows


def open_to_demandes(open_df: pd.DataFrame) -> list[dict]:
    rows = []
    for _, r in open_df.iterrows():
        contact = " / ".join(filter(None, [str(r["Contact décideur – nom"]),
                                           str(r["Contact – courriel"]),
                                           str(r["Contact – téléphone"])]))
        rows.append({
            "Catégorie": r["Catégorie"], "Public / Privé": "Public (appel d'offres)",
            "Source": "CanadaBuys / APC" if str(r["Référence"]).upper().startswith("AB-")
            else "CanadaBuys", "Titre": r["Titre / description"][:200],
            "Extrait": r["Titre / description"][200:600], "Publié le": r["Date de publication"],
            "Échéance / clôture": r["Date de clôture"], "Budget": "",
            "Lieu": r["Région / province"], "Demandeur": r["Donneur d'ouvrage"],
            "Contact": contact, "Lien": r["Lien"],
        })
    return rows


def build_demandes(rows: list[dict]) -> pd.DataFrame:
    if not rows:
        return pd.DataFrame(columns=DEM_COLS)
    df = pd.DataFrame(rows)
    for c in ("Publié le", "Échéance / clôture"):
        df[c] = pd.to_datetime(df[c], errors="coerce")
        try:
            df[c] = df[c].dt.tz_localize(None)
        except TypeError:
            pass
    df["Âge (jours)"] = (TODAY - df["Publié le"].dt.normalize()).dt.days.clip(lower=0)
    # Pertinence (1 à 3 étoiles) : demande explicite dans le titre, fraîcheur, échéance proche
    lab2key = {v["label"]: k for k, v in CATEGORIES.items()}

    def score(r):
        if str(r["Public / Privé"]).startswith("Public"):
            return 3
        sc = 1
        t = norm(r["Titre"])
        k = lab2key.get(r["Catégorie"])
        if k and categorize(r["Titre"], [k]) and INTENT_RE.search(t):
            sc += 1
        if pd.notna(r["Âge (jours)"]) and r["Âge (jours)"] <= 7:
            sc += 1
        return sc
    df["Pertinence"] = df.apply(score, axis=1).map(lambda n: "★" * int(n))
    df["Nouveau"] = ""
    df["Lieu"] = df["Lieu"].fillna("").replace("", "Non précisé")
    df = df.drop_duplicates(["Catégorie", "Lien"]).sort_values(
        ["Catégorie", "Pertinence", "Publié le"], ascending=[True, False, False],
        na_position="last")
    return df[DEM_COLS]


def write_markdown(path: Path, dem: pd.DataFrame, results: dict, n_new: int) -> None:
    """Version lisible directement sur téléphone (GitHub l'affiche comme une page)."""
    def cell(x):
        return str(x if pd.notna(x) else "").replace("|", "/").replace("\n", " ")[:90]
    L = [f"# Fureteur — mis à jour le {dt.datetime.now():%Y-%m-%d %H:%M}",
         f"**{len(dem)} demandes actives** · **{n_new} nouveautés** depuis la dernière exécution\n"]
    if dem is not None and not dem.empty:
        for cat, g in dem.groupby("Catégorie", sort=True):
            L += [f"## {cat} ({len(g)})", "",
                  "| | ★ | Demande | Source | Clôture | Contact |", "|---|---|---|---|---|---|"]
            for _, r in g.head(60).iterrows():
                clo = f"{r['Échéance / clôture']:%Y-%m-%d}" if pd.notna(r["Échéance / clôture"]) else ""
                L.append(f"| {'🆕' if r['Nouveau'] == 'NOUVEAU' else ''} | {r['Pertinence']} | "
                         f"[{cell(r['Titre'])}]({r['Lien']}) | {cell(r['Source'])} | {clo} | "
                         f"{cell(r['Contact'])} |")
            L.append("")
    for sheet, df in (results or {}).items():
        soon = df[(df["Jours restants"] >= 0) & (df["Jours restants"] <= 180)]
        if soon.empty:
            continue
        L += [f"## {sheet} — contrats qui finissent dans 6 mois ou moins ({len(soon)})", "",
              "| Fin | Gagnant | Donneur d'ouvrage | Valeur | Contact |", "|---|---|---|---|---|"]
        for _, r in soon.head(40).iterrows():
            val = f"{r['Valeur ($)']:,.0f} $" if pd.notna(r["Valeur ($)"]) else ""
            contact = " ".join(cell(r[c]) for c in ("Contact décideur – nom", "Contact – courriel"))
            buyer = cell(r["Donneur d'ouvrage"])
            L.append(f"| {r['Date fin']:%Y-%m-%d} | {cell(r['Adjudicataire (gagnant)'])} | "
                     f"{buyer} | {val} | {contact} |")
        L.append("")
    path.write_text("\n".join(L), encoding="utf-8")


# ----------------------------------------------------------------------------
# 4d. COURRIEL : LES N MEILLEURES OFFRES
# ----------------------------------------------------------------------------

def best_offers(dem: pd.DataFrame, n: int = 10, per_cat: int = 4) -> pd.DataFrame:
    """Classement : nouveautés d'abord, puis pertinence, puis échéance la plus proche /
    publication la plus récente ; au plus `per_cat` offres par catégorie pour varier."""
    if dem is None or dem.empty:
        return pd.DataFrame(columns=DEM_COLS)
    d = dem.copy()
    d["_new"] = (d["Nouveau"] == "NOUVEAU").astype(int)
    d["_stars"] = d["Pertinence"].astype(str).str.len()
    clo = d["Échéance / clôture"]
    d["_clo"] = clo.where(clo.isna() | (clo >= TODAY))
    d = d.sort_values(["_new", "_stars", "_clo", "Publié le"],
                      ascending=[False, False, True, False], na_position="last")
    d = d.groupby("Catégorie", sort=False).head(per_cat)
    d = d.sort_values(["_new", "_stars", "_clo", "Publié le"],
                      ascending=[False, False, True, False], na_position="last")
    return d.head(n)[DEM_COLS]


def send_best_offers(dem: pd.DataFrame, to: str, n: int = 10) -> bool:
    """Envoie les n meilleures offres par courriel (Gmail ou autre SMTP).
    Variables d'environnement : SMTP_USER, SMTP_PASS (mot de passe d'application Gmail),
    et facultatives SMTP_HOST (défaut smtp.gmail.com), SMTP_PORT (défaut 465)."""
    import html
    import os
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    user = (os.environ.get("SMTP_USER") or "").strip()
    # un mot de passe d'application Gmail = 16 lettres ; on retire espaces et retours à la ligne
    pwd = re.sub(r"\s+", "", os.environ.get("SMTP_PASS") or "")
    to = re.sub(r"\s+", "", to or "")
    if not (to and user and pwd):
        log("Courriel non envoyé : SMTP_USER / SMTP_PASS / destinataire manquants.")
        return False
    top = best_offers(dem, n)
    if top.empty:
        log("Courriel non envoyé : aucune offre active.")
        return False
    n_new = int((top["Nouveau"] == "NOUVEAU").sum())
    now = dt.datetime.now()
    subject = (f"Fureteur — {len(top)} meilleures offres — {now:%Y-%m-%d %Hh%M}"
               + (f" ({n_new} nouvelle{'s' if n_new > 1 else ''})" if n_new else ""))
    rows_html, rows_txt = [], []
    for i, (_, r) in enumerate(top.iterrows(), 1):
        clo = f"{r['Échéance / clôture']:%Y-%m-%d}" if pd.notna(r["Échéance / clôture"]) else "—"
        new = "🆕 " if r["Nouveau"] == "NOUVEAU" else ""
        e = lambda x: html.escape(str(x if pd.notna(x) else ""))  # noqa: E731
        rows_html.append(
            f"<tr><td style='padding:6px;vertical-align:top'><b>{i}</b></td>"
            f"<td style='padding:6px'>{new}<a href='{e(r['Lien'])}'><b>{e(str(r['Titre'])[:140])}</b></a><br>"
            f"<span style='color:#555'>{e(r['Catégorie'])} · {e(r['Source'])} · {e(r['Pertinence'])}"
            f" · {e(r['Lieu'])}</span><br>"
            f"Clôture : <b>{clo}</b> · Demandeur : {e(r['Demandeur'])}<br>"
            f"Contact : {e(r['Contact'])}</td></tr>")
        rows_txt.append(f"{i}. {new}{r['Titre']}\n   {r['Catégorie']} | {r['Source']} | "
                        f"clôture {clo}\n   Contact : {r['Contact']}\n   {r['Lien']}")
    body_html = (f"<div style='font-family:Arial,sans-serif;font-size:14px'>"
                 f"<h2 style='margin:0 0 8px'>Les {len(top)} meilleures offres actives</h2>"
                 f"<p style='color:#555'>Mise à jour du {now:%Y-%m-%d à %Hh%M}. "
                 f"🆕 = apparue depuis la dernière vérification.</p>"
                 f"<table style='border-collapse:collapse'>{''.join(rows_html)}</table>"
                 f"<p style='color:#888;font-size:12px'>Envoyé automatiquement par le Fureteur.</p></div>")
    msg = MIMEMultipart("alternative")
    msg["Subject"], msg["From"], msg["To"] = subject, user, to
    msg.attach(MIMEText("\n\n".join(rows_txt), "plain", "utf-8"))
    msg.attach(MIMEText(body_html, "html", "utf-8"))
    host = os.environ.get("SMTP_HOST", "smtp.gmail.com")
    log(f"Courriel : compte {user[:3]}…@{user.split('@')[-1]}, mot de passe de {len(pwd)} "
        f"caractères (Gmail : 16 attendus)")
    rcpt = [x for x in to.split(",") if x]
    if not user.isascii() or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[a-z]+", user):
        log("!! SMTP_USER contient des caractères inattendus (copier-coller ?) : retape-le.")
    if not re.fullmatch(r"[a-zA-Z]{16}", pwd):
        kinds = sorted({"chiffres" if c.isdigit() else "lettres" if c.isascii() and c.isalpha()
                        else "symboles/invisibles" for c in pwd})
        log(f"!! SMTP_PASS ne ressemble pas à un mot de passe d'application Gmail "
            f"(16 lettres) : il contient {', '.join(kinds)}.")
    errors = []
    for port in (int(os.environ.get("SMTP_PORT", "465")), 587):
        stage = "connexion"
        try:
            if port == 465:
                smtp = smtplib.SMTP_SSL(host, port, timeout=60)
            else:
                smtp = smtplib.SMTP(host, port, timeout=60)
                smtp.ehlo()
                smtp.starttls()
                smtp.ehlo()
            with smtp:
                stage = "identification"
                smtp.login(user, pwd)
                stage = "envoi"
                smtp.sendmail(user, rcpt, msg.as_string())
            log(f"Courriel envoyé à {to} ({len(top)} offres, {n_new} nouvelles), port {port}.")
            return True
        except smtplib.SMTPAuthenticationError as e:
            log(f"!! Gmail refuse l'identifiant ou le mot de passe ({e.smtp_code}) : vérifie que "
                "SMTP_USER est l'adresse complète et SMTP_PASS un mot de passe D'APPLICATION.")
            return False
        except Exception as e:  # noqa: BLE001
            errors.append(f"port {port}, étape {stage} : {type(e).__name__} {e}")
    log("!! Courriel non envoyé : " + " | ".join(errors))
    return False


# ----------------------------------------------------------------------------
# 5. SORTIE EXCEL
# ----------------------------------------------------------------------------

def finalize(df: pd.DataFrame, since: pd.Timestamp | None) -> pd.DataFrame:
    df = df.copy()
    for col in ("Date début", "Date fin"):
        df[col] = pd.to_datetime(df[col], errors="coerce")
    for col in df.columns:
        if df[col].dtype == object or pd.api.types.is_string_dtype(df[col]):
            df[col] = df[col].fillna("").astype(str).str.strip().replace({"nan": "", "NaT": ""})
    if since is not None:
        df = df[df["Date fin"].isna() | (df["Date fin"] >= since)]
    df["Jours restants"] = (df["Date fin"] - TODAY).dt.days
    # dédoublonnage (même gagnant + même date de fin + même valeur arrondie)
    sup = df["Adjudicataire (gagnant)"]
    sup = sup.where(~sup.str.startswith("À vérifier") & (sup != ""), sup + df["Référence"])
    key = (sup.map(norm).str.replace(r"[^a-z0-9]", "", regex=True)
           + "|" + df["Date fin"].dt.strftime("%Y-%m-%d").fillna("?") + "|"
           + df["Valeur ($)"].round(-2).astype(object).fillna("?").astype(str)
           + "|" + df["Catégorie"].astype(str))
    df = df.assign(_k=key).drop_duplicates("_k").drop(columns="_k")
    df = df.sort_values(["Date fin", "Valeur ($)"], ascending=[True, False], na_position="last")
    df["Nouveau"] = ""
    return df[REC_COLS]


# ----------------------------------------------------------------------------
# 4c. SUIVI DES NOUVEAUTÉS (pour fonctionner en continu)
# ----------------------------------------------------------------------------

def key_dem(r) -> str:
    return "D|" + norm(r["Catégorie"]) + "|" + (str(r["Lien"]) or norm(r["Titre"]))


def key_con(r) -> str:
    return "C|" + "|".join(norm(r[c]) for c in ("Catégorie", "Référence",
                                                 "Adjudicataire (gagnant)")) + \
        "|" + str(r["Date fin"])[:10]


def mark_new(df: pd.DataFrame, keyf, state: dict, first_run: bool) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    keys = df.apply(keyf, axis=1)
    today = str(dt.date.today())
    is_new = ~keys.isin(state.keys())
    for k in keys:
        state.setdefault(k, today)
    df = df.copy()
    df["Nouveau"] = "" if first_run else is_new.map({True: "NOUVEAU", False: ""})
    return df.sort_values("Nouveau", ascending=False, kind="stable")


def load_state(path: Path) -> tuple[dict, bool]:
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8")), False
        except ValueError:
            pass
    return {}, True


def save_state(path: Path, state: dict, keep_days: int = 400) -> None:
    limit = str(dt.date.today() - dt.timedelta(days=keep_days))
    state = {k: v for k, v in state.items() if v >= limit}
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(state, ensure_ascii=False, indent=0, sort_keys=True),
                    encoding="utf-8")


def write_news(path: Path, dem: pd.DataFrame | None, results: dict, first_run: bool) -> int:
    """Écrit un résumé Markdown des nouveautés (sert d'alerte / notification)."""
    lines, n = [], 0
    if first_run:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("", encoding="utf-8")
        return 0
    if dem is not None and not dem.empty:
        new = dem[dem["Nouveau"] == "NOUVEAU"]
        if not new.empty:
            lines.append(f"## {len(new)} nouvelle(s) demande(s) active(s)\n")
            for cat, g in new.groupby("Catégorie"):
                lines.append(f"### {cat}")
                for _, r in g.head(30).iterrows():
                    clo = r["Échéance / clôture"]
                    clo = f" — clôture **{clo:%Y-%m-%d}**" if pd.notna(clo) else ""
                    who = f" — {r['Demandeur']}" if r["Demandeur"] else ""
                    lines.append(f"- {r['Pertinence']} [{str(r['Titre'])[:120]}]({r['Lien']})"
                                 f" ({r['Source']}{who}){clo}")
                lines.append("")
            n += len(new)
    for sheet, df in (results or {}).items():
        if df is None or df.empty:
            continue
        new = df[(df["Nouveau"] == "NOUVEAU")]
        if new.empty:
            continue
        lines.append(f"## {sheet} : {len(new)} contrat(s) ajouté(s) aux données")
        for _, r in new.head(15).iterrows():
            fin = f"{r['Date fin']:%Y-%m-%d}" if pd.notna(r["Date fin"]) else "?"
            val = f"{r['Valeur ($)']:,.0f} $" if pd.notna(r["Valeur ($)"]) else "?"
            buyer = r["Donneur d'ouvrage"]
            lines.append(f"- fin **{fin}** — {r['Adjudicataire (gagnant)']} ← "
                         f"{buyer} — {val} — {str(r['Titre / description'])[:90]}")
        lines.append("")
        n += len(new)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")
    return n


def write_excel(results: dict[str, pd.DataFrame], out: Path, notes: list[str],
                open_df: pd.DataFrame | None = None,
                dem_df: pd.DataFrame | None = None) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    widths = {"Catégorie": 18, "Source": 26, "Donneur d'ouvrage": 34,
              "Adjudicataire (gagnant)": 34, "Autres soumissionnaires": 34, "Titre / description": 60, "Valeur ($)": 15,
              "Date début": 12, "Date fin": 12, "Jours restants": 10,
              "Contact décideur – nom": 26, "Contact – courriel": 30, "Contact – téléphone": 18,
              "Région / province": 20, "Langue": 18, "Type": 14, "Référence": 22, "Lien": 40}
    hdr_fill = PatternFill("solid", fgColor="1F3A5F")
    soon = PatternFill("solid", fgColor="FFE699")   # fin dans <= 180 jours
    past = PatternFill("solid", fgColor="E7E6E6")   # déjà terminé
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        summary = []
        for name, df in results.items():
            summary.append({"Feuille": name, "Contrats": len(df),
                            "Se terminant ≤ 6 mois": int(((df["Jours restants"] >= 0) &
                                                          (df["Jours restants"] <= 180)).sum()),
                            "En cours (fin future)": int((df["Jours restants"] >= 0).sum()),
                            "Valeur totale ($)": float(df["Valeur ($)"].sum(skipna=True))})
        if dem_df is not None:
            summary.insert(0, {"Feuille": "Demandes actives (public + privé)",
                               "Contrats": len(dem_df), "Se terminant ≤ 6 mois": "",
                               "En cours (fin future)": "", "Valeur totale ($)": ""})
        if open_df is not None:
            summary.insert(1 if dem_df is not None else 0, {"Feuille": "Appels d'offres ouverts", "Contrats": len(open_df),
                               "Se terminant ≤ 6 mois": "", "En cours (fin future)": "",
                               "Valeur totale ($)": ""})
        pd.DataFrame(summary).to_excel(xw, sheet_name="Résumé", index=False)
        pd.DataFrame({"Notes": notes}).to_excel(xw, sheet_name="Résumé", index=False,
                                                startrow=len(summary) + 3)
        if dem_df is not None:
            dem_df.to_excel(xw, sheet_name="Demandes actives", index=False)
        if open_df is not None:
            open_df.to_excel(xw, sheet_name="Appels d'offres ouverts", index=False)
        for name, df in results.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
        for ws in xw.book.worksheets:
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = hdr_fill
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            ws.freeze_panes = "A2"
            if ws.title == "Résumé":
                ws.column_dimensions["A"].width = 120
                for col in "BCDE":
                    ws.column_dimensions[col].width = 20
                continue
            ws.auto_filter.ref = ws.dimensions
            heads = [c.value for c in ws[1]]
            for i, h in enumerate(heads, 1):
                ws.column_dimensions[get_column_letter(i)].width = widths.get(h, 16)
            if "Nouveau" in heads:
                ni = heads.index("Nouveau")
                for row in ws.iter_rows(min_row=2):
                    if row[ni].value == "NOUVEAU":
                        row[ni].font = Font(bold=True, color="C00000")
            if "Public / Privé" in heads:  # onglet des demandes actives
                dw = {"Catégorie": 22, "Public / Privé": 16, "Source": 20, "Titre": 50,
                      "Extrait": 70, "Publié le": 12, "Âge (jours)": 8,
                      "Échéance / clôture": 14, "Budget": 18, "Lieu": 18, "Demandeur": 30,
                      "Contact": 36, "Lien": 45}
                for i, h in enumerate(heads, 1):
                    ws.column_dimensions[get_column_letter(i)].width = dw.get(h, 16)
                pub = PatternFill("solid", fgColor="DDEBF7")
                for row in ws.iter_rows(min_row=2):
                    for j in (heads.index("Publié le"), heads.index("Échéance / clôture")):
                        row[j].number_format = "yyyy-mm-dd"
                    li = row[heads.index("Lien")]
                    if li.value:
                        li.hyperlink = li.value
                        li.font = Font(color="0563C1", underline="single")
                    if str(row[heads.index("Public / Privé")].value).startswith("Public"):
                        for cell in row[:2]:
                            cell.fill = pub
                continue
            if "Jours avant clôture" in heads:  # onglet des offres actives
                jc = heads.index("Jours avant clôture")
                dates = [i for i, h in enumerate(heads) if h.startswith("Date") or "prévu" in h]
                for row in ws.iter_rows(min_row=2):
                    for j in dates:
                        row[j].number_format = "yyyy-mm-dd"
                    d = row[jc].value
                    if isinstance(d, (int, float)) and d <= 7:
                        for cell in row:
                            cell.fill = soon
                continue
            jr = heads.index("Jours restants") + 1
            vi = heads.index("Valeur ($)") + 1
            for row in ws.iter_rows(min_row=2):
                row[vi - 1].number_format = '#,##0 $'
                for j in (heads.index("Date début"), heads.index("Date fin")):
                    row[j].number_format = "yyyy-mm-dd"
                d = row[jr - 1].value
                fill = soon if isinstance(d, (int, float)) and 0 <= d <= 180 else \
                    past if isinstance(d, (int, float)) and d < 0 else None
                if fill:
                    for cell in row:
                        cell.fill = fill


# ----------------------------------------------------------------------------
# 6. PROGRAMME PRINCIPAL
# ----------------------------------------------------------------------------

def main(argv=None):
    global CACHE
    ap = argparse.ArgumentParser(description="Fureteur de contrats publics (Alberta / Canada)")
    ap.add_argument("-c", "--categories", nargs="+", default=list(CATEGORIES),
                    choices=list(CATEGORIES))
    ap.add_argument("--depuis", default=None,
                    help="garder les contrats dont la date de fin est >= AAAA-MM-JJ "
                         "(défaut : il y a 1 an)")
    ap.add_argument("--tout", action="store_true", help="garder aussi les vieux contrats")
    ap.add_argument("--annees", type=int, default=5, help="années d'historique CanadaBuys (repli)")
    ap.add_argument("--seao-mois", type=int, default=12)
    ap.add_argument("--sans", nargs="*", default=[], choices=ALL_SOURCES,
                    help="sources à ignorer")
    ap.add_argument("--sans-api-apc", action="store_true",
                    help="ne pas interroger l'APC (garder seulement les avis AB-)")
    ap.add_argument("--age-max", type=int, default=45,
                    help="âge maximal (jours) des demandes privées retenues")
    ap.add_argument("--flux", default="flux_rss.txt",
                    help="fichier de flux RSS supplémentaires (Google Alertes, etc.)")
    ap.add_argument("--rapide", action="store_true",
                    help="seulement les demandes actives (appels d'offres ouverts + privé) : "
                         "1 à 3 minutes, idéal toutes les heures")
    ap.add_argument("--etat", default="etat_fureteur.json",
                    help="mémoire de ce qui a déjà été vu (pour marquer les NOUVEAUX)")
    ap.add_argument("--nouveautes", default="nouveautes.md",
                    help="résumé des nouveautés (Markdown) pour les alertes")
    ap.add_argument("--courriel", default=None,
                    help="envoyer les meilleures offres à cette adresse (ou variable EMAIL_TO)")
    ap.add_argument("--top", type=int, default=10, help="nombre d'offres dans le courriel")
    ap.add_argument("--cache", default=str(CACHE))
    ap.add_argument("-o", "--sortie", default=f"contrats_{dt.date.today():%Y-%m-%d}.xlsx")
    a = ap.parse_args(argv)

    CACHE = Path(a.cache)
    since = None if a.tout else pd.Timestamp(a.depuis) if a.depuis else TODAY - pd.Timedelta(days=365)
    sess = session()
    srcs = [s for s in ALL_SOURCES if s not in a.sans]
    if a.rapide:
        srcs = [s for s in srcs if s in ("ouverts", "freelancer", "reddit", "rss")]
    t0 = time.time()
    frames, notes = [], []

    def run(name, fn):
        if name not in srcs:
            return
        log(f"Source : {name}")
        try:
            got = fn()
            n = sum(len(f) for f in got)
            log(f"  -> {n} contrats retenus")
            notes.append(f"{name} : {n} lignes retenues")
            frames.extend(got)
        except Exception as e:  # noqa: BLE001
            log(f"  !! {name} a échoué : {e}")
            notes.append(f"{name} : ÉCHEC ({e})")

    run("canadabuys_awards", lambda: collect_canadabuys("awards", a.categories, a.annees, sess))
    run("canadabuys_history", lambda: collect_canadabuys("history", a.categories, a.annees, sess))
    run("proactive", lambda: collect_proactive(a.categories, sess))
    run("apc", lambda: collect_apc(a.categories, sess, a.sans_api_apc))
    run("alberta_solesource", lambda: collect_ab_solesource(a.categories, sess))
    run("novascotia", lambda: collect_novascotia(a.categories, sess))
    run("seao", lambda: collect_seao(a.categories, a.seao_mois, sess))

    open_df = None
    if "ouverts" in srcs:
        log("Source : appels d'offres ouverts (CanadaBuys)")
        try:
            open_df = collect_open(a.categories, sess)
            if "apc" in ALL_SOURCES and "apc" not in a.sans:
                apc_open = collect_apc_open(a.categories, sess)
                log(f"  APC : {len(apc_open)} appels d'offres ouverts")
                open_df = pd.concat([open_df, apc_open], ignore_index=True)
                open_df = open_df.drop_duplicates(["Catégorie", "Référence"]).sort_values(
                    "Date de clôture", na_position="last")
            log(f"  -> {len(open_df)} appels d'offres actifs")
            notes.append(f"ouverts : {len(open_df)} appels d'offres actifs")
        except Exception as e:  # noqa: BLE001
            log(f"  !! ouverts a échoué : {e}")
            notes.append(f"ouverts : ÉCHEC ({e})")

    dem_rows = open_to_demandes(open_df) if open_df is not None else []
    for name, fn in (("freelancer", lambda: collect_freelancer(a.categories, sess, a.age_max)),
                     ("reddit", lambda: collect_reddit(a.categories, sess, a.age_max)),
                     ("rss", lambda: collect_rss_custom(a.categories, sess, a.age_max,
                                                        Path(a.flux)))):
        if name not in srcs:
            continue
        log(f"Source (demandes privées) : {name}")
        try:
            got = fn()
            log(f"  -> {len(got)} demandes")
            notes.append(f"{name} : {len(got)} demandes actives")
            dem_rows += got
        except Exception as e:  # noqa: BLE001
            log(f"  !! {name} a échoué : {e}")
            notes.append(f"{name} : ÉCHEC ({e})")
    dem_df = build_demandes(dem_rows)

    if not frames and dem_df.empty and not a.rapide:
        log("Aucun contrat trouvé (vérifie la connexion Internet).")
        return 1
    allr = finalize(pd.concat(frames, ignore_index=True) if frames
                    else pd.DataFrame(columns=REC_COLS), since)
    results = {}
    for k in a.categories:
        lab = CATEGORIES[k]["label"]
        sheet = {"nettoyage": "Nettoyage – Alberta", "soudure": "Soudure – Alberta",
                 "centres_appels": "Centres d'appels – Canada",
                 "prise_rdv": "Prise de RDV – Canada",
                 "cours_francais": "Cours de français – Canada",
                 "tef_tcf": "TEF-TCF – Canada",
                 "nettoyage_calgary": "Nettoyage – Calgary et env."}.get(k, k)
        if CATEGORIES[k]["scope"] == "CA" and k != "centres_appels" and "Canada" not in sheet:
            sheet = sheet.replace("Alberta", "Canada")
        if not a.rapide:
            results[sheet[:31]] = allr[allr["Catégorie"] == lab]
    state_p = Path(a.etat)
    state, first_run = load_state(state_p)
    dem_df = mark_new(dem_df, key_dem, state, first_run)
    results = {k: mark_new(v, key_con, state, first_run) for k, v in results.items()}
    n_new = write_news(Path(a.nouveautes), dem_df, results, first_run)
    save_state(state_p, state)
    notes.insert(0, "Première exécution : base de référence créée (les prochaines exécutions "
                    "marqueront les éléments NOUVEAUX)." if first_run else
                 f"{n_new} élément(s) NOUVEAU(X) depuis la dernière exécution "
                 "(colonne « Nouveau », triés en haut).")
    notes += [
        f"Généré le {dt.date.today()} ; contrats dont la fin est ≥ {since.date() if since is not None else 'toutes dates'}.",
        "Jaune = se termine dans 6 mois ou moins ; gris = déjà terminé.",
        "Contact = acheteur / agent d'approvisionnement indiqué dans l'avis public (décideur côté donneur d'ouvrage).",
        "Divulgation proactive : pas de lieu de livraison ; pour l'Alberta, filtre sur le code postal du fournisseur (T..).",
        "Demandes actives : appels d'offres publics ouverts (bleu) + demandes privées récentes "
        "(Freelancer.com, Reddit, tes flux RSS/Google Alertes). Une publication privée n'est "
        "retenue que si elle exprime une demande (cherche, besoin, looking for...).",
        "Appels d'offres ouverts : avis actifs sur CanadaBuys (fédéral + avis repris des portails "
        "provinciaux/municipaux, dont l'APC). Jaune = clôture dans 7 jours ou moins.",
        "APC : si 'À vérifier sur l'APC', ouvrir le lien de l'avis pour lire le gagnant et le montant.",
        "Langue (centres d'appels) : déduite des mots du titre/description ; 'Anglophone (présumé)' si rien n'est précisé.",
    ]
    out = Path(a.sortie)
    out.parent.mkdir(parents=True, exist_ok=True)
    write_excel(results, out, notes, open_df, dem_df)
    write_markdown(out.with_suffix(".md"), dem_df, results, n_new)
    import os
    to = a.courriel or os.environ.get("EMAIL_TO")
    if to:
        send_best_offers(dem_df, to, a.top)
    log(f"Terminé en {time.time() - t0:.0f} s : {out.resolve()}  ({len(allr)} contrats, "
        f"{len(dem_df)} demandes actives, {n_new} nouveautés)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
