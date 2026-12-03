import io
import mimetypes
import re
import shutil
from urllib.parse import quote
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import mails  # modèles Outlook (.oft) : voir mails.py

st.set_page_config(page_title="Suivi clients", page_icon="🚗", layout="wide")

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------
DEFAULT_FILE = "clients.xlsx"
STALE_DAYS_DEFAULT = 7  # un dossier est "bloqué" après ce nombre de jours sans avancée

CORE_COLS = ["NOM", "PRENOM", "CHASSY", "IMMAT"]
CONTACT_COLS = ["EMAIL", "TELEPHONE"]
INFO_COLS = CORE_COLS + CONTACT_COLS

# L'ordre = l'ordre des étapes du dossier. La "prochaine étape" est la
# première étape de progression encore à NON.
STEPS = [
    "VEHICULE_PROCHE",
    "BDC_ENVOYE",
    "BDC_SIGNE",
    "COMMANDE_VISEE",
    "PAIEMENT",
    "ADMIN_EFFICOM",
    "GARANTIE_SPOTICAR",
    "FACTURE_DCSNT",
    "CARTE_GRISE",
]

LABELS = {
    "VEHICULE_PROCHE": "Véhicule proche",
    "BDC_ENVOYE": "BDC envoyé",
    "BDC_SIGNE": "BDC signé",
    "COMMANDE_VISEE": "Commande visée",
    "PAIEMENT": "Paiement",
    "ADMIN_EFFICOM": "Admin Efficom",
    "GARANTIE_SPOTICAR": "Garantie Spoticar",
    "FACTURE_DCSNT": "Facture DCSNT",
    "CARTE_GRISE": "Carte grise",
}

# Colonnes de suivi ajoutées au fichier Excel
# VEHICULE_PROCHE est une simple INFORMATION sur la commande (commande pour un proche) :
# elle reste dans le tableau mais ne compte ni dans la progression, ni dans la
# "prochaine étape", ni dans "terminé", ni dans les dossiers "bloqués".
INFO_STEPS = ["VEHICULE_PROCHE"]
PROGRESS_STEPS = [s for s in STEPS if s not in INFO_STEPS]

TEXT_EXTRA = ["NOTES", "STATUT", "MOTIF_ANNULATION", "CENTRE", "MAILS"]
STEP_DATE_COLS = [f"DATE_{s}" for s in STEPS]
PROGRESS_DATE_COLS = [f"DATE_{s}" for s in PROGRESS_STEPS]
MAIL_RAPPEL_JOURS = 14  # une étape franchie depuis moins de N jours sans mail noté = "mail à envoyer"
DATE_COLS = ["DERNIER_CONTACT", "RELANCE_LE"] + STEP_DATE_COLS

STATUT_ACTIF = "EN COURS"
STATUT_ANNULE = "ANNULÉ / PERDU"

DONE = "Terminé ✅"
TRUE_VALUES = {"OUI", "O", "YES", "Y", "1", "TRUE", "VRAI", "X"}
DATE_FMT = "DD/MM/YYYY"


# ----------------------------------------------------------------------------
# Fonctions utilitaires
# ----------------------------------------------------------------------------
def today_fr() -> date:
    """Date du jour en heure de Paris (le serveur Streamlit Cloud est en UTC)."""
    try:
        return datetime.now(ZoneInfo("Europe/Paris")).date()
    except Exception:
        return date.today()


def to_bool(value) -> bool:
    if isinstance(value, bool):
        return value
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return False
    return str(value).strip().upper() in TRUE_VALUES


def clean_text(v) -> str:
    """Texte propre : pas de NaN, pas de '612345678.0' venant d'Excel."""
    if v is None or v is pd.NaT:
        return ""
    if isinstance(v, float):
        if pd.isna(v):
            return ""
        if v.is_integer():
            return str(int(v))
    return str(v).strip()


def norm_phone(v) -> str:
    raw = clean_text(v)
    if not raw or raw.startswith("+"):
        return raw
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 9:  # le 0 de tête a sauté dans Excel
        digits = "0" + digits
    if len(digits) == 10 and digits[0] == "0":
        return " ".join(digits[i:i + 2] for i in range(0, 10, 2))
    return raw


def norm_immat(v):
    """Retourne (immat_propre, avertissement ou None). Format attendu : AB-123-CD."""
    raw = re.sub(r"[\s\-]", "", clean_text(v)).upper()
    if not raw:
        return "", None
    m = re.fullmatch(r"([A-Z]{2})(\d{3})([A-Z]{2})", raw)
    if m:
        return "-".join(m.groups()), None
    return clean_text(v).upper(), "Immat au format inhabituel (attendu : AB-123-CD)."


VIN_RE = re.compile(r"^[A-HJ-NPR-Z0-9]{17}$")


def norm_chassis(v):
    """Retourne (châssis_propre, avertissement ou None). Un numéro de série fait 17 caractères."""
    raw = re.sub(r"\s", "", clean_text(v)).upper()
    if not raw:
        return "", None
    if VIN_RE.match(raw):
        return raw, None
    if len(raw) != 17:
        return raw, f"Le châssis fait {len(raw)} caractères au lieu de 17."
    return raw, "Le châssis contient des caractères non autorisés (I, O, Q ou symboles)."


def dedupe_key(v) -> str:
    return re.sub(r"[\s\-]", "", clean_text(v)).upper()


def find_duplicates(df: pd.DataFrame, immat: str, chassy: str, exclude=None) -> pd.DataFrame:
    """Clients ayant déjà cette immat ou ce châssis (sans tenir compte des tirets/espaces/casse)."""
    ki, kc = dedupe_key(immat), dedupe_key(chassy)
    mask = pd.Series(False, index=df.index)
    if ki:
        mask |= df["IMMAT"].map(dedupe_key) == ki
    if kc:
        mask |= df["CHASSY"].map(dedupe_key) == kc
    if exclude is not None:
        mask &= df.index != exclude
    return df[mask]


def is_valid_email_basic(value: str) -> bool:
    return bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", (value or "").strip()))


def norm_statut(v) -> str:
    s = clean_text(v).upper()
    return STATUT_ANNULE if ("ANNUL" in s or "PERDU" in s) else STATUT_ACTIF


def date_col(step: str) -> str:
    return f"DATE_{step}"


def fdate(ts) -> str:
    return "" if pd.isna(ts) else pd.Timestamp(ts).strftime("%d/%m/%Y")


def normalize(df: pd.DataFrame) -> pd.DataFrame:
    """Nettoie le tableau : en-têtes, texte, OUI/NON -> booléens, dates."""
    df = df.copy()
    df.columns = [str(c).strip().upper() for c in df.columns]
    text_cols = INFO_COLS + TEXT_EXTRA
    for c in text_cols:
        if c not in df.columns:
            df[c] = ""
    for c in STEPS:
        if c not in df.columns:
            df[c] = False
    for c in DATE_COLS:
        if c not in df.columns:
            df[c] = pd.NaT
    known = INFO_COLS + STEPS + TEXT_EXTRA + DATE_COLS
    extras = [c for c in df.columns if c not in known]
    df = df[known + extras]
    for c in text_cols:
        df[c] = df[c].map(clean_text).astype(object)
    df["TELEPHONE"] = df["TELEPHONE"].map(norm_phone).astype(object)
    df["STATUT"] = df["STATUT"].map(norm_statut).astype(object)
    for c in STEPS:
        df[c] = df[c].map(to_bool).astype(bool)
    for c in DATE_COLS:
        df[c] = pd.to_datetime(df[c], errors="coerce", dayfirst=True).dt.normalize()
    return df.reset_index(drop=True)


def to_excel_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Reconvertit les booléens en OUI/NON et les dates en vraies dates pour Excel."""
    out = df.copy()
    for c in STEPS:
        out[c] = out[c].map(lambda b: "OUI" if b else "NON")
    for c in DATE_COLS:
        out[c] = out[c].dt.date
    return out


def write_excel(df: pd.DataFrame, target) -> None:
    out = to_excel_frame(df)
    with pd.ExcelWriter(target, engine="openpyxl") as w:
        out.to_excel(w, index=False)
        ws = w.book.worksheets[0]
        # dates affichées JJ/MM/AAAA dans Excel (pandas ignore ce réglage, on le pose ici)
        for j, name in enumerate(out.columns, start=1):
            if name in DATE_COLS:
                ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = 14
                for col in ws.iter_cols(min_col=j, max_col=j, min_row=2):
                    for cell in col:
                        cell.number_format = "DD/MM/YYYY"


def save_to_excel(df: pd.DataFrame, path: str) -> None:
    p = Path(path)
    if p.exists():
        shutil.copy(p, p.with_suffix(".bak.xlsx"))  # petite sauvegarde de sécurité
    write_excel(df, p)


def excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    write_excel(df, buf)
    return buf.getvalue()


def next_step(row) -> str:
    for s in PROGRESS_STEPS:
        if not row[s]:
            return LABELS[s]
    return DONE


def add_computed(df: pd.DataFrame) -> pd.DataFrame:
    """Ajoute progression, prochaine étape, jours sans avancée et relance à faire."""
    view = df.copy()
    view["PROGRESSION"] = (view[PROGRESS_STEPS].sum(axis=1) / len(PROGRESS_STEPS) * 100).round()
    view["PROCHAINE ÉTAPE"] = [next_step(r) for _, r in view.iterrows()]
    actif = view["STATUT"] != STATUT_ANNULE
    ref = pd.Timestamp(today_fr())
    if view.empty:
        view["JOURS_BLOQUE"] = pd.Series(dtype=float)
        view["RELANCE_DUE"] = pd.Series(dtype=bool)
        view["MAIL_A_FAIRE"] = pd.Series(dtype=object)
        return view
    view["MAIL_A_FAIRE"] = [
        ", ".join(LABELS[s] for s in mails_a_envoyer(r, ref)) if r["STATUT"] != STATUT_ANNULE else ""
        for _, r in view.iterrows()
    ]
    last_progress = view[PROGRESS_DATE_COLS].max(axis=1)  # date de la dernière étape cochée
    ouvert = actif & (view["PROCHAINE ÉTAPE"] != DONE)
    view["JOURS_BLOQUE"] = (ref - last_progress).dt.days.astype(float).where(ouvert)
    view["RELANCE_DUE"] = actif & view["RELANCE_LE"].notna() & (view["RELANCE_LE"] <= ref)
    return view


def set_step(dframe: pd.DataFrame, idx, step: str, done: bool, when=None) -> None:
    """Coche/décoche une étape et tient sa date à jour."""
    dframe.at[idx, step] = bool(done)
    dframe.at[idx, date_col(step)] = pd.Timestamp(when or today_fr()) if done else pd.NaT


def mail_deja_note(row, step: str) -> bool:
    """Un mail lié à cette étape a-t-il déjà été noté comme préparé/envoyé ?"""
    cles = set(mails.ETAPE_MODELES.get(step, []))
    return any(k in cles for k, _ in mails.journal_lire(row["MAILS"]))


def mails_a_envoyer(row, ref: pd.Timestamp) -> list:
    """Étapes franchies récemment dont le mail n'a pas été noté (liste de noms d'étapes)."""
    out = []
    for s in mails.ETAPE_MODELES:
        d = row[date_col(s)]
        if row[s] and pd.notna(d) and (ref - d).days <= MAIL_RAPPEL_JOURS and not mail_deja_note(row, s):
            out.append(s)
    return out


def noter_mail(dframe: pd.DataFrame, idx, cle: str) -> None:
    dframe.at[idx, "MAILS"] = mails.journal_ajouter(dframe.at[idx, "MAILS"], cle,
                                                    today_fr().strftime("%d/%m/%Y"))


def suggere_mail(idx, step: str) -> None:
    """Mémorise qu'une étape vient d'être franchie : un bandeau proposera le mail."""
    if step in mails.ETAPE_MODELES:
        st.session_state["suggest"] = dict(idx=idx, step=step)


def frames_equal(a: pd.DataFrame, b: pd.DataFrame) -> bool:
    """Compare deux tableaux sur les valeurs (indifférent au type str/object)."""
    if not a.index.equals(b.index) or a.shape != b.shape:
        return False
    return bool((a.astype(object).to_numpy() == b.astype(object).to_numpy()).all())


def rowkey(r, cols) -> int:
    """Signature d'une ligne : sert à recharger les champs si les données changent ailleurs."""
    return abs(hash(tuple(str(r[c]) for c in cols))) % 10**8


def client_label(r) -> str:
    label = f"{r['NOM']} {r['PRENOM']} — {r['IMMAT'] or 'sans immat'}"
    if r["CHASSY"]:
        label += f" — {r['CHASSY']}"
    if r["STATUT"] == STATUT_ANNULE:
        label += " [annulé]"
    return label


def optional_date(label: str, current, default: date, key: str):
    """Case à cocher + date : retourne un Timestamp, ou NaT si la case est décochée."""
    on = st.checkbox(label, value=bool(pd.notna(current)), key=f"{key}_on")
    shown = pd.Timestamp(current).date() if pd.notna(current) else default
    d = st.date_input(label, value=shown, key=key, format=DATE_FMT,
                      disabled=not on, label_visibility="collapsed")
    return pd.Timestamp(d) if (on and d is not None) else pd.NaT


# ----------------------------------------------------------------------------
# Mail : modèle "documents à retourner" + brouillon Outlook (.eml)
# ----------------------------------------------------------------------------
# --- MAIL-START (bloc testé séparément) ---
# Dossier (à côté de ce fichier) où déposer les pièces jointes communes :
# le mandat vierge, le RIB... JAMAIS de documents personnels de clients.
PJ_DIR = Path(__file__).resolve().parent / "pieces_jointes"
# Dossier (à côté de ce fichier) où déposer tes modèles Outlook (.oft).
MODELES_DIR = Path(__file__).resolve().parent / "modeles"

IBAN = "FR76 1474 9000 0400 8117 8001 053"
SIGNATURE = "Nicolas,\nL'équipe E-Store Vo Corporate\n09 73 96 00 00"

CENTRES = {
    "POISSY": "CENTRE DE LIVRAISON POISSY CLRP2 - 45 rue Jean Pierre Timbaud - 78300 Poissy",
    "RENNES": "CENTRE DE LIVRAISON RENNES - PSA La Janais - 35131 Chartres de Bretagne",
    "HORDAIN": "CENTRE DE LIVRAISON HORDAIN - Avenue Jean Monnet - 59111 Lieu-St-Amand",
    "SOCHAUX": "CENTRE DE LIVRAISON SOCHAUX - 16 Av. d'Helvétie - 25200 Montbéliard",
    "MULHOUSE": "USINE STELLANTIS - Rue de Chalampé - 68300 Sausheim",
    "VITROLLES": "ZAC DES CADESTEAUX - Avenue Joseph Cugnot - 13127 Vitrolles",
}
TOUS_CENTRES = "Tous les centres (liste complète)"

DISCLAIMER = (
    "« Ce message électronique et tous les fichiers attachés qu'il contient sont "
    "confidentiels et destinés exclusivement à l'usage de la personne à laquelle ils "
    "sont adressés. Si vous avez reçu ce message par erreur, merci de le retourner à "
    "son émetteur. La publication, l'usage, la distribution, l'impression ou la copie "
    "non autorisée de ce message et des attachements qu'il contient sont strictement "
    "interdits. »"
)

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def is_valid_email(value: str) -> bool:
    return bool(EMAIL_RE.match((value or "").strip()))


def mail_subject(immat: str) -> str:
    suffix = f" {immat}" if immat else ""
    return f"Votre commande{suffix} – documents à nous retourner"


def mail_body(nom: str, prenom: str, immat: str, centre: str, avec_proche: bool) -> str:
    """Construit le texte du mail à partir des infos du client."""
    ref = f"{immat} – {nom} {prenom}".strip() if immat else "IMMAT DU VEHICULE – NOM ET PRENOM du collaborateur"

    if centre == TOUS_CENTRES:
        livraison = "\n".join(f"{ville} : {adr}" for ville, adr in CENTRES.items())
    else:
        livraison = f"{centre} : {CENTRES[centre]}"

    parts = [
        "Bonjour,",
        "Félicitations pour votre choix ! Nous sommes ravis de vous accompagner dans cette "
        "acquisition et de préparer ensemble la livraison de votre véhicule.",
        "Afin de pouvoir lancer rapidement les démarches logistiques et garantir une mise à "
        "disposition dans les meilleures conditions, nous vous invitons à nous retourner "
        "l'ensemble des documents demandés en réponse à ce mail dans un délai maximum de 7 jours.",
        "Ce délai nous permet de réserver votre véhicule et d'organiser sa livraison le plus "
        "rapidement possible.\n"
        "(Passé ce délai, la commande sera annulée et le véhicule remis en vente.)",
        "Documents à nous transmettre par retour de ce mail :\n"
        "- Le bon de commande et les conditions générales de vente (les 23 premières pages uniquement)\n"
        "    - Le bon de commande, paraphé à chaque page\n"
        "    - Les conditions générales de vente, datées et signées uniquement page 21.\n"
        "- Le règlement sera à effectuer dans un délai de 15 jours à compter de la réception du "
        "dossier complet par notre service, en effectuant un virement (RIB joint).\n"
        f"    IBAN {IBAN}\n"
        f"    La référence du virement doit être : {ref}\n"
        "- Copie recto/verso d'une pièce d'identité en cours de validité\n"
        "- Un justificatif de domicile de moins de 3 mois (facture d'électricité, gaz, téléphone, "
        "box Internet, ou avis d'imposition)\n"
        "- Photocopie recto/verso du permis de conduire\n"
        "- Le mandat (joint en pièce jointe) autorisant STELLANTIS AND YOU à effectuer la demande "
        "d'immatriculation, dûment complété, daté et signé.",
    ]

    if avec_proche:
        parts.append(
            "Si votre commande est pour un proche :\n"
            "- Copie recto/verso de la pièce d'identité en cours de validité\n"
            "- Justificatif de domicile de moins de 3 mois (facture d'électricité, gaz, téléphone, "
            "box Internet, ou avis d'imposition)\n"
            "- Copie recto/verso du permis de conduire\n"
            "- Le mandat à son nom (joint en pièce jointe) autorisant STELLANTIS AND YOU à effectuer "
            "la demande d'immatriculation, dûment complété, daté et signé.\n"
            "- Adresse mail personnelle du proche"
        )

    parts += [
        "Votre Livraison :\n"
        "Votre véhicule sera livré à l'adresse suivante :\n\n" + livraison,
        "Dès que votre véhicule sera prêt, vous serez recontacté afin de convenir d'un rendez-vous. "
        "Vous disposerez alors de 15 jours maximum pour en prendre possession.",
        "Les modifications de rendez-vous sont tolérées, mais doivent rester exceptionnelles.",
    ]

    if avec_proche:
        parts.append(
            "Rappel des règles d'une commande pour un proche :\n"
            "- Le règlement doit être effectué au comptant : aucune possibilité de financement "
            "pour une commande proche\n"
            "- Aucun cotitulaire autre que le collaborateur n'est autorisé\n"
            "- Le bon de commande et la facture seront au nom du collaborateur\n"
            "- Vous ne pouvez pas effectuer plus de 4 commandes par an pour un proche"
        )

    parts += [
        "Nous restons à votre disposition pour toute question ou précision.",
        "Cordialement,",
        SIGNATURE,
        DISCLAIMER,
    ]
    return "\n\n".join(parts)


def build_eml(to: str, subject: str, body: str, attachments: list) -> bytes:
    """Brouillon .eml (en-tête X-Unsent) : Outlook l'ouvre comme un mail à envoyer.

    attachments : liste de tuples (nom_de_fichier, contenu_en_bytes)
    """
    msg = EmailMessage()
    if to:
        msg["To"] = to
    msg["Subject"] = subject
    msg["X-Unsent"] = "1"
    msg.set_content(body)
    for name, data in attachments:
        ctype, _ = mimetypes.guess_type(name)
        maintype, subtype = (ctype or "application/octet-stream").split("/", 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)
    return msg.as_bytes()


@st.cache_data(show_spinner=False)
def load_oft(path: str, mtime: float) -> dict:
    """Lit un modèle .oft (le résultat est mis en cache tant que le fichier ne change pas)."""
    return mails.read_oft(Path(path).read_bytes())


OUTLOOK_WEB = "https://outlook.office.com/mail/deeplink/compose"


def outlook_web_url(to: str, cc: str, bcc: str, subject: str) -> str:
    """Lien qui ouvre un nouveau message Outlook web déjà adressé (sans le corps du mail)."""
    champs = [("to", to), ("cc", cc), ("bcc", bcc), ("subject", subject)]
    params = "&".join(f"{k}={quote(v.strip().replace(';', ','), safe='@,')}" for k, v in champs if v and v.strip())
    return f"{OUTLOOK_WEB}?{params}" if params else OUTLOOK_WEB


def list_pj() -> list:
    if not PJ_DIR.is_dir():
        return []
    return sorted(p for p in PJ_DIR.iterdir() if p.is_file() and not p.name.startswith("."))
# --- MAIL-END ---


# ----------------------------------------------------------------------------
# Chargement des données
# ----------------------------------------------------------------------------
st.title("🚗 Suivi des clients")

with st.sidebar:
    st.header("Fichier")
    path = st.text_input("Chemin du fichier Excel", DEFAULT_FILE)
    autosave = st.checkbox("Sauvegarde automatique", value=True,
                           help="Enregistre dans le fichier Excel à chaque modification.")
    if st.button("🔄 Recharger depuis le fichier", use_container_width=True):
        st.session_state.pop("df", None)
    st.header("Alertes")
    stale_days = int(st.number_input(
        "Dossier « bloqué » après (jours)", min_value=1, max_value=60,
        value=STALE_DAYS_DEFAULT,
        help="Nombre de jours sans nouvelle étape cochée avant d'alerter.",
    ))

if st.session_state.get("path") != path:
    st.session_state.pop("df", None)
    st.session_state["path"] = path

if "df" not in st.session_state:
    if Path(path).exists():
        try:
            st.session_state.df = normalize(pd.read_excel(path, dtype=object))
        except Exception as e:  # fichier ouvert/corrompu, etc.
            st.error(f"Impossible de lire « {path} » : {e}")
            st.stop()
    else:
        st.info(f"Le fichier « {path} » n'existe pas encore.")
        up = st.file_uploader("Importer ton fichier Excel", type=["xlsx", "xls"])
        if up is not None:
            st.session_state.df = normalize(pd.read_excel(up, dtype=object))
            st.rerun()
        if st.button("Démarrer avec un tableau vide"):
            st.session_state.df = normalize(pd.DataFrame(columns=CORE_COLS + STEPS))
            st.rerun()
        st.stop()

df: pd.DataFrame = st.session_state.df
computed = add_computed(df)
actif_mask = computed["STATUT"] != STATUT_ANNULE


def persist():
    if autosave:
        try:
            save_to_excel(st.session_state.df, path)
        except Exception as e:
            st.error(f"Sauvegarde impossible (fichier ouvert dans Excel ?) : {e}")


n_relances = int(computed["RELANCE_DUE"].sum())
if n_relances:
    st.info(f"📞 {n_relances} relance(s) à faire aujourd'hui ou en retard — "
            "onglet Suivi, filtre « À relancer ».")


def modele_pour(idx, step: str):
    """Modèle à présélectionner pour cette étape (None si plusieurs choix possibles)."""
    cles = mails.ETAPE_MODELES.get(step, [])
    if len(cles) == 1:
        return cles[0]
    centre = df.at[idx, "CENTRE"] if idx in df.index else ""
    for cle in cles:
        if centre and mails.MODELES_PAR_CLE[cle].get("centre") == centre:
            return cle
    return None


def aller_au_mail(idx, step: str) -> None:
    """Présélectionne le client et le modèle dans l'onglet Mail."""
    st.session_state["mail_pending"] = (idx, modele_pour(idx, step))
    st.session_state["go_mail"] = "✅ Client et modèle présélectionnés : ouvre l'onglet « ✉️ Mail »."
    st.session_state.pop("suggest", None)
    st.rerun()


# Bandeau : une étape vient d'être franchie -> on propose le mail correspondant
sug = st.session_state.get("suggest")
if sug and sug["idx"] not in df.index:
    st.session_state.pop("suggest", None)
    sug = None
go_mail = st.session_state.pop("go_mail", None)
if go_mail:
    st.success(go_mail)
if sug:
    r_s = df.loc[sug["idx"]]
    noms = " / ".join(mails.MODELES_PAR_CLE[k]["label"] for k in mails.ETAPE_MODELES[sug["step"]])
    st.info(f"✉️ **{r_s['NOM']} {r_s['PRENOM']}** : étape « {LABELS[sug['step']]} » franchie. "
            f"Mail à envoyer : {noms}.")
    sb1, sb2, _ = st.columns([1, 1, 4])
    if sb1.button("✉️ Préparer ce mail", key="sug_go", type="primary"):
        aller_au_mail(sug["idx"], sug["step"])
    if sb2.button("Ignorer", key="sug_no"):
        st.session_state.pop("suggest", None)
        st.rerun()


n_mails = int((computed["MAIL_A_FAIRE"] != "").sum())
if n_mails:
    st.info(f"✉️ {n_mails} dossier(s) avec un mail à envoyer (étape franchie récemment) — "
            "détail dans le tableau de bord, ou dans la fiche du client.")


def mail_modele_ui(idx, r, modele, fichier):
    """Écran d'un mail construit à partir d'un modèle Outlook (.oft)."""
    cle = modele["key"]
    try:
        oft = load_oft(str(fichier), fichier.stat().st_mtime)
    except Exception as e:
        st.error(f"Impossible de lire le modèle « {fichier.name} » : {e}")
        return

    etape = modele.get("etape")
    if etape:
        st.caption(f"Mail lié à l'étape « {LABELS[etape]} » — "
                   + ("✅ étape franchie" if r[etape] else "⏳ étape pas encore cochée"))
    if modele["dest"] == "interne":
        st.info("Ce mail part vers le site de livraison (adresses du modèle), pas vers le client.")
    elif not r["EMAIL"]:
        st.warning("Pas d'adresse mail pour ce client : le champ « À » est vide. "
                   "Tu peux la saisir ci-dessous ou dans la fiche client.")

    c1, c2 = st.columns(2)
    civ = c1.radio("Civilité du client", ["Monsieur", "Madame"], horizontal=True,
                   key=f"civ_{idx}")
    extra = {}
    for nom, libelle, options in modele.get("champs", []):
        if options:
            extra[nom] = c2.selectbox(libelle, options, key=f"chp_{cle}_{nom}_{idx}")
        else:
            extra[nom] = c2.text_input(libelle, key=f"chp_{cle}_{nom}_{idx}")

    vals = mails.valeurs_client(r, civ, extra)
    prep = mails.preparer(modele, oft, vals)
    sk = f"{idx}_{cle}_{civ}_" + "_".join(extra.values())

    to = st.text_input("À", value=prep["to"], key=f"to_{sk}")
    d1c, d2c = st.columns(2)
    cc = d1c.text_input("Cc", value=prep["cc"], key=f"cc_{sk}")
    bcc = d2c.text_input("Cci (copie cachée)", value=prep["bcc"], key=f"bcc_{sk}")
    subject = st.text_input("Objet", value=prep["sujet"], key=f"suj_{sk}")

    for champ, valeur in (("À", to), ("Cc", cc), ("Cci", bcc)):
        faux = [a for a in re.split(r"[;,]", valeur) if a.strip() and not is_valid_email(a)]
        if faux:
            st.warning(f"{champ} : adresse(s) qui semblent invalides : {', '.join(faux)}")
    reste = mails.reste_a_completer(subject, prep["html"])
    if reste:
        st.warning("Il reste du texte d'exemple à compléter (dans Outlook, après ouverture du "
                   f"brouillon) : {', '.join(reste)}")

    inline = [a for a in oft["attachments"] if a["inline"]]
    with st.expander("👁️ Aperçu du mail", expanded=True):
        components.html(mails.html_apercu(prep["html"], inline), height=520, scrolling=True)
    st.caption("Le texte se modifie directement dans Outlook, une fois le brouillon ouvert.")

    st.markdown("**Pièces jointes**")
    pj_modele = [a for a in oft["attachments"] if not a["inline"] and not a["cid"]]
    choix_modele = []
    if pj_modele:
        noms_modele = [a["name"] for a in pj_modele]
        choix_modele = st.multiselect("Pièces jointes déjà dans le modèle", noms_modele,
                                      default=noms_modele, key=f"pjm_{cle}")
    pj_files = list_pj()
    defaut = [p.name for p in pj_files if "attestation" in mails.slug(p.name)]
    choix_pj = st.multiselect("Fichiers du dossier « pieces_jointes »",
                              [p.name for p in pj_files], default=defaut, key=f"pjd_{cle}")
    extra_files = st.file_uploader("Ajouter d'autres fichiers (facultatif)",
                                   accept_multiple_files=True, key=f"pju_{cle}")
    pieces = [(a["name"], a["data"]) for a in pj_modele if a["name"] in choix_modele]
    pieces += [(p.name, p.read_bytes()) for p in pj_files if p.name in choix_pj]
    pieces += [(f.name, f.getvalue()) for f in extra_files]
    if "attestation de livraison" in mails.html_vers_texte(prep["html"]).lower() and not pieces:
        st.warning("Le texte parle d'une attestation de livraison jointe : pense à l'ajouter "
                   "(dossier « pieces_jointes » ou ci-dessus).")

    eml = mails.build_eml_html(to, cc, bcc, subject, prep["html"], inline, pieces)
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{r['NOM']}_{r['IMMAT']}").strip("_") or "client"
    st.link_button(
        "🌐 Ouvrir un nouveau message dans Outlook web (destinataires et objet remplis)",
        outlook_web_url(to, cc, bcc, subject), use_container_width=True,
    )
    st.caption("Outlook web : colle ensuite le texte (clique dans l'aperçu, Ctrl+A puis Ctrl+C, "
               "puis Ctrl+V dans le message) et ajoute les pièces jointes à la main. "
               "Le fichier .eml, lui, demande Outlook installé sur le PC.")
    e1, e2 = st.columns(2)
    e1.download_button(
        "📨 Télécharger le brouillon Outlook", data=eml, file_name=f"{cle}_{safe}.eml",
        mime="message/rfc822", type="primary", use_container_width=True,
        help="Ouvre le fichier téléchargé : le mail s'affiche dans Outlook, prêt à être relu et envoyé.",
        key=f"dl_{sk}",
    )
    if e2.button("✅ Noter ce mail comme envoyé", use_container_width=True, key=f"noter_{sk}"):
        noter_mail(st.session_state.df, idx, cle)
        persist()
        st.session_state["flash_mail"] = (
            f"✅ Mail « {modele['label']} » noté pour {r['NOM']} {r['PRENOM']}.")
        st.rerun()
    deja = [d for k_, d in mails.journal_lire(r["MAILS"]) if k_ == cle]
    if deja:
        st.caption(f"Déjà noté pour ce client le : {', '.join(deja)}.")


# ----------------------------------------------------------------------------
# Onglets
# ----------------------------------------------------------------------------
tab_suivi, tab_fiche, tab_new, tab_mail, tab_dash, tab_gestion = st.tabs(
    ["📋 Suivi", "👤 Fiche client", "➕ Nouveau client", "✉️ Mail",
     "📊 Tableau de bord", "🗑️ Supprimer"]
)

# ---------------------------- Suivi -----------------------------------------
with tab_suivi:
    for msg in st.session_state.pop("toasts", []):
        st.warning(msg)

    c1, c2, c3 = st.columns([2, 2, 2])
    search = c1.text_input("🔎 Recherche (nom, prénom, châssis, immat, mail, tél.)", "")
    steps_filter = c2.multiselect(
        "Prochaine étape",
        options=[LABELS[s] for s in PROGRESS_STEPS] + [DONE],
        placeholder="Toutes",
    )
    statut_view = c3.radio("Afficher", ["En cours", "Annulés / perdus", "Tous"], horizontal=True)

    t1, t2, t3 = st.columns(3)
    hide_done = t1.toggle("Masquer les terminés", value=False)
    only_blocked = t2.toggle(f"Bloqués depuis plus de {stale_days} jours", value=False)
    only_relance = t3.toggle("À relancer (aujourd'hui ou en retard)", value=False)

    mask = pd.Series(True, index=computed.index)
    if statut_view == "En cours":
        mask &= actif_mask
    elif statut_view == "Annulés / perdus":
        mask &= ~actif_mask
    if search.strip():
        q = search.strip().lower()
        mask &= computed[INFO_COLS].apply(
            lambda col: col.str.lower().str.contains(q, regex=False)
        ).any(axis=1)
    if steps_filter:
        mask &= computed["PROCHAINE ÉTAPE"].isin(steps_filter)
    if hide_done:
        mask &= computed["PROCHAINE ÉTAPE"] != DONE
    if only_blocked:
        mask &= computed["JOURS_BLOQUE"] > stale_days
    if only_relance:
        mask &= computed["RELANCE_DUE"]

    view = computed[mask]
    st.caption(f"{len(view)} dossier(s) affiché(s) sur {len(computed)}")

    edit_cols = CORE_COLS + STEPS
    computed_cols = ["PROGRESSION", "PROCHAINE ÉTAPE", "JOURS_BLOQUE", "RELANCE_LE"]
    column_config = {
        "NOM": st.column_config.TextColumn("Nom"),
        "PRENOM": st.column_config.TextColumn("Prénom"),
        "CHASSY": st.column_config.TextColumn("Châssis"),
        "IMMAT": st.column_config.TextColumn("Immat"),
        "PROGRESSION": st.column_config.ProgressColumn(
            "Progression", min_value=0, max_value=100, format="%d%%"
        ),
        "PROCHAINE ÉTAPE": st.column_config.TextColumn("Prochaine étape"),
        "JOURS_BLOQUE": st.column_config.NumberColumn("Sans avancée (j)", format="%d"),
        "RELANCE_LE": st.column_config.DateColumn("À rappeler le", format=DATE_FMT),
    }
    for s in STEPS:
        column_config[s] = st.column_config.CheckboxColumn(
            LABELS[s] + (" (info)" if s in INFO_STEPS else ""),
            help="Information sur la commande : ne compte pas dans la progression."
            if s in INFO_STEPS else None,
        )

    ordered = CORE_COLS + computed_cols + PROGRESS_STEPS + INFO_STEPS
    edited = st.data_editor(
        view[ordered],
        column_config=column_config,
        disabled=computed_cols,
        hide_index=True,
        use_container_width=True,
        num_rows="fixed",
        height=min(600, 80 + 35 * max(len(view), 1)),
        # la clé dépend des lignes affichées : changer de filtre ne réapplique
        # pas des modifications à la mauvaise ligne
        key=f"editor_{abs(hash(tuple(view.index))) % 10**8}",
    )

    cur = edited[edit_cols].copy()
    cur[CORE_COLS] = cur[CORE_COLS].fillna("")
    old = view[edit_cols]
    if not frames_equal(cur, old):
        new = cur.copy()
        msgs = []
        for i in new.index:
            new.at[i, "NOM"] = clean_text(new.at[i, "NOM"])
            new.at[i, "PRENOM"] = clean_text(new.at[i, "PRENOM"])
            label = f"{new.at[i, 'NOM']} {new.at[i, 'PRENOM']}".strip()
            for col, fn, nom_col in (("IMMAT", norm_immat, "L'immat"),
                                     ("CHASSY", norm_chassis, "Le châssis")):
                if new.at[i, col] != old.at[i, col]:
                    val, warn = fn(new.at[i, col])
                    new.at[i, col] = val
                    if warn:
                        msgs.append(f"{label} : {warn}")
                    dup = find_duplicates(
                        df, val if col == "IMMAT" else "", val if col == "CHASSY" else "", exclude=i
                    )
                    if not dup.empty:
                        d = dup.iloc[0]
                        msgs.append(f"{label} : {nom_col} est déjà utilisé par {d['NOM']} {d['PRENOM']}.")
        if not frames_equal(new, old):  # (évite une boucle si la correction ne change rien)
            for i in new.index:
                for s in STEPS:
                    if bool(new.at[i, s]) != bool(old.at[i, s]):
                        set_step(st.session_state.df, i, s, bool(new.at[i, s]))
                        if new.at[i, s]:
                            suggere_mail(i, s)
            st.session_state.df.loc[new.index, CORE_COLS] = new[CORE_COLS]
            persist()
            if msgs:
                st.session_state["toasts"] = msgs
            st.rerun()

    b1, b2, _ = st.columns([1, 1, 4])
    if b1.button("💾 Enregistrer", type="primary"):
        try:
            save_to_excel(st.session_state.df, path)
            st.success("Enregistré dans le fichier Excel.")
        except Exception as e:
            st.error(f"Sauvegarde impossible : {e}")
    b2.download_button(
        "⬇️ Télécharger",
        data=excel_bytes(st.session_state.df),
        file_name="clients.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ---------------------------- Fiche client ----------------------------------
with tab_fiche:
    st.subheader("Fiche client")

    flash_fiche = st.session_state.pop("flash_fiche", None)
    if flash_fiche:
        st.success(flash_fiche)

    if df.empty:
        st.info("Aucun client dans le tableau pour le moment.")
    else:
        fiche_labels = {i: client_label(r) for i, r in df.iterrows()}
        fidx = st.selectbox(
            "Client",
            options=list(fiche_labels),
            format_func=fiche_labels.get,
            index=None,
            placeholder="Tape un nom, une immat ou un châssis…",
            key="fiche_client",
        )

        if fidx is not None:
            r = df.loc[fidx]
            c = computed.loc[fidx]
            annule = r["STATUT"] == STATUT_ANNULE
            today = pd.Timestamp(today_fr())

            # ---- En-tête ----
            st.markdown(f"### {r['NOM']} {r['PRENOM']}")
            coords = " · ".join(x for x in [r["TELEPHONE"], r["EMAIL"]] if x)
            if coords:
                st.caption(coords)
            pct = int(c["PROGRESSION"])
            st.progress(pct, text=f"{pct} % — prochaine étape : {c['PROCHAINE ÉTAPE']}")
            if annule:
                motif_txt = f" — {r['MOTIF_ANNULATION']}" if r["MOTIF_ANNULATION"] else ""
                st.error(f"🚫 Dossier annulé / perdu{motif_txt}")
            else:
                if pd.notna(c["JOURS_BLOQUE"]) and c["JOURS_BLOQUE"] > stale_days:
                    st.warning(f"⏳ Aucune avancée depuis {int(c['JOURS_BLOQUE'])} jours.")
                if bool(c["RELANCE_DUE"]):
                    st.warning(f"📞 Relance prévue le {fdate(r['RELANCE_LE'])}.")
            infos = []
            if pd.notna(r["DERNIER_CONTACT"]):
                infos.append(f"Dernier contact : {fdate(r['DERNIER_CONTACT'])}")
            if pd.notna(r["RELANCE_LE"]) and not bool(c["RELANCE_DUE"]):
                infos.append(f"Relance prévue le {fdate(r['RELANCE_LE'])}")
            if infos:
                st.caption(" · ".join(infos))

            # ---- Actions rapides pendant l'appel ----
            q1, q2, q3, q4 = st.columns(4)
            quick = None
            if q1.button("📞 Contacté aujourd'hui", key=f"q1_{fidx}", use_container_width=True):
                quick = ("contact", None)
            if q2.button("⏰ Rappeler demain", key=f"q2_{fidx}", use_container_width=True):
                quick = ("later", 1)
            if q3.button("⏰ Rappeler dans 3 jours", key=f"q3_{fidx}", use_container_width=True):
                quick = ("later", 3)
            if q4.button("⏰ Rappeler dans 1 semaine", key=f"q4_{fidx}", use_container_width=True):
                quick = ("later", 7)
            if quick:
                d2 = st.session_state.df
                d2.at[fidx, "DERNIER_CONTACT"] = today
                if quick[0] == "later":
                    when = today + pd.Timedelta(days=quick[1])
                    d2.at[fidx, "RELANCE_LE"] = when
                    msg_q = f"✅ Contact noté, relance fixée au {fdate(when)}."
                else:
                    if pd.notna(r["RELANCE_LE"]) and r["RELANCE_LE"] <= today:
                        d2.at[fidx, "RELANCE_LE"] = pd.NaT  # relance faite
                    msg_q = "✅ Contact du jour noté."
                persist()
                st.session_state["flash_fiche"] = msg_q
                st.rerun()

            left, right = st.columns(2)

            # ---- Étapes (enregistrées dès que tu coches) ----
            with left:
                st.markdown("**Étapes** (enregistrées dès que tu coches)")
                for s in PROGRESS_STEPS:
                    done = bool(r[s])
                    d_cur = r[date_col(s)]
                    a, b = st.columns([3, 2])
                    sk = f"{fidx}_{s}_{done}_{fdate(d_cur)}"
                    new_done = a.checkbox(LABELS[s], value=done, key=f"chk_{sk}")
                    if done and pd.isna(d_cur):
                        b.caption("date inconnue")
                        if b.button("📅 Dater aujourd'hui", key=f"dt_{sk}"):
                            st.session_state.df.at[fidx, date_col(s)] = today
                            persist()
                            st.rerun()
                        new_date = None
                        shown = None
                    else:
                        shown = d_cur.date() if pd.notna(d_cur) else today.date()
                        new_date = b.date_input(
                            LABELS[s], value=shown, key=f"dt_{sk}", format=DATE_FMT,
                            disabled=not done, label_visibility="collapsed",
                        )
                    if new_done != done:
                        set_step(st.session_state.df, fidx, s, new_done)
                        if new_done:
                            suggere_mail(fidx, s)
                        persist()
                        st.rerun()
                    elif done and new_date is not None and new_date != shown:
                        st.session_state.df.at[fidx, date_col(s)] = pd.Timestamp(new_date)
                        persist()
                        st.rerun()

                # Information (hors progression)
                proche = bool(r["VEHICULE_PROCHE"])
                new_proche = st.checkbox(
                    "Commande pour un proche", value=proche, key=f"proche_{fidx}_{proche}",
                    help="Information sur la commande : elle ne compte pas dans la progression.",
                )
                if new_proche != proche:
                    st.session_state.df.at[fidx, "VEHICULE_PROCHE"] = new_proche
                    persist()
                    st.rerun()

                # Mails liés aux étapes
                st.markdown("**✉️ Mails**")
                ref_today = pd.Timestamp(today_fr())
                lignes = 0
                for s in mails.ETAPE_MODELES:
                    if not bool(r[s]):
                        continue
                    lignes += 1
                    fait = mail_deja_note(r, s)
                    m1c, m2c = st.columns([3, 2])
                    m1c.write(f"{LABELS[s]} : " + ("✅ mail noté" if fait else "✉️ mail à envoyer"))
                    if m2c.button("Préparer" if not fait else "Refaire", key=f"mailgo_{fidx}_{s}"):
                        aller_au_mail(fidx, s)
                if not lignes:
                    st.caption("Aucun mail à prévoir pour l'instant.")
                histo = mails.journal_lire(r["MAILS"])
                if histo:
                    st.caption("Mails notés : " + " · ".join(
                        f"{mails.MODELES_PAR_CLE[k]['label'] if k in mails.MODELES_PAR_CLE else k} ({d})"
                        for k, d in histo))

            # ---- Informations, notes, relance ----
            with right:
                st.markdown("**Informations**")
                sig = rowkey(r, INFO_COLS + ["NOTES", "CENTRE"])

                def k(name):
                    return f"fiche_{name}_{fidx}_{sig}"

                a, b = st.columns(2)
                f_nom = a.text_input("Nom", value=r["NOM"], key=k("nom"))
                f_prenom = b.text_input("Prénom", value=r["PRENOM"], key=k("prenom"))
                f_immat = a.text_input("Immat", value=r["IMMAT"], key=k("immat"))
                f_chassy = b.text_input("Châssis", value=r["CHASSY"], key=k("chassy"))
                f_tel = a.text_input("Téléphone", value=r["TELEPHONE"], key=k("tel"))
                f_email = b.text_input("Email", value=r["EMAIL"], key=k("email"))
                centres_opts = [""] + list(CENTRES)
                f_centre = st.selectbox(
                    "Centre de livraison", centres_opts,
                    index=centres_opts.index(r["CENTRE"]) if r["CENTRE"] in centres_opts else 0,
                    format_func=lambda x: x or "— non précisé —", key=k("centre"),
                    help="Sert à choisir le bon mail de livraison.",
                )
                f_notes = st.text_area("Notes", value=r["NOTES"], height=150, key=k("notes"))

                st.markdown("**Suivi**")
                f_rel = optional_date("Relance prévue le", r["RELANCE_LE"],
                                      (today + pd.Timedelta(days=2)).date(),
                                      f"fiche_rel_{fidx}_{rowkey(r, ['RELANCE_LE'])}")
                f_lc = optional_date("Dernier contact le", r["DERNIER_CONTACT"], today.date(),
                                     f"fiche_lc_{fidx}_{rowkey(r, ['DERNIER_CONTACT'])}")

                ignore = st.checkbox(
                    "Enregistrer même si le format de l'immat ou du châssis est inhabituel",
                    key=k("ign"),
                )
                if st.button("💾 Enregistrer la fiche", type="primary", key=k("save")):
                    errors, warns = [], []
                    nom_v, prenom_v = f_nom.strip(), f_prenom.strip()
                    if not (nom_v and prenom_v):
                        errors.append("Le nom et le prénom sont obligatoires.")
                    immat_v, w = norm_immat(f_immat)
                    if w:
                        warns.append(w)
                    chassy_v, w = norm_chassis(f_chassy)
                    if w:
                        warns.append(w)
                    email_v = f_email.strip()
                    if email_v and not is_valid_email_basic(email_v):
                        errors.append("L'adresse mail ne semble pas valide.")
                    dup = find_duplicates(df, immat_v, chassy_v, exclude=fidx)
                    if not dup.empty:
                        d = dup.iloc[0]
                        errors.append(f"Cette immat ou ce châssis est déjà utilisé par {d['NOM']} {d['PRENOM']}.")
                    if warns and not ignore:
                        errors += warns + ["Corrige, ou coche « Enregistrer même si le format… » puis réessaie."]
                    if errors:
                        for e in errors:
                            st.error(e)
                    else:
                        d2 = st.session_state.df
                        d2.at[fidx, "NOM"] = nom_v
                        d2.at[fidx, "PRENOM"] = prenom_v
                        d2.at[fidx, "IMMAT"] = immat_v
                        d2.at[fidx, "CHASSY"] = chassy_v
                        d2.at[fidx, "EMAIL"] = email_v
                        d2.at[fidx, "TELEPHONE"] = norm_phone(f_tel)
                        d2.at[fidx, "NOTES"] = f_notes.strip()
                        d2.at[fidx, "CENTRE"] = f_centre
                        d2.at[fidx, "RELANCE_LE"] = f_rel
                        d2.at[fidx, "DERNIER_CONTACT"] = f_lc
                        persist()
                        st.session_state["flash_fiche"] = "✅ Fiche enregistrée."
                        st.rerun()

            # ---- Annulation / réactivation ----
            st.divider()
            if annule:
                if st.button("♻️ Réactiver ce dossier", key=f"react_{fidx}"):
                    st.session_state.df.at[fidx, "STATUT"] = STATUT_ACTIF
                    st.session_state.df.at[fidx, "MOTIF_ANNULATION"] = ""
                    persist()
                    st.session_state["flash_fiche"] = "♻️ Dossier réactivé."
                    st.rerun()
            else:
                with st.expander("🚫 Annuler / marquer ce dossier comme perdu"):
                    motif = st.text_input("Motif (facultatif)", key=f"motif_{fidx}")
                    if st.button("Confirmer l'annulation", key=f"cancel_{fidx}"):
                        st.session_state.df.at[fidx, "STATUT"] = STATUT_ANNULE
                        st.session_state.df.at[fidx, "MOTIF_ANNULATION"] = motif.strip()
                        persist()
                        st.session_state["flash_fiche"] = "🚫 Dossier marqué comme annulé / perdu."
                        st.rerun()

# ---------------------------- Nouveau client ---------------------------------
with tab_new:
    st.subheader("Saisir un nouveau client")

    # Message de confirmation conservé après le rechargement de la page
    flash = st.session_state.pop("flash", None)
    if flash:
        st.success(flash)

    with st.form("new_client", clear_on_submit=True):
        st.markdown("**Informations client**")
        a, b = st.columns(2)
        nom = a.text_input("Nom *")
        prenom = b.text_input("Prénom *")
        chassy = a.text_input("Châssis (17 caractères)")
        immat = b.text_input("Immat (ex. AB-123-CD)")
        email = a.text_input("Adresse mail du client")
        tel = b.text_input("Téléphone")

        centres_new = [""] + list(CENTRES)
        new_centre = a.selectbox("Centre de livraison (facultatif)", centres_new,
                                 format_func=lambda x: x or "— non précisé —")
        new_proche = b.checkbox("Commande pour un proche (information, hors progression)")

        st.markdown("**Étapes déjà réalisées** (laisse décoché ce qui reste à faire)")
        step_cols = st.columns(3)
        new_steps = {}
        for i, s in enumerate(PROGRESS_STEPS):
            new_steps[s] = step_cols[i % 3].checkbox(LABELS[s], key=f"new_{s}")

        ignore_new = st.checkbox("Ajouter même si le format de l'immat ou du châssis est inhabituel")
        submitted = st.form_submit_button("➕ Ajouter au tableau", type="primary")

    if submitted:
        nom, prenom, email = nom.strip(), prenom.strip(), email.strip()
        immat_v, w1 = norm_immat(immat)
        chassy_v, w2 = norm_chassis(chassy)
        warns = [w for w in (w1, w2) if w]
        dup = find_duplicates(df, immat_v, chassy_v)
        if not (nom and prenom):
            st.warning("Le nom et le prénom sont obligatoires.")
        elif email and not is_valid_email_basic(email):
            st.warning("L'adresse mail ne semble pas valide. Rien n'a été ajouté.")
        elif not dup.empty:
            d = dup.iloc[0]
            st.warning(
                f"Un client avec cette immat ou ce châssis existe déjà : "
                f"{d['NOM']} {d['PRENOM']}. Rien n'a été ajouté."
            )
        elif warns and not ignore_new:
            for w in warns:
                st.warning(w)
            st.warning("Rien n'a été ajouté. Corrige la saisie, ou coche « Ajouter même si le "
                       "format… » et réessaie.")
        else:
            row = {c: "" for c in df.columns}
            for c in DATE_COLS:
                row[c] = pd.NaT
            row.update(NOM=nom, PRENOM=prenom, CHASSY=chassy_v, IMMAT=immat_v,
                       EMAIL=email, TELEPHONE=norm_phone(tel), STATUT=STATUT_ACTIF)
            row.update(CENTRE=new_centre, VEHICULE_PROCHE=bool(new_proche))
            for s in PROGRESS_STEPS:
                row[s] = bool(new_steps[s])
                row[date_col(s)] = pd.Timestamp(today_fr()) if new_steps[s] else pd.NaT
            st.session_state.df = normalize(
                pd.concat([df, pd.DataFrame([row])], ignore_index=True)
            )
            persist()
            st.session_state["flash"] = f"✅ {nom} {prenom} a été ajouté au tableau."
            st.rerun()

# ---------------------------- Mail -------------------------------------------
with tab_mail:
    st.subheader("Préparer un mail")

    # Arrivée depuis le bandeau « mail à envoyer » ou depuis la fiche : on présélectionne
    pend = st.session_state.pop("mail_pending", None)
    if pend:
        st.session_state["mail_client"], st.session_state["mail_modele"] = pend

    flash_mail = st.session_state.pop("flash_mail", None)
    if flash_mail:
        st.success(flash_mail)

    trouves = mails.trouver_fichiers(MODELES_DIR)
    dispos = [m for m in mails.MODELES if m.get("builtin") or m["key"] in trouves["trouves"]]
    fichiers_par_cle = dict(trouves["trouves"])
    for f in trouves["autres"]:
        m_libre = mails.modele_libre(f)
        dispos.append(m_libre)
        fichiers_par_cle[m_libre["key"]] = f
    par_cle = {m["key"]: m for m in dispos}
    if trouves["manquants"]:
        with st.expander(f"⚠️ {len(trouves['manquants'])} modèle(s) Outlook introuvable(s)"):
            st.write(
                "Dépose les fichiers .oft dans le dossier « modeles » (à côté de suivi.py) : "
                + ", ".join(mails.MODELES_PAR_CLE[k]["label"] for k in trouves["manquants"]) + "."
            )

    if df.empty:
        st.info("Aucun client dans le tableau pour le moment.")
    else:
        mail_labels = {i: client_label(r_) for i, r_ in df.iterrows()}
        if st.session_state.get("mail_client") not in mail_labels:
            st.session_state["mail_client"] = None
        if st.session_state.get("mail_modele") not in par_cle:
            st.session_state["mail_modele"] = None

        m1c, m2c = st.columns(2)
        idx = m1c.selectbox(
            "Client",
            options=list(mail_labels),
            format_func=mail_labels.get,
            index=None,
            placeholder="Choisis un client (tu peux taper pour chercher)…",
            key="mail_client",
        )

        def modele_label(k_):
            m_ = par_cle[k_]
            return m_["label"] + (f"  ·  étape « {LABELS[m_['etape']]} »" if m_.get("etape") else "")

        cle = m2c.selectbox(
            "Modèle de mail",
            options=[m["key"] for m in dispos],
            format_func=modele_label,
            index=None,
            placeholder="Choisis un modèle…",
            key="mail_modele",
        )

        if idx is not None and cle is None:
            todo = [LABELS[s] for s in mails_a_envoyer(df.loc[idx], pd.Timestamp(today_fr()))]
            if todo:
                st.info("✉️ Étape(s) franchie(s) sans mail noté pour ce client : " + ", ".join(todo) + ".")

        if idx is not None and cle is not None:
            r = df.loc[idx]
            if cle == "documents":

                c1, c2 = st.columns(2)
                centre_opts = [TOUS_CENTRES] + list(CENTRES)
                centre = c1.selectbox(
                    "Centre de livraison", centre_opts,
                    index=centre_opts.index(r["CENTRE"]) if r["CENTRE"] in centre_opts else 0,
                    key=f"doc_centre_{idx}",
                )
                avec_proche = c2.checkbox(
                    "Inclure la partie « commande pour un proche »",
                    value=bool(r["VEHICULE_PROCHE"]),
                    key=f"doc_proche_{idx}",
                    help="Coché d'après l'information « commande pour un proche » du dossier.",
                )

                to = st.text_input("Adresse mail du client", value=r["EMAIL"], key=f"mail_to_{idx}")
                if to and not is_valid_email(to):
                    st.warning("Cette adresse mail ne semble pas valide.")
                if to.strip() != r["EMAIL"] and is_valid_email(to):
                    if st.button("💾 Enregistrer cette adresse dans le tableau"):
                        st.session_state.df.at[idx, "EMAIL"] = to.strip()
                        persist()
                        st.session_state["flash_mail"] = "✅ Adresse mail enregistrée."
                        st.rerun()
                if not r["IMMAT"]:
                    st.warning(
                        "Pas d'immatriculation pour ce client : la référence du virement restera "
                        "à compléter dans le texte du mail."
                    )

                subject = st.text_input("Objet", value=mail_subject(r["IMMAT"]),
                                        key=f"mail_subj_{idx}")
                # La clé change quand le centre ou l'option "proche" change : le texte est
                # alors régénéré. Tant qu'elles ne changent pas, tes retouches sont conservées.
                body = st.text_area(
                    "Texte du mail (modifiable avant l'envoi)",
                    value=mail_body(r["NOM"], r["PRENOM"], r["IMMAT"], centre, avec_proche),
                    height=480,
                    key=f"mail_body_{idx}_{centre}_{avec_proche}",
                )

                st.markdown("**Pièces jointes**")
                pj_files = list_pj()
                chosen = st.multiselect(
                    "Fichiers du dossier « pieces_jointes »",
                    options=[p.name for p in pj_files],
                    default=[p.name for p in pj_files],
                )
                extra = st.file_uploader("Ajouter d'autres fichiers (facultatif)",
                                         accept_multiple_files=True)
                if not pj_files and not extra:
                    st.info(
                        "Aucune pièce jointe. Dépose le mandat vierge et le RIB dans un dossier "
                        "« pieces_jointes » à côté de ce script, ou ajoute-les ci-dessus. "
                        "N'y mets jamais de documents personnels de clients."
                    )

                attachments = [(p.name, p.read_bytes()) for p in pj_files if p.name in chosen]
                attachments += [(f.name, f.getvalue()) for f in extra]

                eml = build_eml(to.strip(), subject, body, attachments)
                safe = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{r['NOM']}_{r['IMMAT']}").strip("_") or "client"

                st.link_button(
                    "🌐 Ouvrir un nouveau message dans Outlook web (destinataire et objet remplis)",
                    outlook_web_url(to, "", "", subject), use_container_width=True,
                )
                st.caption("Outlook web : copie le texte avec le bloc « Copier le texte à la main » "
                           "ci-dessous, puis ajoute les pièces jointes à la main.")
                d1, d2c = st.columns(2)
                d1.download_button(
                    "📨 Télécharger le brouillon Outlook",
                    data=eml,
                    file_name=f"mail_{safe}.eml",
                    mime="message/rfc822",
                    type="primary",
                    use_container_width=True,
                    help="Ouvre le fichier téléchargé : le mail s'affiche dans Outlook, "
                         "prêt à être relu et envoyé.",
                )
                if d2c.button("✅ Noter comme envoyé (et cocher « BDC envoyé »)",
                              use_container_width=True):
                    if not r["BDC_ENVOYE"]:
                        set_step(st.session_state.df, idx, "BDC_ENVOYE", True)
                    noter_mail(st.session_state.df, idx, "documents")
                    persist()
                    st.session_state["flash_mail"] = (
                        f"✅ Mail noté et « BDC envoyé » coché pour {r['NOM']} {r['PRENOM']}.")
                    st.rerun()
                if r["BDC_ENVOYE"]:
                    st.caption("« BDC envoyé » est déjà coché pour ce client.")

                with st.expander("Le brouillon ne s'ouvre pas ? Copier le texte à la main"):
                    st.code(body, language=None)
            else:
                mail_modele_ui(idx, r, par_cle[cle], fichiers_par_cle[cle])

# ---------------------------- Tableau de bord --------------------------------
with tab_dash:
    actifs = computed[actif_mask]
    total = len(actifs)
    termines = int((actifs["PROCHAINE ÉTAPE"] == DONE).sum())
    bloques = int((actifs["JOURS_BLOQUE"] > stale_days).sum())

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Dossiers en cours", total)
    m2.metric("Terminés", termines)
    m3.metric(f"Bloqués > {stale_days} j", bloques)
    m4.metric("Relances à faire", n_relances)
    m5.metric("Progression moyenne", f"{actifs['PROGRESSION'].mean():.0f}%" if total else "—")
    st.caption(f"{int((~actif_mask).sum())} dossier(s) annulé(s) / perdu(s), non comptés ci-dessus.")

    st.subheader("Dossiers en attente par étape")
    pending = pd.DataFrame(
        {"Étape": [LABELS[s] for s in PROGRESS_STEPS],
         "À faire": [int((~df.loc[actif_mask, s]).sum()) for s in PROGRESS_STEPS]}
    ).set_index("Étape")
    st.bar_chart(pending)

    st.subheader("Cas à surveiller")
    show_cols = CORE_COLS
    alerts = {
        f"Mails à envoyer (étape franchie depuis {MAIL_RAPPEL_JOURS} jours ou moins)": (
            computed[computed["MAIL_A_FAIRE"] != ""],
            ["NOM", "PRENOM", "IMMAT", "MAIL_A_FAIRE"],
        ),
        f"Bloqués depuis plus de {stale_days} jours": (
            computed[computed["JOURS_BLOQUE"] > stale_days],
            ["NOM", "PRENOM", "IMMAT", "PROCHAINE ÉTAPE", "JOURS_BLOQUE"],
        ),
        "Relances à faire": (
            computed[computed["RELANCE_DUE"]],
            ["NOM", "PRENOM", "IMMAT", "TELEPHONE", "RELANCE_LE", "NOTES"],
        ),
        "BDC signé mais pas de paiement": (
            computed[df["BDC_SIGNE"] & ~df["PAIEMENT"] & actif_mask], show_cols),
        "Payé mais pas de facture": (
            computed[df["PAIEMENT"] & ~df["FACTURE_DCSNT"] & actif_mask], show_cols),
        "Facturé mais pas de carte grise": (
            computed[df["FACTURE_DCSNT"] & ~df["CARTE_GRISE"] & actif_mask], show_cols),
        "BDC envoyé mais pas signé": (
            computed[df["BDC_ENVOYE"] & ~df["BDC_SIGNE"] & actif_mask], show_cols),
    }
    for title, (sub, cols) in alerts.items():
        with st.expander(f"{title} ({len(sub)})"):
            if len(sub):
                st.dataframe(
                    sub[cols],
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        "JOURS_BLOQUE": st.column_config.NumberColumn("Sans avancée (j)", format="%d"),
                        "RELANCE_LE": st.column_config.DateColumn("À rappeler le", format=DATE_FMT),
                        "MAIL_A_FAIRE": st.column_config.TextColumn("Mail lié à l'étape"),
                    },
                )
            else:
                st.write("Aucun dossier concerné.")

# ---------------------------- Supprimer --------------------------------------
with tab_gestion:
    st.subheader("Supprimer des clients")
    st.caption("Pour un dossier perdu, préfère « Annuler » dans la fiche client : "
               "il sort de ta liste mais reste dans l'historique.")
    labels = {i: client_label(r) for i, r in df.iterrows()}
    to_delete = st.multiselect("Clients à supprimer", options=list(labels), format_func=labels.get)
    confirm = st.checkbox("Je confirme la suppression")
    if st.button("🗑️ Supprimer", disabled=not (to_delete and confirm)):
        st.session_state.df = df.drop(index=to_delete).reset_index(drop=True)
        persist()
        st.rerun()
