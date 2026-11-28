"""Modèles de mails Outlook (.oft) : lecture, remplissage et brouillons .eml.

Ce fichier ne dépend pas de Streamlit : il est utilisé par suivi.py, mais peut aussi
être testé seul. Les modèles ne sont PAS recopiés dans le code : ils sont lus
directement dans les fichiers .oft déposés dans le dossier « modeles » (à côté de
suivi.py). Si tu modifies un modèle dans Outlook et que tu remplaces le fichier,
le programme utilisera la nouvelle version.
"""
import html as htmllib
import mimetypes
import re
import struct
import unicodedata
from email.message import EmailMessage
from pathlib import Path

# ----------------------------------------------------------------------------
# 1. Lecture d'un fichier .oft (format Outlook "OLE / compound file")
# ----------------------------------------------------------------------------
_FREE = 0xFFFFFFFA  # à partir de cette valeur : "fin de chaîne" / "libre" / etc.


class _CFB:
    """Lecteur minimal d'un fichier OLE : juste ce qu'il faut pour lire un .oft."""

    def __init__(self, data: bytes):
        if data[:8] != bytes.fromhex("D0CF11E0A1B11AE1"):
            raise ValueError("ce fichier n'est pas un modèle Outlook (.oft) valide")
        self.d = data
        self.ssz = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mssz = 1 << struct.unpack_from("<H", data, 0x20)[0]
        nfat = struct.unpack_from("<I", data, 0x2C)[0]
        dir_start = struct.unpack_from("<I", data, 0x30)[0]
        self.cutoff = struct.unpack_from("<I", data, 0x38)[0]
        minifat_start = struct.unpack_from("<I", data, 0x3C)[0]
        difat_start = struct.unpack_from("<I", data, 0x44)[0]
        ndifat = struct.unpack_from("<I", data, 0x48)[0]
        difat = list(struct.unpack_from("<109I", data, 0x4C))
        sec = difat_start
        for _ in range(ndifat):
            vals = struct.unpack_from(f"<{self.ssz // 4}I", data, self._off(sec))
            difat.extend(vals[:-1])
            sec = vals[-1]
        self.fat = []
        for s in [s for s in difat if s < _FREE][:nfat]:
            self.fat.extend(struct.unpack_from(f"<{self.ssz // 4}I", data, self._off(s)))
        raw = self._chain(dir_start)
        self.entries = []
        for i in range(len(raw) // 128):
            e = raw[i * 128:(i + 1) * 128]
            nlen = struct.unpack_from("<H", e, 0x40)[0]
            left, right, child = struct.unpack_from("<III", e, 0x44)
            self.entries.append(dict(
                name=e[:max(nlen - 2, 0)].decode("utf-16-le", "replace"),
                type=e[0x42], left=left, right=right, child=child,
                start=struct.unpack_from("<I", e, 0x74)[0],
                size=struct.unpack_from("<Q", e, 0x78)[0] & 0xFFFFFFFF,
            ))
        root = self.entries[0]
        self.ministream = self._chain(root["start"])[:root["size"]]
        self.minifat = []
        if minifat_start < _FREE:
            mf = self._chain(minifat_start)
            self.minifat = list(struct.unpack_from(f"<{len(mf) // 4}I", mf, 0))
        self.paths = {}
        self._walk(root["child"], "")

    def _off(self, sec):
        return (sec + 1) * self.ssz

    def _chain(self, start):
        out, sec, seen = [], start, set()
        while sec < _FREE and sec not in seen:
            seen.add(sec)
            out.append(self.d[self._off(sec):self._off(sec) + self.ssz])
            sec = self.fat[sec] if sec < len(self.fat) else 0xFFFFFFFE
        return b"".join(out)

    def _mini_chain(self, start):
        out, sec, seen = [], start, set()
        while sec < _FREE and sec not in seen:
            seen.add(sec)
            out.append(self.ministream[sec * self.mssz:(sec + 1) * self.mssz])
            sec = self.minifat[sec] if sec < len(self.minifat) else 0xFFFFFFFE
        return b"".join(out)

    def _walk(self, idx, prefix):
        if idx >= len(self.entries):
            return
        e = self.entries[idx]
        self._walk(e["left"], prefix)
        path = f"{prefix}/{e['name']}" if prefix else e["name"]
        self.paths[path] = idx
        if e["type"] == 1:  # dossier
            self._walk(e["child"], path)
        self._walk(e["right"], prefix)

    def read(self, path) -> bytes:
        e = self.entries[self.paths[path]]
        if e["type"] != 2:
            return b""
        if e["size"] < self.cutoff:
            return self._mini_chain(e["start"])[:e["size"]]
        return self._chain(e["start"])[:e["size"]]


def _text_prop(c: _CFB, base: str, tag: str):
    """Texte d'une propriété Outlook (unicode 001F, sinon 8 bits 001E)."""
    p = f"{base}__substg1.0_{tag}001F"
    if p in c.paths:
        return c.read(p).decode("utf-16-le", "replace").rstrip("\x00")
    p = f"{base}__substg1.0_{tag}001E"
    if p in c.paths:
        return c.read(p).decode("cp1252", "replace").rstrip("\x00")
    return None


def _decode_html(raw: bytes) -> str:
    head = raw[:2000].decode("ascii", "ignore").lower()
    m = re.search(r'charset=["\']?([a-z0-9_\-]+)', head)
    charset = (m.group(1) if m else "cp1252").replace("windows-1252", "cp1252")
    try:
        return raw.decode(charset)
    except Exception:
        return raw.decode("cp1252", "replace")


def read_oft(data: bytes) -> dict:
    """Lit un .oft. Retourne : subject, html, recipients [(type, adresse)], attachments."""
    c = _CFB(data)
    html = ""
    if "__substg1.0_10130102" in c.paths:
        html = _decode_html(c.read("__substg1.0_10130102"))
    elif "__substg1.0_1013001F" in c.paths:
        html = c.read("__substg1.0_1013001F").decode("utf-16-le", "replace").rstrip("\x00")

    recipients = []
    for p in sorted(c.paths):
        if "/" in p or not p.startswith("__recip_version1.0_#") or c.entries[c.paths[p]]["type"] != 1:
            continue
        base = p + "/"
        props = c.read(base + "__properties_version1.0") if base + "__properties_version1.0" in c.paths else b""
        rtype = None
        for off in range(8, len(props) - 15, 16):
            tag = struct.unpack_from("<I", props, off)[0]
            if tag == 0x0C150003:  # type de destinataire : 1 = À, 2 = Cc, 3 = Cci
                rtype = struct.unpack_from("<I", props, off + 8)[0]
        addr = _text_prop(c, base, "39FE") or _text_prop(c, base, "3003")
        if addr and "@" in addr:
            recipients.append(({1: "To", 2: "Cc", 3: "Bcc"}.get(rtype, "To"), addr.strip()))

    attachments = []
    for p in sorted(c.paths):
        if "/" in p or not p.startswith("__attach_version1.0_#") or c.entries[c.paths[p]]["type"] != 1:
            continue
        base = p + "/"
        name = _text_prop(c, base, "3707") or _text_prop(c, base, "3704") or "piece_jointe"
        cid = (_text_prop(c, base, "3712") or "").strip()
        mime = _text_prop(c, base, "370E") or mimetypes.guess_type(name)[0] or "application/octet-stream"
        dp = base + "__substg1.0_37010102"
        content = c.read(dp) if dp in c.paths else b""
        if content:
            attachments.append(dict(name=name, cid=cid, mime=mime, data=content,
                                    inline=bool(cid) and f"cid:{cid}" in html))
    return dict(subject=_text_prop(c, "", "0037") or "", html=html,
                recipients=recipients, attachments=attachments)


# ----------------------------------------------------------------------------
# 2. Les modèles : quel fichier, quelle étape, quels textes à remplacer
# ----------------------------------------------------------------------------
# "fichier"  : mot-clé cherché dans le nom du fichier .oft (sans accents ni majuscules)
# "etape"    : étape qui déclenche la suggestion de ce mail (None = mail manuel)
# "dest"     : "client" -> le mail part vers le client (son adresse est mise dans « À »)
#              "interne" -> le mail part vers les adresses du modèle (site de livraison...)
# "remplace" : liste (texte à trouver dans le modèle, texte à mettre à la place).
#              Variables : {immat} {vin} {client} {nom_prenom} {salut} {civ} {abrev}
#              {tel} {email} {marque} {mois}
# "champs"   : informations à saisir à la main avant de générer le mail
IMMAT_RE = ("[IMMATRICULATION]", "{immat}")

MODELES = [
    dict(key="documents", label="Documents à retourner (après envoi du BDC)", builtin=True,
         etape="BDC_ENVOYE", dest="client"),
    dict(key="accuse", label="Accusé de réception du BDC signé", fichier="accusation",
         etape="BDC_SIGNE", dest="client", civilite=True,
         sujet="Votre commande {immat} – accusé de réception du bon de commande", remplace=[]),
    dict(key="financement", label="Documents pour une demande de financement", fichier="financement",
         etape=None, dest="client", remplace=[]),
    dict(key="paiement", label="Confirmation de réception du paiement", fichier="confirmation_de_la_r",
         etape="PAIEMENT", dest="client",
         remplace=[("[Nom du client]", "{salut}"), ("[immatriculation]", "{immat}")]),
    dict(key="garantie", label="Garanties Spoticar Premium", fichier="garantie_spoticar",
         etape="GARANTIE_SPOTICAR", dest="client",
         champs=[("marque", "Marque / modèle du véhicule", None),
                 ("mois", "Durée de la garantie (mois)", ["12", "24"])],
         remplace=[("[Nom du client]", "{salut}"), ("[12 ou 24]", "{mois}"),
                   ("[Marque / Modèle]", "{marque}")]),
    dict(key="livraison_poissy", label="Information de livraison — POISSY", fichier="livraison_poissy",
         etape="CARTE_GRISE", dest="client", centre="POISSY", civilite=True,
         remplace=[("[XX-XXX-XX]", "{immat}")]),
    dict(key="livraison_sochaux", label="Information de livraison — SOCHAUX", fichier="livraison_sochaux",
         etape="CARTE_GRISE", dest="client", centre="SOCHAUX", civilite=True,
         remplace=[("XX-999-XX", "{immat}"), IMMAT_RE]),
    dict(key="livraison_hordain", label="Information de livraison — HORDAIN", fichier="livraison_hordain",
         etape="CARTE_GRISE", dest="client", centre="HORDAIN",
         remplace=[("HH-936-PW / VIN,", "{immat} / {vin},"), IMMAT_RE, ("[VIN]", "{vin}")]),
    dict(key="livraison_rennes", label="Livraison — mail au site de RENNES", fichier="livraison_rennes",
         etape="CARTE_GRISE", dest="interne", centre="RENNES",
         remplace=[("M.<b>&nbsp;NOM PRENOM - [IMMATRICULATION].</b>",
                    "{abrev}<b>&nbsp;{nom_prenom} - {immat}.</b>"), IMMAT_RE]),
    dict(key="livraison_vitrolles", label="Livraison — mail au site de VITROLLES", fichier="livraison_vitrol",
         etape="CARTE_GRISE", dest="interne", centre="VITROLLES",
         remplace=[("M.<b>&nbsp;NOM PRENOM - [IMMATRICULATION].</b>",
                    "{abrev}<b>&nbsp;{nom_prenom} - {immat}.</b>"), IMMAT_RE]),
    dict(key="livraison_mulhouse", label="Livraison — mail au site de MULHOUSE", fichier="livraison_mulhouse",
         etape="CARTE_GRISE", dest="interne", centre="MULHOUSE",
         remplace=[("XX-999-XX", "{immat}"),
                   ("Nom &amp; prénom :<b>&nbsp;&nbsp;</b>", "Nom &amp; prénom : <b>{client}</b>"),
                   ("Téléphone : 0633793019", "Téléphone : {tel}"),
                   ("Email :&nbsp;", "Email : {email}")]),
    dict(key="reclamation", label="Processus de réclamation", fichier="reclamation",
         etape=None, dest="client", remplace=[]),
    dict(key="reconditionnement", label="Rappel des standards de reconditionnement",
         fichier="reconditionnement", etape=None, dest="client", remplace=[]),
]
MODELES_PAR_CLE = {m["key"]: m for m in MODELES}

# étape -> clés des modèles à proposer quand elle est franchie
ETAPE_MODELES: dict = {}
for _m in MODELES:
    if _m.get("etape"):
        ETAPE_MODELES.setdefault(_m["etape"], []).append(_m["key"])


def slug(text: str) -> str:
    t = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", t.lower()).strip("_")


def trouver_fichiers(dossier: Path) -> dict:
    """Associe chaque modèle connu à son fichier .oft. Retourne (trouvés, manquants, autres)."""
    fichiers = sorted(p for p in Path(dossier).glob("*.oft")) if Path(dossier).is_dir() else []
    trouves, utilises = {}, set()
    for m in MODELES:
        if m.get("builtin"):
            continue
        for f in fichiers:
            if m["fichier"] in slug(f.stem) and f not in utilises:
                trouves[m["key"]] = f
                utilises.add(f)
                break
    manquants = [m["key"] for m in MODELES if not m.get("builtin") and m["key"] not in trouves]
    autres = [f for f in fichiers if f not in utilises]
    return dict(trouves=trouves, manquants=manquants, autres=autres)


def modele_libre(path: Path) -> dict:
    """Description d'un .oft déposé dans le dossier mais inconnu du programme."""
    return dict(key=f"libre_{slug(path.stem)}", label=f"{path.stem.replace('_', ' ')} (modèle ajouté)",
                etape=None, dest="client", remplace=[], libre=True)


# ----------------------------------------------------------------------------
# 3. Remplissage du modèle avec les infos du client
# ----------------------------------------------------------------------------
A_COMPLETER = {"immat": "[IMMATRICULATION À COMPLÉTER]", "vin": "[CHÂSSIS À COMPLÉTER]"}


def valeurs_client(row, civilite="Monsieur", extra=None) -> dict:
    """Variables de remplacement construites à partir d'une ligne du tableau."""
    nom, prenom = str(row["NOM"]).strip(), str(row["PRENOM"]).strip()
    vals = dict(
        immat=str(row["IMMAT"]).strip() or A_COMPLETER["immat"],
        vin=str(row["CHASSY"]).strip() or A_COMPLETER["vin"],
        client=f"{prenom} {nom}".strip(),
        nom_prenom=f"{nom} {prenom}".strip(),
        salut=f"{civilite} {nom}".strip(),
        civ=civilite,
        abrev="Mme" if civilite == "Madame" else "M.",
        tel=str(row["TELEPHONE"]).strip(),
        email=str(row["EMAIL"]).strip(),
        marque="", mois="",
    )
    vals.update(extra or {})
    return vals


def appliquer(texte: str, regles: list, vals: dict, en_html: bool) -> str:
    """Remplace dans le texte chaque 'motif' par sa valeur (sans tenir compte des majuscules)."""
    v = {k: (htmllib.escape(str(x), quote=False) if en_html else str(x)) for k, x in vals.items()}
    for motif, modele in regles:
        valeur = modele.format_map(v)
        texte = re.sub(re.escape(motif), lambda _m, val=valeur: val, texte, flags=re.I)
    return texte


def regles_modele(modele: dict, vals: dict) -> list:
    regles = list(modele.get("remplace", []))
    if modele.get("civilite") and vals.get("civ") != "Monsieur":
        regles.append(("Monsieur,", "{civ},"))
    return regles


def preparer(modele: dict, oft: dict, vals: dict) -> dict:
    """Retourne l'objet et le corps HTML remplis, plus les adresses par défaut."""
    regles = regles_modele(modele, vals)
    if modele.get("sujet"):  # objet imposé par le programme (le modèle n'en a pas de correct)
        sujet = modele["sujet"].format_map(vals)
    else:
        sujet = appliquer(oft["subject"], regles, vals, en_html=False)
    corps = appliquer(oft["html"], regles, vals, en_html=True)
    return dict(sujet=sujet, html=corps, **adresses_par_defaut(modele, oft, vals.get("email", "")))


def reste_a_completer(*textes) -> list:
    """Repère ce qui ressemble encore à un texte d'exemple (pour avertir avant l'envoi)."""
    trouves = []
    motifs = [r"\[[^\]\n<>]{2,40}\]", r"XX-\d{3}-XX", r"HH-936-PW", r"NOM PRENOM", r"IMMATRICULATION À COMPLÉTER"]
    for t in textes:
        t = re.sub(r"<[^>]+>", " ", t or "")
        for mo in motifs:
            trouves += re.findall(mo, t)
    return sorted(set(trouves))


def adresses_par_defaut(modele: dict, oft: dict, email_client: str) -> dict:
    def pick(kind):
        return [a for t, a in oft["recipients"] if t == kind]
    to, cc, bcc = pick("To"), pick("Cc"), pick("Bcc")
    if modele.get("dest") == "client":
        to = [email_client] if email_client else []
    vus, out = set(), {}
    for nom, liste in (("to", to), ("cc", cc), ("bcc", bcc)):
        propre = []
        for a in liste:
            if a and a.lower() not in vus:
                vus.add(a.lower())
                propre.append(a)
        out[nom] = ", ".join(propre)
    return out


# ----------------------------------------------------------------------------
# 4. Brouillon .eml (HTML + images intégrées + pièces jointes)
# ----------------------------------------------------------------------------
def html_vers_texte(html: str) -> str:
    t = re.sub(r"(?is)<(script|style).*?</\1>", "", html)
    t = re.sub(r'(?is)<a\s[^>]*?href=["\']?([^"\'\s>]+)["\']?[^>]*>(.*?)</a>',
               lambda m: f"{re.sub(r'<[^>]+>', '', m.group(2)).strip()} ({m.group(1)})", t)
    t = re.sub(r"(?i)<br\s*/?>|</(div|p|tr|h\d)>", "\n", t)
    t = re.sub(r"(?i)<li[^>]*>", "\n- ", t)
    t = re.sub(r"<[^>]+>", "", t)
    t = htmllib.unescape(t).replace("\xa0", " ")
    t = re.sub(r"[ \t]+\n", "\n", t)
    return re.sub(r"\n{3,}", "\n\n", t).strip()


def build_eml_html(to, cc, bcc, sujet, html, inline, pieces) -> bytes:
    """inline : images (dicts name/cid/mime/data) ; pieces : [(nom, bytes)] en pièces jointes."""
    html = re.sub(r"(?is)<meta[^>]+http-equiv=[\"']?content-type[^>]*>", "", html)
    msg = EmailMessage()
    for nom, val in (("To", to), ("Cc", cc), ("Bcc", bcc)):
        if val and val.strip():
            msg[nom] = val.strip()
    msg["Subject"] = sujet
    msg["X-Unsent"] = "1"
    msg.set_content(html_vers_texte(html))
    msg.add_alternative(html, subtype="html")
    partie_html = msg.get_payload()[1]
    for img in inline:
        maintype, _, subtype = img["mime"].partition("/")
        partie_html.add_related(img["data"], maintype=maintype, subtype=subtype or "octet-stream",
                                cid=f"<{img['cid']}>")
    for nom, data in pieces:
        ctype = mimetypes.guess_type(nom)[0] or "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=nom)
    return msg.as_bytes()


def html_apercu(html: str, inline: list) -> str:
    """Page HTML pour l'aperçu à l'écran : les images intégrées sont rendues visibles."""
    import base64
    for img in inline:
        uri = f"data:{img['mime']};base64,{base64.b64encode(img['data']).decode()}"
        html = html.replace(f"cid:{img['cid']}", uri)
    return html


# ----------------------------------------------------------------------------
# 5. Journal des mails préparés (colonne MAILS du tableau)
# ----------------------------------------------------------------------------
def journal_lire(texte: str) -> list:
    """'accuse 28/11/2026; paiement 02/12/2026' -> [('accuse', '28/11/2026'), ...]"""
    out = []
    for part in str(texte or "").split(";"):
        bits = part.strip().split()
        if bits:
            out.append((bits[0], bits[1] if len(bits) > 1 else ""))
    return out


def journal_ajouter(texte: str, cle: str, jour: str) -> str:
    items = [p.strip() for p in str(texte or "").split(";") if p.strip()]
    items.append(f"{cle} {jour}")
    return "; ".join(items)
