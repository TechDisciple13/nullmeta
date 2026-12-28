"""NullMeta — moteur de nettoyage des métadonnées : Word (.docx/.docm/.dotx/.dotm), PDF, XML.

Chaque fonction de nettoyage écrit un nouveau fichier et renvoie la liste
des éléments trouvés puis supprimés (pour affichage dans le journal).
"""

from __future__ import annotations

import io
import os
import secrets
import tempfile
import zipfile

from lxml import etree

WORD_EXT = {".docx", ".docm", ".dotx", ".dotm"}
PDF_EXT = {".pdf"}
XML_EXT = {".xml"}
SUPPORTED_EXT = WORD_EXT | PDF_EXT | XML_EXT


class CleanError(Exception):
    """Erreur lisible par l'utilisateur."""


# --------------------------------------------------------------------------- #
#  Outils communs
# --------------------------------------------------------------------------- #

_PARSER = etree.XMLParser(remove_blank_text=False, huge_tree=True, resolve_entities=False)


def _parse(data: bytes):
    return etree.fromstring(data, _PARSER)


def _serialize(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _local(tag) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


def _ns(tag) -> str:
    if isinstance(tag, str) and tag.startswith("{"):
        return tag[1:].split("}", 1)[0]
    return ""


class AuthorMap:
    """Remplace chaque nom d'auteur par « Auteur 1 », « Auteur 2 »… de façon cohérente."""

    def __init__(self):
        self.names: dict[str, str] = {}

    def alias(self, name: str) -> str:
        if name not in self.names:
            self.names[name] = f"Auteur {len(self.names) + 1}"
        return self.names[name]

    def initials(self, name: str) -> str:
        return "A" + self.alias(name).split()[-1]


# --------------------------------------------------------------------------- #
#  Images (EXIF / XMP / IPTC / commentaires)
# --------------------------------------------------------------------------- #

def strip_jpeg(data: bytes) -> tuple[bytes, bool]:
    if data[:2] != b"\xff\xd8":
        return data, False
    out = bytearray(b"\xff\xd8")
    i, removed, n = 2, False, len(data)
    while i < n:
        if data[i] != 0xFF:
            return data, False  # structure inattendue : on ne touche à rien
        marker = data[i + 1] if i + 1 < n else None
        if marker is None:
            return data, False
        if marker == 0xFF:  # octet de remplissage
            i += 1
            continue
        if marker == 0xDA or marker == 0xD9:  # début des données image / fin
            out += data[i:]
            break
        if 0xD0 <= marker <= 0xD7 or marker == 0x01:
            out += data[i:i + 2]
            i += 2
            continue
        seglen = int.from_bytes(data[i + 2:i + 4], "big")
        seg = data[i:i + 2 + seglen]
        # APP1 = EXIF/XMP, APP13 = IPTC/Photoshop, COM = commentaire
        if marker in (0xE1, 0xED, 0xFE):
            removed = True
        else:
            out += seg
        i += 2 + seglen
    return bytes(out), removed


_PNG_SIG = b"\x89PNG\r\n\x1a\n"
_PNG_DROP = {b"tEXt", b"zTXt", b"iTXt", b"eXIf", b"tIME"}


def strip_png(data: bytes) -> tuple[bytes, bool]:
    if not data.startswith(_PNG_SIG):
        return data, False
    out = bytearray(_PNG_SIG)
    i, removed = 8, False
    while i + 8 <= len(data):
        length = int.from_bytes(data[i:i + 4], "big")
        ctype = data[i + 4:i + 8]
        chunk = data[i:i + 12 + length]
        if ctype in _PNG_DROP:
            removed = True
        else:
            out += chunk
        i += 12 + length
        if ctype == b"IEND":
            break
    return bytes(out), removed


# --------------------------------------------------------------------------- #
#  Word (Office Open XML)
# --------------------------------------------------------------------------- #

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

CORE_LABELS = {
    "creator": "Auteur",
    "lastModifiedBy": "Modifié par",
    "created": "Date de création",
    "modified": "Date de modification",
    "lastPrinted": "Dernière impression",
    "title": "Titre",
    "subject": "Sujet",
    "description": "Commentaires",
    "keywords": "Mots-clés",
    "category": "Catégorie",
    "contentStatus": "Statut",
    "revision": "Numéro de révision",
    "identifier": "Identifiant",
    "language": "Langue",
    "version": "Version",
}

EMPTY_CORE = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    b'<cp:coreProperties '
    b'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    b'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    b'xmlns:dcterms="http://purl.org/dc/terms/" '
    b'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
    b'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>'
)

APP_REMOVE = {
    "Company": "Société",
    "Manager": "Responsable",
    "Template": "Modèle utilisé",
    "TotalTime": "Temps total d'édition",
    "HyperlinkBase": "Base des liens hypertexte",
    "Application": "Logiciel",
    "AppVersion": "Version du logiciel",
}

# Ordre imposé par le schéma pour le début de w:settings
_SETTINGS_HEAD = ["writeProtection", "view", "zoom"]


def _clean_core(data: bytes, report: list[str]) -> bytes:
    try:
        root = _parse(data)
    except etree.XMLSyntaxError:
        report.append("Propriétés du document (illisibles) supprimées")
        return EMPTY_CORE
    for child in root:
        name = _local(child.tag)
        value = (child.text or "").strip()
        if value:
            label = CORE_LABELS.get(name, name)
            report.append(f"{label} : {value}")
    return EMPTY_CORE


def _clean_app(data: bytes, report: list[str]) -> bytes:
    root = _parse(data)
    for child in list(root):
        name = _local(child.tag)
        if name in APP_REMOVE:
            value = (child.text or "").strip()
            if value:
                report.append(f"{APP_REMOVE[name]} : {value}")
            root.remove(child)
    return _serialize(root)


def _clean_settings(root, report: list[str], remove_rsid: bool) -> None:
    for child in list(root):
        name = _local(child.tag)
        if child.tag == W + "attachedTemplate":
            report.append("Lien vers le modèle (chemin sur votre ordinateur)")
            root.remove(child)
        elif child.tag == W + "rsids" and remove_rsid:
            report.append("Identifiants de session d'édition (rsid)")
            root.remove(child)
        elif name in ("removePersonalInformation", "removeDateAndTime"):
            root.remove(child)
    # Demande à Word de ne plus réenregistrer d'infos personnelles
    insert_at = 0
    for idx, child in enumerate(root):
        if _ns(child.tag) == W_NS and _local(child.tag) in _SETTINGS_HEAD:
            insert_at = idx + 1
    root.insert(insert_at, etree.Element(W + "removeDateAndTime"))
    root.insert(insert_at, etree.Element(W + "removePersonalInformation"))


def _anonymize_word_xml(root, authors: AuthorMap, remove_rsid: bool, counters: dict) -> bool:
    """Anonymise auteurs/dates des révisions et commentaires. Renvoie True si modifié."""
    changed = False
    for el in list(root.iter()):
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name == "presenceInfo":  # adresse e-mail / identifiant de compte (people.xml)
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                counters["presence"] += 1
                changed = True
            continue
        for attr in list(el.attrib):
            aname = _local(attr)
            if aname == "author":
                value = el.attrib[attr]
                if not value.startswith("Auteur "):
                    el.attrib[attr] = authors.alias(value)
                    changed = True
            elif aname == "initials":
                el.attrib[attr] = "A"
                changed = True
            elif (aname == "date" and _ns(attr) == W_NS) or aname == "dateUtc":
                del el.attrib[attr]
                counters["dates"] += 1
                changed = True
            elif remove_rsid and aname.startswith("rsid") and _ns(attr) == W_NS:
                del el.attrib[attr]
                counters["rsid"] += 1
                changed = True
    return changed


def _remove_rels(data: bytes, predicate) -> tuple[bytes, list]:
    root = _parse(data)
    removed = []
    for rel in list(root):
        if predicate(rel.get("Type", ""), rel.get("Target", ""), rel.get("TargetMode", "")):
            removed.append(rel.get("Target", ""))
            root.remove(rel)
    return (_serialize(root) if removed else data), removed


def clean_word(src: str, dst: str, remove_rsid: bool = True) -> list[str]:
    report: list[str] = []
    try:
        zin = zipfile.ZipFile(src)
    except zipfile.BadZipFile:
        raise CleanError("Fichier Word invalide ou ancien format .doc (enregistrez-le en .docx)")

    authors = AuthorMap()
    counters = {"dates": 0, "rsid": 0, "presence": 0}
    images_cleaned = 0
    parts: dict[str, bytes] = {}
    order: list[zipfile.ZipInfo] = zin.infolist()

    with zin:
        if any(i.flag_bits & 0x1 for i in order):
            raise CleanError("Document protégé par mot de passe : retirez la protection d'abord")
        for info in order:
            parts[info.filename] = zin.read(info.filename)

    drop: set[str] = set()

    for name, data in list(parts.items()):
        low = name.lower()
        if low == "docprops/core.xml":
            parts[name] = _clean_core(data, report)
        elif low == "docprops/app.xml":
            parts[name] = _clean_app(data, report)
        elif low == "docprops/custom.xml":
            root = _parse(data)
            for prop in root:
                val = "".join(prop.itertext()).strip()
                report.append(f"Propriété personnalisée « {prop.get('name')} » : {val}")
            drop.add(name)
        elif low.startswith("word/") and low.endswith(".xml") and "/_rels/" not in low:
            root = _parse(data)
            changed = _anonymize_word_xml(root, authors, remove_rsid, counters)
            if low == "word/settings.xml":
                _clean_settings(root, report, remove_rsid)
                changed = True
            if changed:
                parts[name] = _serialize(root)
        elif low.startswith("word/media/"):
            if low.endswith((".jpg", ".jpeg")):
                new, removed = strip_jpeg(data)
            elif low.endswith(".png"):
                new, removed = strip_png(data)
            else:
                new, removed = data, False
            if removed:
                parts[name] = new
                images_cleaned += 1

    # Relations : propriétés personnalisées et modèle attaché (chemin local)
    for name in list(parts):
        if not name.endswith(".rels"):
            continue
        new, removed = _remove_rels(
            parts[name],
            lambda t, target, mode: t.endswith("/custom-properties")
            or (t.endswith("/attachedTemplate") and mode == "External"),
        )
        parts[name] = new

    if drop:
        ct = _parse(parts["[Content_Types].xml"])
        for el in list(ct):
            if el.get("PartName", "").lstrip("/") in drop:
                ct.remove(el)
        parts["[Content_Types].xml"] = _serialize(ct)

    for original, alias in authors.names.items():
        report.append(f"Auteur de révision/commentaire « {original} » → « {alias} »")
    if counters["presence"]:
        report.append(f"Comptes utilisateurs liés aux commentaires (e-mail) : {counters['presence']}")
    if counters["dates"]:
        report.append(f"Dates des révisions/commentaires : {counters['dates']}")
    if counters["rsid"]:
        report.append(f"Marqueurs d'édition rsid : {counters['rsid']}")
    if images_cleaned:
        report.append(f"Données EXIF/GPS d'images intégrées : {images_cleaned} image(s)")

    # Réécriture de l'archive avec des dates neutres (pas d'horodatage réel)
    with _atomic_output(dst) as tmp:
        with zipfile.ZipFile(tmp, "w") as zout:
            for info in order:
                if info.filename in drop:
                    continue
                zi = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
                zi.compress_type = info.compress_type
                zi.external_attr = 0
                zout.writestr(zi, parts[info.filename])
    return report


# --------------------------------------------------------------------------- #
#  PDF
# --------------------------------------------------------------------------- #

def clean_pdf(src: str, dst: str) -> list[str]:
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import (ArrayObject, ByteStringObject, DictionaryObject,
                               NameObject, TextStringObject)

    report: list[str] = []
    try:
        reader = PdfReader(src)
    except Exception as exc:
        raise CleanError(f"PDF illisible : {exc}")
    if reader.is_encrypted:
        try:
            ok = reader.decrypt("")
        except Exception:
            ok = 0
        if not ok:
            raise CleanError("PDF protégé par mot de passe : impossible de le nettoyer")

    labels = {"/Author": "Auteur", "/Creator": "Logiciel de création", "/Producer": "Producteur PDF",
              "/CreationDate": "Date de création", "/ModDate": "Date de modification",
              "/Title": "Titre", "/Subject": "Sujet", "/Keywords": "Mots-clés"}
    try:
        info = reader.metadata
    except Exception:
        info = None
    if info:
        for key, value in info.items():
            text = str(value).strip()
            if text:
                report.append(f"{labels.get(key, key.lstrip('/'))} : {text}")

    writer = PdfWriter(clone_from=reader)
    writer.metadata = None  # supprime le dictionnaire /Info (y compris « Producer: pypdf »)

    counts = {"/Metadata": 0, "/PieceInfo": 0, "annot": 0}
    for obj in writer._objects:
        if not isinstance(obj, DictionaryObject):
            continue
        for key in ("/Metadata", "/PieceInfo"):
            if key in obj:
                del obj[key]
                counts[key] += 1
        if "/LastModified" in obj:
            del obj["/LastModified"]
        # Annotations / commentaires : auteur (/T) et dates — sauf champs de formulaire
        is_annot = obj.get("/Type") == "/Annot" or ("/Rect" in obj and "/Subtype" in obj)
        if is_annot and obj.get("/Subtype") != "/Widget" and "/FT" not in obj:
            touched = False
            if "/T" in obj:
                obj[NameObject("/T")] = TextStringObject("Auteur")
                touched = True
            for key in ("/M", "/CreationDate"):
                if key in obj:
                    del obj[key]
                    touched = True
            counts["annot"] += touched

    if counts["/Metadata"]:
        report.append(f"Métadonnées XMP (auteur, logiciel, historique) : {counts['/Metadata']} bloc(s)")
    if counts["/PieceInfo"]:
        report.append("Données privées du logiciel d'édition (PieceInfo)")
    if counts["annot"]:
        report.append(f"Auteur et dates des commentaires/annotations : {counts['annot']}")

    # Nouvel identifiant de fichier aléatoire (l'original permet de relier les versions)
    new_id = ByteStringObject(secrets.token_bytes(16))
    writer._file_identifiers = ArrayObject([new_id, new_id])
    report.append("Identifiant unique du fichier régénéré")

    # Supprime physiquement les objets devenus orphelins (ex. ancien bloc XMP),
    # sinon ils resteraient lisibles dans le fichier
    writer.compress_identical_objects(remove_duplicates=False, remove_unreferenced=True)

    with _atomic_output(dst) as tmp:
        with open(tmp, "wb") as fh:
            writer.write(fh)
    return report


# --------------------------------------------------------------------------- #
#  XML générique (y compris XML Word 2003 / « Flat OPC »)
# --------------------------------------------------------------------------- #

XML_PERSONAL = {
    "author", "authors", "creator", "lastauthor", "lastmodifiedby", "modifiedby",
    "createdby", "owner", "company", "manager", "username", "lastsavedby", "editor",
}
XML_DATES = {"created", "modified", "lastsaved", "lastprinted", "totaltime", "revision"}
XML_PROP_CONTAINERS = {"documentproperties", "coreproperties"}


def clean_xml(src: str, dst: str) -> list[str]:
    report: list[str] = []
    with open(src, "rb") as fh:
        data = fh.read()
    try:
        tree = etree.parse(io.BytesIO(data), _PARSER)
    except etree.XMLSyntaxError as exc:
        raise CleanError(f"XML invalide : {exc}")
    root = tree.getroot()
    authors = AuthorMap()
    comments = 0

    for el in list(root.iter()):
        if isinstance(el, etree._Comment):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                comments += 1
            continue
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag).lower()
        parent = el.getparent()
        if name in XML_PERSONAL and len(el) == 0 and (el.text or "").strip():
            report.append(f"{_local(el.tag)} : {el.text.strip()}")
            el.text = ""
        elif (name in XML_DATES and parent is not None
              and _local(parent.tag).lower() in XML_PROP_CONTAINERS):
            report.append(f"{_local(el.tag)} : {(el.text or '').strip()}")
            parent.remove(el)
            continue
        for attr in list(el.attrib):
            aname = _local(attr).lower()
            if aname == "author":
                value = el.attrib[attr]
                if value and not value.startswith("Auteur "):
                    el.attrib[attr] = authors.alias(value)
            elif aname in XML_PERSONAL:
                if el.attrib[attr]:
                    report.append(f"Attribut {_local(attr)} : {el.attrib[attr]}")
                    el.attrib[attr] = ""

    enc = tree.docinfo.encoding or "UTF-8"
    if enc.lower().startswith("utf-16"):
        enc = "UTF-8"
    before = list(root.itersiblings(preceding=True))[::-1]
    after = list(root.itersiblings())

    if tree.docinfo.doctype:
        # Cas rare (DTD) : on garde la sérialisation standard pour ne rien casser
        out = etree.tostring(tree, xml_declaration=True, encoding=enc,
                             standalone=tree.docinfo.standalone)
    else:
        # Reconstruit le document sans les commentaires situés hors de la racine,
        # en gardant les instructions de traitement (ex. <?mso-application ...?>)
        standalone = ' standalone="yes"' if tree.docinfo.standalone else ""
        chunks = [f'<?xml version="1.0" encoding="{enc}"{standalone}?>\n'.encode(enc)]
        for sib in before:
            if isinstance(sib, etree._ProcessingInstruction):
                chunks.append(etree.tostring(sib, encoding=enc) + b"\n")
            else:
                comments += 1
        chunks.append(etree.tostring(root, encoding=enc, xml_declaration=False))
        for sib in after:
            if isinstance(sib, etree._ProcessingInstruction):
                chunks.append(b"\n" + etree.tostring(sib, encoding=enc))
            else:
                comments += 1
        out = b"".join(chunks)

    for original, alias in authors.names.items():
        report.append(f"Auteur « {original} » → « {alias} »")
    if comments:
        report.append(f"Commentaires XML : {comments}")

    with _atomic_output(dst) as tmp:
        with open(tmp, "wb") as fh:
            fh.write(out)
    return report


# --------------------------------------------------------------------------- #
#  Point d'entrée
# --------------------------------------------------------------------------- #

class _atomic_output:
    """Écrit dans un fichier temporaire puis le renomme : jamais de fichier à moitié écrit."""

    def __init__(self, dst: str):
        self.dst = dst

    def __enter__(self) -> str:
        fd, self.tmp = tempfile.mkstemp(dir=os.path.dirname(os.path.abspath(self.dst)), suffix=".tmp")
        os.close(fd)
        return self.tmp

    def __exit__(self, exc_type, exc, tb):
        if exc_type is None:
            os.replace(self.tmp, self.dst)
        elif os.path.exists(self.tmp):
            os.remove(self.tmp)
        return False


def output_path(src: str, overwrite: bool) -> str:
    if overwrite:
        return src
    base, ext = os.path.splitext(src)
    return f"{base}_clean{ext}"


def clean_file(src: str, overwrite: bool = False, remove_rsid: bool = True) -> tuple[str, list[str]]:
    ext = os.path.splitext(src)[1].lower()
    dst = output_path(src, overwrite)
    if ext in WORD_EXT:
        report = clean_word(src, dst, remove_rsid=remove_rsid)
    elif ext in PDF_EXT:
        report = clean_pdf(src, dst)
    elif ext in XML_EXT:
        report = clean_xml(src, dst)
    elif ext == ".doc":
        raise CleanError("Ancien format .doc non pris en charge : enregistrez-le en .docx")
    else:
        raise CleanError(f"Format {ext or '(sans extension)'} non pris en charge")
    return dst, report
