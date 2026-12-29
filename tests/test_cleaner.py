"""Tests de non-régression : chaque format est rempli de fausses données personnelles,
nettoyé, puis on vérifie qu'il n'en reste AUCUNE trace et que le fichier reste lisible."""
import hashlib
import io
import os
import sys
import zipfile

import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from cleaner import CleanError, clean_file, inspect_file  # noqa: E402

SECRET = "Jean Testeur"
EMAIL = "jean.testeur@example.com"
COMPANY = "SocieteSecrete"
LOCAL_PATH = r"C:\Users\JeanTesteur\Documents"
NEEDLES = [SECRET, EMAIL, COMPANY, LOCAL_PATH, "JeanTesteur"]


# --------------------------------------------------------------------------- outils

def all_bytes(path: str) -> bytes:
    """Contenu complet, décompressé quand c'est possible (archives Office, flux PDF)."""
    raw = open(path, "rb").read()
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as z:
            return b"".join(z.read(n) for n in z.namelist())
    if raw.startswith(b"%PDF"):
        from pypdf import PdfReader
        from pypdf.generic import StreamObject
        reader = PdfReader(path)
        chunks = [raw]
        for num in range(1, 500):
            try:
                obj = reader.get_object(num)
            except Exception:
                continue
            if isinstance(obj, StreamObject):
                chunks.append(obj.get_data())
            elif obj is not None:
                chunks.append(repr(obj).encode("utf-8", "ignore"))
        return b"".join(chunks)
    return raw


def assert_no_leak(path: str):
    data = all_bytes(path)
    for needle in NEEDLES:
        for enc in ("utf-8", "utf-16-le", "utf-16-be"):
            assert needle.encode(enc) not in data, f"« {needle} » encore présent ({enc})"


def assert_leaks(path: str):
    """Garde-fou : le fichier de test contient bien des données à supprimer."""
    data = all_bytes(path)
    assert any(n.encode() in data for n in NEEDLES), "le fichier de test ne contient rien à nettoyer"


def rewrite_zip(path: str, mutate):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    mutate(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def jpeg_with_exif(orientation: int = 1) -> bytes:
    from PIL import Image
    img = Image.new("RGB", (40, 20), (200, 30, 30))
    exif = Image.Exif()
    exif[0x013B] = SECRET            # Artist
    exif[0x010F] = COMPANY           # Make
    exif[0x0112] = orientation       # Orientation
    exif[0x8825] = {1: "N", 2: (48.0, 51.0, 24.0), 3: "E", 4: (2.0, 21.0, 3.0)}  # GPS
    buf = io.BytesIO()
    img.save(buf, "JPEG", exif=exif.tobytes())
    return buf.getvalue()


def add_override(parts, part_name, content_type):
    ct = parts["[Content_Types].xml"].decode()
    ct = ct.replace("</Types>", f'<Override PartName="/{part_name}" ContentType="{content_type}"/></Types>')
    parts["[Content_Types].xml"] = ct.encode()


# --------------------------------------------------------------------------- Word

def test_docx(tmp_path):
    from docx import Document
    from docx.shared import Inches

    path = str(tmp_path / "rapport.docx")
    doc = Document()
    doc.core_properties.author = SECRET
    doc.core_properties.last_modified_by = SECRET
    p = doc.add_paragraph("Contenu conservé.")
    doc.add_comment(p.runs, text="Un commentaire", author=SECRET, initials="JT")
    doc.add_picture(io.BytesIO(jpeg_with_exif()), width=Inches(1))
    doc.save(path)

    def mutate(parts):
        app = parts["docProps/app.xml"].decode()
        parts["docProps/app.xml"] = app.replace("</Properties>", f"<Company>{COMPANY}</Company></Properties>").encode()
        body = parts["word/document.xml"].decode()
        parts["word/document.xml"] = body.replace(
            "<w:body>", f'<w:body><w:p><w:ins w:id="90" w:author="{SECRET}" w:date="2026-01-01T00:00:00Z">'
                        f'<w:r><w:t>ajout</w:t></w:r></w:ins></w:p>', 1).encode()
        parts["word/people.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
            f'<w15:person w15:author="{SECRET}"><w15:presenceInfo w15:providerId="AD" w15:userId="{EMAIL}"/>'
            '</w15:person></w15:people>').encode()
    rewrite_zip(path, mutate)
    assert_leaks(path)

    dst, report = clean_file(path)
    assert dst.endswith("rapport_clean.docx")
    assert_no_leak(dst)
    assert any("Auteur" in line for line in report)

    cleaned = Document(dst)
    assert "Contenu conservé." in [para.text for para in cleaned.paragraphs]
    assert cleaned.core_properties.author == ""
    with zipfile.ZipFile(dst) as z:
        settings = z.read("word/settings.xml").decode()
        assert "removePersonalInformation" in settings
        assert all(i.date_time == (1980, 1, 1, 0, 0, 0) for i in z.infolist())


# --------------------------------------------------------------------------- Excel

def test_xlsx(tmp_path):
    from openpyxl import Workbook, load_workbook
    from openpyxl.comments import Comment

    path = str(tmp_path / "budget.xlsx")
    wb = Workbook()
    wb.properties.creator = SECRET
    wb.properties.lastModifiedBy = SECRET
    ws = wb.active
    ws["A1"] = "Total"
    ws["A1"].comment = Comment(f"{SECRET}:\nÀ vérifier", SECRET)
    wb.save(path)

    def mutate(parts):
        book = parts["xl/workbook.xml"].decode()
        abs_path = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="x15"><x15ac:absPath xmlns:x15ac="http://schemas.microsoft.com/office/'
            f'spreadsheetml/2010/11/ac" url="{LOCAL_PATH}\\"/></mc:Choice></mc:AlternateContent>')
        head, sep, rest = book.partition("<workbookPr")
        parts["xl/workbook.xml"] = (head + abs_path + sep + rest).encode()
        parts["xl/persons/person.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
            f'<person displayName="{SECRET}" id="{{00000000-0000-0000-0000-000000000001}}" '
            f'userId="{EMAIL}" providerId="AD"/></personList>').encode()
    rewrite_zip(path, mutate)
    assert_leaks(path)

    dst, report = clean_file(path)
    assert_no_leak(dst)
    assert any("Chemin complet" in line for line in report)

    wb2 = load_workbook(dst)
    assert wb2.active["A1"].value == "Total"
    assert wb2.active["A1"].comment.author == "Auteur 1"
    assert wb2.active["A1"].comment.text.startswith("Auteur 1:")


# --------------------------------------------------------------------------- PowerPoint

def test_pptx(tmp_path):
    from pptx import Presentation

    path = str(tmp_path / "presentation.pptx")
    prs = Presentation()
    prs.core_properties.author = SECRET
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Titre conservé"
    prs.save(path)

    def mutate(parts):
        parts["ppt/commentAuthors.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            # Nom commençant par « Auteur » : ne doit pas être pris pour un pseudonyme déjà posé
            f'<p:cmAuthor id="1" name="Auteur {SECRET}" initials="JT" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>').encode()
        parts["ppt/authors.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">'
            f'<p188:author id="{{00000000-0000-0000-0000-000000000002}}" name="{SECRET}" initials="JT" '
            f'userId="{EMAIL}" providerId="AD"/></p188:authorLst>').encode()
        parts["ppt/revisionInfo.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p1510:revInfo xmlns:p1510="http://schemas.microsoft.com/office/powerpoint/2015/10/main">'
            '<p1510:revLst><p1510:client id="{CAFE0000-0000-0000-0000-000000000003}" v="1" '
            'dt="2026-01-01T00:00:00.000"/></p1510:revLst></p1510:revInfo>').encode()
        add_override(parts, "ppt/revisionInfo.xml",
                     "application/vnd.ms-powerpoint.revisioninfo+xml")
        rels = parts["ppt/_rels/presentation.xml.rels"].decode()
        parts["ppt/_rels/presentation.xml.rels"] = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdRev" Type="http://schemas.microsoft.com/office/2015/10/relationships/'
            'revisionInfo" Target="revisionInfo.xml"/></Relationships>').encode()
    rewrite_zip(path, mutate)
    assert_leaks(path)

    dst, report = clean_file(path)
    assert_no_leak(dst)
    with zipfile.ZipFile(dst) as z:
        names = z.namelist()
        assert "ppt/revisionInfo.xml" not in names
        assert b"revisionInfo" not in z.read("ppt/_rels/presentation.xml.rels")
        assert b"revisionInfo" not in z.read("[Content_Types].xml")
        assert b"CAFE0000" not in b"".join(z.read(n) for n in names)
    assert Presentation(dst).slides[0].shapes.title.text == "Titre conservé"


# --------------------------------------------------------------------------- PDF

def test_pdf(tmp_path):
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import (ArrayObject, DictionaryObject, FloatObject, NameObject,
                               StreamObject, TextStringObject)

    path = str(tmp_path / "contrat.pdf")
    w = PdfWriter()
    w.add_blank_page(200, 200)
    w.add_metadata({"/Author": SECRET, "/Creator": COMPANY})
    xmp = StreamObject()
    xmp.set_data(f'<x:xmpmeta xmlns:x="adobe:ns:meta/"><dc:creator>{SECRET}</dc:creator></x:xmpmeta>'.encode())
    xmp.update({NameObject("/Type"): NameObject("/Metadata"), NameObject("/Subtype"): NameObject("/XML")})
    w._root_object[NameObject("/Metadata")] = w._add_object(xmp)
    w.add_annotation(0, DictionaryObject({
        NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Text"),
        NameObject("/Rect"): ArrayObject([FloatObject(10)] * 4),
        NameObject("/T"): TextStringObject(SECRET), NameObject("/Contents"): TextStringObject("note")}))
    with open(path, "wb") as fh:
        w.write(fh)
    assert_leaks(path)

    dst, _ = clean_file(path)
    assert_no_leak(dst)
    reader = PdfReader(dst)
    assert len(reader.pages) == 1
    assert reader.metadata is None
    assert b"pypdf" not in open(dst, "rb").read()


# --------------------------------------------------------------------------- XML

def test_xml(tmp_path):
    path = str(tmp_path / "export.xml")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<?mso-application progid="Word.Document"?>
<!-- créé par {SECRET} -->
<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml" xmlns:o="urn:schemas-microsoft-com:office:office">
  <o:DocumentProperties><o:Author>{SECRET}</o:Author><o:Company>{COMPANY}</o:Company><o:Created>2026-01-01T00:00:00Z</o:Created></o:DocumentProperties>
  <w:body><!-- {EMAIL} --><w:p><w:r><w:t>Texte</w:t></w:r></w:p><w:annotation w:author="{SECRET}"/></w:body>
</w:wordDocument>
''')
    dst, _ = clean_file(path)
    assert_no_leak(dst)
    text = open(dst, encoding="utf-8").read()
    assert "<?mso-application" in text and "Texte" in text and "Created" not in text


# --------------------------------------------------------------------------- Images

def test_jpeg_keeps_orientation(tmp_path):
    from PIL import Image

    path = str(tmp_path / "photo.jpg")
    with open(path, "wb") as fh:
        fh.write(jpeg_with_exif(orientation=6))
    assert_leaks(path)

    dst, report = clean_file(path)
    assert report
    assert_no_leak(dst)
    img = Image.open(dst)
    img.load()
    exif = img.getexif()
    assert exif.get(0x0112) == 6, "l'orientation doit être conservée"
    assert set(exif.keys()) == {0x0112}, "seule l'orientation doit rester"
    assert 0x8825 not in exif


def test_png(tmp_path):
    from PIL import Image
    from PIL.PngImagePlugin import PngInfo

    path = str(tmp_path / "capture.png")
    info = PngInfo()
    info.add_text("Author", SECRET)
    info.add_itxt("Comment", EMAIL)
    Image.new("RGB", (10, 10)).save(path, pnginfo=info)
    assert_leaks(path)

    dst, _ = clean_file(path)
    assert_no_leak(dst)
    Image.open(dst).load()


# --------------------------------------------------------------------------- Inspection

def test_inspect_does_not_modify(tmp_path):
    path = str(tmp_path / "photo.jpg")
    with open(path, "wb") as fh:
        fh.write(jpeg_with_exif())
    before = hashlib.sha256(open(path, "rb").read()).hexdigest()

    report = inspect_file(path)
    assert report, "l'inspection doit signaler les métadonnées"
    assert hashlib.sha256(open(path, "rb").read()).hexdigest() == before
    assert not os.path.exists(str(tmp_path / "photo_clean.jpg"))

    dst, _ = clean_file(path)
    assert inspect_file(dst) == [], "un fichier nettoyé doit être déclaré propre"


def test_overwrite(tmp_path):
    path = str(tmp_path / "photo.jpg")
    with open(path, "wb") as fh:
        fh.write(jpeg_with_exif())
    dst, _ = clean_file(path, overwrite=True)
    assert dst == path
    assert_no_leak(path)
    assert os.listdir(tmp_path) == ["photo.jpg"], "aucun fichier temporaire ne doit rester"


@pytest.mark.parametrize("name", ["ancien.doc", "ancien.xls", "ancien.ppt", "image.gif"])
def test_unsupported(tmp_path, name):
    path = tmp_path / name
    path.write_bytes(b"xxxx")
    with pytest.raises(CleanError):
        clean_file(str(path))


def test_fake_docx(tmp_path):
    path = tmp_path / "faux.docx"
    path.write_bytes(b"ceci n'est pas un zip")
    with pytest.raises(CleanError):
        clean_file(str(path))
