"""Evidence reader. All tests use generated samples. No outbound data connections."""
import io
import re
import shutil
import tempfile
from pathlib import Path
from zipfile import ZipFile

import pypdfium2 as pdf
import pytesseract
from docx import Document
from PIL import Image, ImageDraw, ImageFont
from rapidfuzz import fuzz
from reportlab.pdfgen.canvas import Canvas


def ocr(image):
    if image.width * image.height > 25000000:
        raise ValueError("Image exceeds limit")
    return pytesseract.image_to_string(image.convert("RGB"), config="--psm 6", timeout=30)


def read(path):
    if path.stat().st_size > 20000000:
        raise ValueError("Review large files manually")
    kind = path.suffix.lower()
    if kind == ".pdf":
        with pdf.PdfDocument(str(path)) as doc:
            if len(doc) > 50:
                raise ValueError("Review long files manually")
            for page in doc:
                layer = page.get_textpage()
                try:
                    text = layer.get_text_bounded().strip()
                finally:
                    layer.close()
                if len(text) < 12:
                    if page.get_width() * page.get_height() * 9 > 25000000:
                        raise ValueError("Oversized page")
                    text = ocr(page.render(scale=3).to_pil())
                yield text
                page.close()
    elif kind == ".docx":
        with ZipFile(path) as z:
            if sum(i.file_size for i in z.infolist()) > 60000000:
                raise ValueError("Oversized document")
        doc = Document(path)
        for block in doc.iter_inner_content():
            if hasattr(block, "rows"):
                for row in block.rows:
                    yield " ".join(cell.text for cell in row.cells)
            else:
                yield block.text
        for part in doc.part.package.parts:
            if str(part.partname).startswith("/word/media/") and part.content_type in {"image/jpeg", "image/png"}:
                with Image.open(io.BytesIO(part.blob)) as im:
                    yield ocr(im)
    elif kind in {".jpg", ".jpeg", ".png"}:
        with Image.open(path) as im:
            yield ocr(im)
    else:
        raise ValueError("Unsupported type")


RULES = {
    "Director’s List": r"director['’]?s?\s+list",
    "National Day Parade participation": r"(?=.*\b(?:NDP|National Day Parade)\b)(?=.*participat)",
    "F1 participation": r"(?=.*\b(?:F1|Formula 1|Formula One)\b)(?=.*participat)",
}
IGNORE = r"\b(?:IPPT|BMT|internships?|transcript|grades?|certificate of service|CCA award|O.level|N.level)\b"


def years_text(years):
    groups = []
    for year in sorted(years):
        if groups and year == groups[-1][-1] + 1:
            groups[-1].append(year)
        else:
            groups.append([year])
    return ", ".join(str(g[0]) if len(g)==1 else f"{g[0]}–{g[-1]}" for g in groups)


def evidence(blocks, start_year):
    hits, flags = {}, set()
    for source, text in blocks:
        for line in text.splitlines():
            if re.search(IGNORE, line, re.I):
                continue
            labels = [name for name, pattern in RULES.items() if re.search(pattern, line, re.I)]
            if not labels and re.search(r"award|prize|honour|competition|leadership|volunteer", line, re.I):
                flags.add(f"Review other achievement in {source}")
            for label in labels:
                dates = set(map(int, re.findall(r"\b20\d{2}\b", line)))
                if not dates:
                    flags.add(f"{label} — verify year in {source}")
                for year in dates:
                    if year >= start_year:
                        hits.setdefault(label, set()).add(year)
    return [f"{k} ({years_text(v)})" for k,v in hits.items()], sorted(flags)


def course_suggestions(school, title, rows):
    norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower().replace("&","and").replace("diploma in ",""))
    if not norm(title) or re.search(r"workstudy|wsdip|parttime",norm(title)):
        return []
    choices = {name for year, code, mode, name in rows
               if year == 2026 and code == school and mode == "Full-time"}
    return sorted(((round(fuzz.ratio(norm(title),norm(name))),name) for name in choices),
                  reverse=True)[:3]


def test():
    with tempfile.TemporaryDirectory() as td:
        p = Path(td)
        c = Canvas(str(p/"test.pdf"))
        for line in ["Director's List 2024", "Director's List 2025", "F1 participation 2025"]:
            c.drawString(50,700,line)
            c.showPage()
        c.save()
        doc = Document()
        doc.add_paragraph("Director's List 2023")
        doc.add_paragraph("CCA Award Gold 2024")
        doc.add_table(rows=1, cols=1).cell(0,0).text = "NDP participation 2026"
        doc.save(p/"test.docx")
        pages = list(read(p/"test.pdf"))
        assert len(pages)==3
        blocks = [("PDF",s) for s in pages]+[("Word",s) for s in read(p/"test.docx")]
        summary, flags = evidence(blocks+[("sample","F1 participation")],2024)
        assert summary == ["Director’s List (2024–2025)", "F1 participation (2025)", "National Day Parade participation (2026)"]
        assert len(flags)==1
        rows = [(2026,"SP","Full-time","Diploma in Engineering"),(2027,"SP","Full-time","Engineering"),(2026,"TP","Full-time","Engineering")]
        assert course_suggestions("SP","Enginering",rows)==[(95,"Diploma in Engineering")]
        assert not course_suggestions("SP","Work-Study Diploma",rows)
        print("PASS PDF (3 pages), DOCX table, date merging, exclusions, course suggestions")
        if not shutil.which("tesseract"):
            print("OCR skipped locally")
            return
        im=Image.new("RGB",(1200,180),"white")
        ImageDraw.Draw(im).text((30,35),"NDP participation 2026",fill="black",font=ImageFont.truetype("DejaVuSans.ttf",64))
        im.save(p/"sample.png")
        im.save(p/"scan.pdf", resolution=175)
        for file in ("sample.png","scan.pdf"):
            assert "2026" in " ".join(read(p/file))
        print("PASS image and scanned PDF OCR")


if __name__ == "__main__":
    test()


