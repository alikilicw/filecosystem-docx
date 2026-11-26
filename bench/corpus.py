"""Builds the ground-truth corpus: Word documents whose structure we know,
saved next to the PDF LibreOffice exports from them.

    python bench/corpus.py /work/corpus

Each case is a small, realistic document that exercises one family of
features (lists, tables, columns, links...). The .docx is the answer key the
scorer compares the converter's output against.
"""
import io
import random
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageDraw

SENTENCES = [
    "Bu belge, taraflar arasında imzalanan sözleşmenin temel şartlarını özetler.",
    "Kiracı, aylık ödemeyi her ayın ilk iş gününe kadar yapmayı kabul eder.",
    "Gecikme hâlinde, geciken her gün için yasal faiz uygulanır.",
    "Çalışma kapsamında İstanbul, İzmir ve Muğla şubelerinden veri toplanmıştır.",
    "Ölçüm sonuçları, önceki dönemle karşılaştırıldığında belirgin bir artış göstermektedir.",
    "Şirketin genel kurul toplantısı her yıl mart ayında yapılır.",
    "Öğrencilerin ödevlerini en geç cuma günü saat on yediye kadar teslim etmeleri gerekir.",
    "Ağ üzerindeki düğümler, enerji tüketimini azaltmak için kümeler hâlinde düzenlenir.",
    "Ürünün garanti süresi, fatura tarihinden itibaren iki yıldır.",
    "Başvurular, ilgili birime yazılı olarak veya elektronik posta ile yapılabilir.",
    "Proje bütçesinin büyük bölümü donanım ve yazılım giderlerine ayrılmıştır.",
    "Toplantıda alınan kararlar tutanağa geçirilerek katılımcılara gönderilmiştir.",
    "Müşteri memnuniyeti anketine toplam iki yüz kırk üç kişi katılmıştır.",
    "Görüşme sırasında çağrı merkezi kayıtları da incelenmiştir.",
    "Yönetim kurulu, yeni yatırım planını oy birliğiyle onaylamıştır.",
    "Eğitim programı üç modülden oluşur ve toplam altı hafta sürer.",
]


def text(rng, n):
    return " ".join(rng.choice(SENTENCES) for _ in range(n))


def font(doc, name, size):
    style = doc.styles["Normal"]
    style.font.name = name
    style.font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.append(fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attr), name)


def mixed(paragraph, rng, n=3):
    """A paragraph with a few bold and italic phrases in it."""
    for i in range(n):
        words = rng.choice(SENTENCES).split()
        cut = rng.randint(1, max(1, len(words) - 3))
        paragraph.add_run(" ".join(words[:cut]) + " ")
        mark = paragraph.add_run(" ".join(words[cut:cut + 2]))
        if i % 2 == 0:
            mark.bold = True
        else:
            mark.italic = True
        paragraph.add_run(" " + " ".join(words[cut + 2:]) + " ")


def hyperlink(paragraph, label, url):
    part = paragraph.part
    rid = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.append(color)
    rpr.append(underline)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = label
    t.set(qn("xml:space"), "preserve")
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def page_number(paragraph):
    run = paragraph.add_run()
    for kind, value in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = value
        run._r.append(el)


def picture(seed, w=600, h=360):
    rng = random.Random(seed)
    img = Image.new("RGB", (w, h), (240, 244, 248))
    d = ImageDraw.Draw(img)
    for i in range(8):
        x = 40 + i * 68
        bar = rng.randint(60, h - 60)
        d.rectangle([x, h - 30 - bar, x + 40, h - 30], fill=(40 + 20 * i, 90, 160))
    d.line([20, h - 30, w - 20, h - 30], fill=(30, 30, 30), width=3)
    out = io.BytesIO()
    img.save(out, "PNG")
    out.seek(0)
    return out


def columns(section, n):
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        section._sectPr.append(cols)
    cols.set(qn("w:num"), str(n))
    cols.set(qn("w:space"), "708")


# --- cases ------------------------------------------------------------------

def letter(rng):
    doc = Document()
    font(doc, "Carlito", 11)
    p = doc.add_paragraph("İzmir, 12 Ağustos 2026")
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph("Sayın Gülşen Işık,")
    for _ in range(3):
        mixed(doc.add_paragraph(), rng)
    p = doc.add_paragraph(text(rng, 4))
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.add_paragraph("Saygılarımla,")
    p = doc.add_paragraph()
    p.add_run("Ömer Çelik").bold = True
    p.add_run("\nGenel Müdür")
    return doc


def lists(rng):
    doc = Document()
    font(doc, "Liberation Sans", 11)
    doc.add_heading("Toplantı gündemi", 1)
    doc.add_paragraph(text(rng, 2))
    for _ in range(4):
        doc.add_paragraph(rng.choice(SENTENCES), style="List Bullet")
    doc.add_paragraph("Alınan kararlar:")
    for _ in range(5):
        doc.add_paragraph(rng.choice(SENTENCES), style="List Number")
    doc.add_paragraph("Ayrıntılar:")
    for i in range(6):
        doc.add_paragraph(rng.choice(SENTENCES), style="List Bullet 2" if i % 3 else "List Bullet")
    doc.add_paragraph(text(rng, 3))
    return doc


def tables(rng):
    doc = Document()
    font(doc, "Carlito", 10)
    doc.add_heading("Şube satış raporu", 1)
    doc.add_paragraph(text(rng, 2))
    t = doc.add_table(rows=6, cols=4)
    t.style = "Table Grid"
    head = ("Şube", "Çeyrek", "Satış (TL)", "Değişim")
    cities = ["İstanbul", "İzmir", "Ankara", "Muğla", "Bursa"]
    for j, v in enumerate(head):
        cell = t.cell(0, j)
        cell.text = ""
        cell.paragraphs[0].add_run(v).bold = True
        shade = OxmlElement("w:shd")
        shade.set(qn("w:fill"), "D9E2F3")
        cell._tc.get_or_add_tcPr().append(shade)
    for i, c in enumerate(cities, 1):
        row = (c, f"Q{rng.randint(1, 4)}", f"{rng.randint(100, 999)}.{rng.randint(100, 999)}", f"%{rng.randint(1, 40)}")
        for j, v in enumerate(row):
            t.cell(i, j).text = v
            if j >= 2:
                t.cell(i, j).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph(text(rng, 2))
    t = doc.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    merged = t.cell(0, 0).merge(t.cell(0, 2))
    merged.text = "Birleştirilmiş başlık hücresi"
    for i in (1, 2):
        for j in range(3):
            t.cell(i, j).text = rng.choice(["Evet", "Hayır", "Kısmen", "Belirsiz"])
    doc.add_paragraph(text(rng, 2))
    return doc


def two_columns(rng):
    doc = Document()
    font(doc, "Liberation Serif", 10)
    doc.add_heading("Kablosuz ağlarda enerji verimliliği", 1)
    doc.add_paragraph(text(rng, 3)).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    section = doc.add_section(WD_SECTION.CONTINUOUS)
    columns(section, 2)
    for i in range(7):
        if i % 3 == 0:
            doc.add_heading(f"{i // 3 + 1}. Bölüm", 2)
        doc.add_paragraph(text(rng, 4)).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return doc


def multipage(rng):
    doc = Document()
    font(doc, "Carlito", 11)
    section = doc.sections[0]
    section.header.paragraphs[0].text = "Filecosystem A.Ş. — Faaliyet Raporu 2026"
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    page_number(p)
    for h in range(4):
        doc.add_heading(f"{h + 1}. {rng.choice(['Giriş', 'Yöntem', 'Bulgular', 'Değerlendirme', 'Sonuç'])}", 1)
        for _ in range(4):
            doc.add_paragraph(text(rng, 4))
        if h == 1:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    return doc


def images(rng):
    doc = Document()
    font(doc, "Liberation Sans", 11)
    doc.add_heading("Aylık satış grafiği", 1)
    doc.add_paragraph(text(rng, 2))
    doc.add_picture(picture(1), width=Cm(12))
    cap = doc.add_paragraph("Şekil 1. Şubelere göre aylık satışlar")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].italic = True
    doc.add_paragraph(text(rng, 3))
    doc.add_picture(picture(2, 400, 400), width=Cm(6))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(text(rng, 2))
    return doc


def links(rng):
    doc = Document()
    font(doc, "Carlito", 11)
    doc.add_heading("Kaynaklar ve bağlantılar", 1)
    for label, url in (
        ("www.filecosystem.com", "https://www.filecosystem.com"),
        ("destek sayfası", "https://www.filecosystem.com/destek"),
        ("Gizlilik Politikası", "https://www.filecosystem.com/gizlilik"),
    ):
        p = doc.add_paragraph(rng.choice(SENTENCES) + " Ayrıntılar için ")
        hyperlink(p, label, url)
        p.add_run(" adresine bakınız.")
    doc.add_paragraph(text(rng, 3))
    return doc


def fonts(rng):
    doc = Document()
    font(doc, "Liberation Serif", 12)
    for name, size in (("Carlito", 11), ("Caladea", 12), ("Liberation Sans", 10), ("DejaVu Sans", 9), ("Liberation Serif", 14)):
        p = doc.add_paragraph()
        r = p.add_run(f"{name} {size} pt: ")
        r.bold = True
        r.font.name = name
        r = p.add_run(text(rng, 2))
        r.font.name = name
        r.font.size = Pt(size)
    p = doc.add_paragraph()
    r = p.add_run("Renkli ve altı çizili metin. ")
    r.font.color.rgb = RGBColor(0xC0, 0x1C, 0x28)
    r = p.add_run("Altı çizili bölüm.")
    r.underline = True
    p = doc.add_paragraph()
    r = p.add_run("BÜYÜK BAŞLIK 20 PT")
    r.font.size = Pt(20)
    r.bold = True
    return doc


def cv(rng):
    doc = Document()
    font(doc, "Carlito", 10.5)
    p = doc.add_paragraph()
    r = p.add_run("Şule Öztürk")
    r.bold = True
    r.font.size = Pt(22)
    doc.add_paragraph("Yazılım Mühendisi · İzmir · sule@example.com · +90 555 000 00 00")
    doc.add_heading("Deneyim", 2)
    for _ in range(3):
        t = doc.add_table(rows=1, cols=2)
        left, right = t.rows[0].cells
        left.text = ""
        left.paragraphs[0].add_run(rng.choice(["Kıdemli Geliştirici, Acme", "Geliştirici, Beta Ltd.", "Stajyer, Gama A.Ş."])).bold = True
        right.text = f"{rng.randint(2015, 2020)} – {rng.randint(2021, 2026)}"
        right.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for _ in range(2):
            doc.add_paragraph(rng.choice(SENTENCES), style="List Bullet")
    doc.add_heading("Eğitim", 2)
    doc.add_paragraph("Ege Üniversitesi, Bilgisayar Mühendisliği, 2015")
    doc.add_heading("Yetenekler", 2)
    doc.add_paragraph("Go, Python, TypeScript, PostgreSQL, Docker, Kubernetes")
    return doc


def invoice(rng):
    doc = Document()
    font(doc, "Liberation Sans", 10)
    p = doc.add_paragraph()
    r = p.add_run("FATURA")
    r.bold = True
    r.font.size = Pt(18)
    doc.add_paragraph("Fatura No: FE-2026-00481\nTarih: 03.09.2026\nVergi Dairesi: Karşıyaka")
    items = [("Danışmanlık hizmeti", 12, 1500), ("Yazılım lisansı", 3, 4200), ("Eğitim (gün)", 2, 3800), ("Bakım ücreti", 1, 950)]
    t = doc.add_table(rows=len(items) + 1, cols=4)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, v in enumerate(("Açıklama", "Miktar", "Birim fiyat", "Tutar")):
        t.cell(0, j).text = ""
        t.cell(0, j).paragraphs[0].add_run(v).bold = True
    total = 0
    for i, (name, qty, price) in enumerate(items, 1):
        total += qty * price
        for j, v in enumerate((name, str(qty), f"{price:,} TL".replace(",", "."), f"{qty * price:,} TL".replace(",", "."))):
            t.cell(i, j).text = v
            if j:
                t.cell(i, j).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for label, value in (("Ara toplam", total), ("KDV %20", total // 5), ("Genel toplam", total + total // 5)):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run(f"{label}: ")
        p.add_run(f"{value:,} TL".replace(",", ".")).bold = label == "Genel toplam"
    doc.add_paragraph(text(rng, 2)).runs[0].font.size = Pt(8)
    return doc


def report(rng):
    doc = Document()
    font(doc, "Caladea", 11)
    doc.add_heading("Yıllık değerlendirme raporu", 0)
    for h in range(5):
        doc.add_heading(f"{h + 1}. {rng.choice(['Amaç', 'Kapsam', 'Yöntem', 'Bulgular', 'Öneriler'])}", 1)
        for k in range(2):
            doc.add_heading(f"{h + 1}.{k + 1} Alt başlık", 2)
            for _ in range(2):
                p = doc.add_paragraph()
                mixed(p, rng, 2)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return doc


def layout(rng):
    doc = Document()
    font(doc, "Liberation Serif", 11)
    for align in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.JUSTIFY):
        doc.add_paragraph(text(rng, 3)).alignment = align
    p = doc.add_paragraph(text(rng, 3))
    p.paragraph_format.left_indent = Cm(2)
    p = doc.add_paragraph(text(rng, 3))
    p.paragraph_format.first_line_indent = Cm(1.25)
    p = doc.add_paragraph(text(rng, 3))
    p.paragraph_format.line_spacing = 1.5
    p = doc.add_paragraph(text(rng, 2))
    p.paragraph_format.space_before = Pt(18)
    return doc


CASES = [letter, lists, tables, two_columns, multipage, images, links, fonts, cv, invoice, report, layout]


def main(out):
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    for case in CASES:
        case(random.Random(case.__name__)).save(out / f"{case.__name__}.docx")
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out)] + [str(out / f"{c.__name__}.docx") for c in CASES],
        check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    print(f"{len(CASES)} cases in {out}")


if __name__ == "__main__":
    main(sys.argv[1])
