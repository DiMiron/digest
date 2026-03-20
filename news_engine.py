import feedparser
import urllib.parse
import requests
import os
import sys
from io import BytesIO
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import datetime


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                          is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    c = OxmlElement('w:color');
    c.set(qn('w:val'), '0000FF')
    rPr.append(c)
    u = OxmlElement('w:u');
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement('w:t');
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def create_digest(keywords_list, save_path):
    keywords = f"({' OR '.join(keywords_list)})"
    query = urllib.parse.quote(keywords)
    rss_url = f"https://news.google.com/rss/search?q={query}&hl=uk&gl=UA&ceid=UA:uk"
    feed = feedparser.parse(rss_url)

    if not feed.entries:
        return None

    doc = Document()

    # Додавання ЛОГОТИПА (шукаємо файл logo.png)
    logo = resource_path('logo.png')
    if os.path.exists(logo):
        section = doc.sections[0]
        header = section.header
        p_logo = header.paragraphs[0]
        p_logo.alignment = 1
        p_logo.add_run().add_picture(logo, width=Inches(1.2))

    doc.add_heading('Галузевий дайджест з архітектури, будівництва та житлово-комунального господарства України',
                    0).alignment = 1
    doc.add_paragraph(f"Архітектура | Будівництво | ЖКГ\nДата: {datetime.now().strftime('%d.%m.%Y')}").alignment = 1

    for entry in feed.entries[:12]:
        doc.add_heading(entry.title, level=2)

        if 'media_content' in entry:
            try:
                img_url = entry.media_content[0]['url']
                res = requests.get(img_url, timeout=5)
                doc.add_picture(BytesIO(res.content), width=Inches(4.5))
            except:
                pass

        p = doc.add_paragraph()
        p.add_run(f"Джерело: {entry.source.get('title')} | {entry.published}\n").italic = True
        p.add_run("Читати статтю: ")
        add_hyperlink(p, entry.link, "ДЖЕРЕЛО")
        doc.add_paragraph("-" * 35)

    doc.save(save_path)
    return save_path
