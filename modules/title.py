import re
from .utils import clean_text
from .author import extract_running_author, is_probable_author_line
from .styles import apply_title_style, apply_front_matter_style
from .rules import format_article_title

JOURNAL_NAME = 'Gazzetta Medica Italiana - Archivio per le Scienze Mediche'
JOURNAL_YEAR = '2026'
JOURNAL_VOLUME = ' mese; 185(0):000–000'
DOI_TEXT = 'XXXXX'
PUBLISHER_LINE = '© 2026 EDIZIONI MINERVA MEDICA'
ONLINE_LINE = 'Online version at https://www.minervamedica.it'

def is_probable_title(para, is_first=False):
    text = clean_text(para.text)
    if not text:
        return False
    
    text_runs = [r for r in para.runs if r.text.strip()]
    is_fully_bold = False
    if text_runs:
        is_fully_bold = all(r.bold for r in text_runs)
        
    if len(text.split()) < 5:
        return False
        
    skip = ["abstract", "keywords", "introduction", "references", "title page", "background"]
    if text.lower() in skip:
        return False
        
    if text.endswith(".") and not is_first:
        return False
        
    if is_first:
        return True
        
    words = text.split()
    caps = 0
    for w in words:
        w = re.sub(r"[^A-Za-z]", "", w)
        if not w:
            continue
        if w[0].isupper():
            caps += 1
            
    ratio = caps / max(len(words), 1)
    if ratio >= 0.70 or is_fully_bold:
        return True
    return False

def style_title(paragraph):
    text = clean_text(paragraph.text)
    text = format_article_title(text)
    apply_title_style(paragraph, text=text)

def create_running_title(title):
    title = clean_text(title)
    title = re.split(r"[:\-]", title)[0]
    words = title.split()
    short_words = []
    
    for w in words:
        temp = " ".join(short_words + [w])
        if len(temp) > 45:
            break
        short_words.append(w)
        
    return " ".join(short_words).upper()

def detect_article_type(title):
    title = clean_text(title).lower()
    if "case report" in title:
        return "CASE REPORT"
    if "review" in title:
        return "REVIEW"
    if "meta-analysis" in title:
        return "REVIEW"
    if "letter" in title:
        return "LETTER TO THE EDITOR"
    if "technical note" in title:
        return "TECHNICAL NOTE"
    return "ORIGINAL ARTICLE"

def get_journal_info(filename):
    fname = filename.lower()
    if "eur j oral maxillofac" in fname or "european journal of oral" in fname:
        return "European Journal of Oral and Maxillofacial Surgery 2026 mese;10", "Eur J Oral Maxillofac Surg 2026;10:000-000"
    elif "chirurgia" in fname:
        return "Chirurgia 2026 mese;39:000-000", "Chirurgia 2026 mese;39:000-000"
    elif "otorhinolaryngology" in fname:
        return "Otorhinolaryngology 2026 mese;76(0):000-000", "Otorhinolaryngology 2026;76:000-000"
    elif "minerva respir" in fname or "minerva respiratory medicine" in fname:
        return "Minerva Respiratory Medicine 2026 mese;65(0):000-000", "Minerva Respir Med 2026;65:000-000"
    elif "minerva psychiatry" in fname:
        return "Minerva Psychiatry 2025 mese;65(0):000-000", "Minerva Psychiatry 2025;65:000-000"
    else:
        return "Gazzetta Medica Italiana - Archivio per le Scienze Mediche 2026 mese;185(0):000-000", "Gazz Med Ital - Arch Sci Med 2026;185:000-000"

def insert_front_matter(doc, title_para, title_text, filename=""):
    paragraphs = doc.paragraphs
    title_index = -1
    for i, p in enumerate(paragraphs):
        if p._element == title_para._element:
            title_index = i
            break
            
    running_author = ""
    for i in range(title_index + 1, min(title_index + 8, len(paragraphs))):
        txt = clean_text(paragraphs[i].text)
        if is_probable_author_line(txt):
            running_author = extract_running_author(txt)
            break
            
    running_title = create_running_title(title_text)
    article_type = detect_article_type(title_text)
    front_matter_str, _ = get_journal_info(filename)
    
    front_matter_lines = [
        ("NOTES", "NOTES FOR THE AUTHORS:"),
        ("NOTE_TEXT", "• Keywords “Waiting times,” “Outpatient pharmacy,” and “Waste identification” are not found in https://www.ncbi.nlm.nih.gov/mesh/."),
        ("BLANK", ""),
        ("RUNNING_AUTHOR", running_author),
        ("RUNNING_TITLE", running_title),
        ("PUBLISHER", PUBLISHER_LINE),
        ("ONLINE", ONLINE_LINE),
        ("JOURNAL", front_matter_str),
        ("DOI", f"DOI: {DOI_TEXT}"),
        ("ARTICLE_TYPE", article_type),
        ("BLANK", "")
    ]
    
    for item_type, line in front_matter_lines:
        new_para = title_para.insert_paragraph_before(line)
        if not line:
            continue
        apply_front_matter_style(new_para, line, item_type)
