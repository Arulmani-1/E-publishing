import re
from .utils import clean_text
from .styles import apply_affiliation_style
from .rules import format_affiliation

def is_probable_affiliation(text):
    text = clean_text(text)
    if not text:
        return False
    if len(text.split()) > 40:
        return False
        
    lower = text.lower()
    keywords = [
        "department", "university", "hospital", "faculty", "school", 
        "college", "institute", "division", "clinic", "laboratory", 
        "medical center", "research center", "health center", "medicine",
        "service", "group", "policlinico", "azienda", "unit", "foundation", "society",
        "departamento", "universidade", "faculdade", "medicina", "hospitalar", "universitário", "universitario"
    ]
    
    # Check if it starts with an affiliation marker (number, asterisk, dagger, etc. followed by space)
    starts_with_marker = bool(re.match(r"^[\d\*\†\‡\,]+\s+", text))
    
    keyword_found = False
    for k in keywords:
        if k in lower:
            keyword_found = True
            break
            
    if starts_with_marker or keyword_found:
        return True
        
    return False

def style_affiliation(paragraph):
    text = clean_text(paragraph.text)
    
    # Capture label (including optional punctuation) to separate it from the text
    import unicodedata
    match = re.match(r"^([\d,\*\†\‡]+)(?:\s*[-.]\s*|\s*)(.*)$", text)
    if match:
        label_part = unicodedata.normalize('NFKC', match.group(1).strip())
        affiliation_part = match.group(2).strip()
    else:
        label_part = ""
        affiliation_part = text
        
    affiliation_part = format_affiliation(affiliation_part)
        
    apply_affiliation_style(paragraph, label=label_part, text=affiliation_part)

