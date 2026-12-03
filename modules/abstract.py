import re
from .utils import clean_text
from .styles import apply_abstract_title_style, apply_abstract_text_style

def is_structured_abstract(text):
    text = clean_text(text)
    lower = text.lower()
    
    if "abstract" in lower and len(text.split()) < 5:
        return False
        
    structured_heads = [
        "background:", "background :", "background", "aim:", "aim :", "aim", 
        "objective:", "objective :", "objective", "methods:", "methods :", "methods", 
        "materials and methods:", "materials and methods :", "materials and methods", 
        "results:", "results :", "results", "conclusion:", "conclusion :", "conclusion", 
        "conclusions:", "conclusions :", "conclusions",
        "introduction:", "introduction :", "introduction",
        "evidence acquisition:", "evidence acquisition :", "evidence acquisition",
        "evidence synthesis:", "evidence synthesis :", "evidence synthesis"
    ]
    
    for h in structured_heads:
        if lower.startswith(h):
            return True
            
    return False

def process_structured_abstract(doc, para, add_title=False):
    text = clean_text(para.text)
    pattern = re.compile(r"(BACKGROUND|AIM|OBJECTIVE|METHODS|MATERIALS AND METHODS|RESULTS|CONCLUSION|CONCLUSIONS|INTRODUCTION|EVIDENCE ACQUISITION|EVIDENCE SYNTHESIS)\s*:\s*", re.IGNORECASE)
    parts = pattern.split(text)
    
    if len(parts) <= 1:
        apply_abstract_text_style(para, text=text)
        return
        
    structured_blocks = []
    
    if parts[0].strip():
        structured_blocks.append(("", parts[0].strip()))
        
    for i in range(1, len(parts), 2):
        kw = parts[i].upper() + ":"
        content = parts[i+1].strip() if i+1 < len(parts) else ""
        structured_blocks.append((kw, content))
        
    if add_title:
        title_para = para.insert_paragraph_before("")
        apply_abstract_title_style(title_para, text="ABSTRACT")
        
    # First block replaces current para
    first_kw, first_text = structured_blocks[0]
    apply_abstract_text_style(para, keyword=first_kw + " " if first_kw else None, text=first_text)
    current_para = para
    
    for kw, content in structured_blocks[1:]:
        new_para = doc.add_paragraph()
        current_para._element.addnext(new_para._element)
        apply_abstract_text_style(new_para, keyword=kw + " " if kw else None, text=content)
        current_para = new_para

def style_abstract_heading(paragraph):
    text = clean_text(paragraph.text)
    apply_abstract_title_style(paragraph, text=text)
