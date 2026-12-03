import re
from .utils import clean_text
from .styles import apply_corresponding_style

def is_corresponding_author(text):

    text = clean_text(text)

    if not text:
        return False

    # A corresponding author block is usually in the front matter and is relatively short
    if len(text.split()) > 50:
        return False

    lower = text.lower()

    # -----------------------------------------
    # KEYWORDS
    # -----------------------------------------

    # Match specific corresponding/contact indicators
    # We require a colon or it must be a very short line to avoid matching body text sentences
    keywords = [
        "corresponding author:", "correspondence to:", "correspondence:", 
        "e-mail:", "email:", "e-mail :", "email :", 
        "corres author:"
    ]
    
    for k in keywords:
        if k in lower:
            return True
            
    if len(text.split()) < 10:
        short_keywords = ["corresponding author", "correspondence", "correspondence to", "corres author"]
        for k in short_keywords:
            if lower.startswith(k):
                return True

    # Check for email address match alongside other contact markers
    if "@" in lower and ("mail" in lower or "address" in lower or "corresponding" in lower or "contact" in lower or "author" in lower):
        return True

    # -----------------------------------------
    # STARTS WITH * AND CONTAIN CORRESPOND/EMAIL
    # Example:
    # * Corresponding author...
    # -----------------------------------------

    if text.startswith("*") and ("correspond" in lower or "mail" in lower or "contact" in lower):
        return True

    return False


def style_corresponding_author(paragraph):

    text = clean_text(paragraph.text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip()

    # -----------------------------------------
    # ENFORCE *Corresponding author:
    # -----------------------------------------
    
    # Strip existing asterisks at start
    text = re.sub(r"^[\*\†\‡\s]+", "", text)
    
    # Strip varying labels like "Correspondence:", "Corresponding author:", "email:", etc at the very beginning
    text = re.sub(r"(?i)^(correspondence( to)?|corresponding author|corres author|contact|e?-?mail)\s*[:-]?\s*", "", text)
    
    # Prefix it correctly
    if text:
        text = f"*Corresponding author: {text}"
    else:
        text = "*Corresponding author:"

    apply_corresponding_style(paragraph, symbol="", text=text)


def merge_corresponding_block(paras):
    if not paras:
        return

    main_para = paras[0]

    joined_text = []
    for p in paras:
        t = clean_text(p.text).replace("\xa0", " ")
        t = re.sub(r"\s+", " ", t).strip()
        if t:
            joined_text.append(t)

    joined_text = " ".join(joined_text)

    main_para.clear()
    main_para.text = joined_text
    style_corresponding_author(main_para)

    for p in paras[1:]:
        try:
            p._element.getparent().remove(p._element)
        except Exception:
            p.clear()
