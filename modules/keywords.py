from .utils import clean_text
from .styles import apply_keywords_title_style, apply_keywords_text_style
from .rules import format_keywords

def process_keywords(para):
    text = clean_text(para.text)
    lower = text.lower()
    
    if not any(lower.startswith(k) for k in ["keywords", "key words", "key-words"]):
        return False, False
        
    formatted = format_keywords(text)
    
    para.clear()
    
    # Check if there is content after "Key words: "
    if len(formatted) > 11:
        content = formatted[11:].strip()
        apply_keywords_title_style(para, text="Key words: ")
        run = para.add_run(content)
        apply_keywords_text_style(para)
        return True, True
    else:
        apply_keywords_title_style(para, text="Key words:")
        return True, False
