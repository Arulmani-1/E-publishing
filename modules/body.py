import re
from .utils import clean_text
from .styles import apply_body_style, apply_head_style, apply_dropcap_style, apply_post_head_style
from .rules import apply_global_text_replacements, format_heading

HEAD1_PATTERNS = [
    r"^Introduction$",
    r"^Materials and Methods$",
    r"^Materials & Methods$",
    r"^Methods$",
    r"^Methodology$",
    r"^Results$",
    r"^Discussion$",
    r"^Conclusion$",
    r"^Conclusions$",
    r"^Results and Discussion$",
    r"^Discussion and Conclusion$",
]

def is_paragraph_heading(para, text):
    runs = [r for r in para.runs if r.text.strip()]
    is_bold = bool(runs and all(r.bold for r in runs))
    is_italic = bool(runs and all(r.italic for r in runs))
    is_all_caps = text.isupper() and any(c.isalpha() for c in text)
    style_name = para.style.name.lower() if para.style else ""
    
    # Check for Standard IMRAD headings (ignore case)
    if any(re.match(pattern, text, re.IGNORECASE) for pattern in HEAD1_PATTERNS):
        return True, 1
    # Simple heuristic for detecting headings
    elif len(text.split()) <= 15 and not text.endswith("."):
        if "heading 1" in style_name or (is_bold and is_all_caps):
            return True, 1
        elif "heading 2" in style_name or is_bold:
            return True, 2
        elif "heading 3" in style_name or is_italic:
            return True, 3
            
    return False, 0

def to_title_case(s):
    words = s.split()
    if not words: return s
    small_words = {'and', 'or', 'the', 'a', 'an', 'in', 'on', 'at', 'to', 'for', 'of', 'with', 'by'}
    return ' '.join([w.capitalize() if i == 0 or w.lower() not in small_words else w.lower() for i, w in enumerate(words)])

def style_body(para, should_apply_dropcap=False, last_was_heading=False):
    text = clean_text(para.text)
    if not text:
        return False, False, False
        
    is_heading, level = is_paragraph_heading(para, text)
            
    if is_heading:
        text = format_heading(text)
        
        # If it's Conclusion(s), it must be Head2 and Title Case
        if re.match(r'^Conclusions?$', text.strip(), re.IGNORECASE):
            level = 2
            text = text.strip().capitalize()
        elif level == 1:
            text = to_title_case(text.lower())
        elif level in [2, 3]:
            # sentence case
            text = text[0].upper() + text[1:].lower() if text else ""
            
        apply_head_style(para, level, text)
        return True, False, True
    else:
        # Regular body text
        if should_apply_dropcap:
            apply_dropcap_style(para)
            return False, True, False
        else:
            if last_was_heading:
                apply_post_head_style(para)
            else:
                apply_body_style(para)
            return False, False, False
