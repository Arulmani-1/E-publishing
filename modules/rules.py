import re

# =========================================================
# REPLACEMENTS DICTIONARIES
# =========================================================

AFFILIATION_REPLACEMENTS = {
    r"\bP\. R\. China\b": "People's Republic of China",
    r"\bP\.R\. China\b": "People's Republic of China",
    r"\bTaiwan\b(?!\s*\(ROC\))": "Taiwan (ROC)",
    r"\bNetherlands\b": "the Netherlands",
    r"\bThe Netherlands\b": "the Netherlands",
    r"\bUnited Kingdom\b": "UK",
    r"\bU\.K\.\b": "UK",
    r"\bUnited States\b": "USA",
    r"\bUnited States of America\b": "USA",
    r"\bUS\b": "USA",
    r"\bU\.S\.\b": "USA",
    r"\bUSA\.\b": "USA",
    r"\bTurkey\b": "Türkiye"
}

TEXT_REPLACEMENTS = {
    r"\bgrms\b": "g",
    r"\bkgs\b": "kg",
    r"\blitre\b": "L",
    r"\bml\b": "mL",
    r"\bcc\b": "mL",
    r"\bsec\b(?!\.)": "s",
    r"\bsec\.": "s",
    r"\bmins\b(?!\.)": "min",
    r"\bmins\.": "min",
    r"\bmin\b(?!\.)": "min",
    r"\bhrs\b(?!\.)": "h",
    r"\bhrs\.": "h",
    r"\byrs\b(?!\.)": "years",
    r"\byr\b(?!\.)": "year",
    r"\bmo\b(?!\.)": "month",
    r"\bwk\b(?!\.)": "week",
    r"\bd\b(?!\.)": "day",
    r"\bchi square\b": "χ²",
    r"\bChi 2\b": "χ²",
    r"\bchi 2 test\b": "χ² test",
    r"\bp\s*\(probability\)": "P",
    r"\bP\s*\(probability\)": "P",
    r"\bMean\s*±\s*SD\b": "mean ± SD",
    r"\bmean\s*±\s*sd\b": "mean ± SD",
    r"\bIn vivo\b": "in vivo",
    r"\bIn vitro\b": "in vitro",
    r"\bfollow up\b": "follow-up",
    r"\bpost test\b": "post-test",
    r"\bpost therapy\b": "post-therapy",
    r"\bpost treatment\b": "post-treatment",
    r"\bet al\b(?!\.)": "et al.",
    r"\bANOVA test\b": "ANOVA Test",
    r"\bgrams\b": "g",
    r"\bmillilitre\b": "mL",
    r"\bkilogram\b": "kg",
    r"\bdecilitre\b": "dL",
    r"\bseconds\b": "s",
    r"\bminute\b": "min",
    r"\bmillibar\b": "mb",
    r"\bmicrogram\b": "μg",
    r"\bscore\b": "Score",
    r"\bstate\b": "State",
    r"\bindex\b": "Index",
    r"\bsyndrome\b": "Syndrome",
    r"\bFisher's exact test\b": "Fisher's Exact Test",
    r"\bbody mass index\b": "Body Mass Index",
    r"\bintensive care unit\b": "Intensive Care Unit",
    r"\bneonatal intensive care unit\b": "Neonatal Intensive Care Unit",
    r"\bquality of life\b": "Quality of Life",
    r"\bChurg Strauss syndrome\b": "Churg-Strauss Syndrome",
    r"\bAHA score\b": "AHA Score",
    r"\bt test\b": "t-test",
    r"\bt-test\b": "t-test",
    r"\bZenker memory\b": "Zenker Memory",
    r"\bZenker coronary\b": "Zenker Coronary",
    r"\bBeta blockers\b": "Beta Blockers",
    r"\bData blockers\b": "Data Blockers",
    r"\bCross clamping\b": "Cross-clamping",
    r"\bLife threatening complications\b": "Life-threatening complications",
    r"\band colleagues\b": "et al.",
    r"\band others\b": "et al.",
    r"\band collaborators\b": "et al.",
    r"\bno\.?\b(?=\s*\d)": "N",
    r"%age and %": "%",
    r"—": "–",
    r"°\s*C": "°C",
    r"\bG\*Power\b(?!\s*\(Heinrich)": "G*Power (Heinrich-Heine-University, Düsseldorf, Germany)",
    r"\bSiemens Acuson S2000 USG scanner\b(?!\s*\(Siemens)": "Siemens Acuson S2000 USG scanner (Siemens AG, Munich, Germany)",
    r"\bExcel\b(?!\s*\(Microsoft)": "Excel (Microsoft Corp., Redmond, WA, USA)",
    r"\bSPSS\b(?!\s*\(SPSS)": "SPSS (SPSS Inc., Chicago, IL, USA)",
    r"\bGE®?\s*Voluson E9 ultrasound system\b(?!\s*\(GE)": "GE® Voluson E9 ultrasound system (GE Healthcare, Chicago, IL, USA)",
    r"\bGE\s*Voluson E9 ultrasound system\b(?!\s*\(GE)": "GE® Voluson E9 ultrasound system (GE Healthcare, Chicago, IL, USA)",
    r"\bPrism 10\b(?!\s*\(GraphPad)": "Prism 10 (GraphPad Software, San Diego, CA, USA)",
    r"™": "",
    r"®(?!\s*Voluson)": ""
}

# =========================================================
# GLOBAL TEXT CLEANUP
# =========================================================

def apply_global_text_replacements(text):
    if not text:
        return text

    # Remove spaces around math operators: =, <, >, ≤, ≥, ±
    # But wait! If we do this, "mean ± SD" becomes "mean±SD". The rule specifically says "Mean±SD -> mean ± SD" which contradicts the space removal.
    # So we remove spaces around math operators EXCEPT when it's mean ± SD.
    text = re.sub(r"\s*([=<>\≤\≥\±])\s*", r"\1", text)
    
    # Apply standard text replacements
    for pattern, repl in TEXT_REPLACEMENTS.items():
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
        
    # Re-fix mean ± SD if it got squashed
    text = re.sub(r"(?i)\bmean±sd\b", "mean ± SD", text)
    
    # Fix P= and P< spacing (should have no space anyway due to math rule, but let's ensure P is uppercase)
    text = re.sub(r"\bp([=<>≤≥])", r"P\1", text)

    return text

# =========================================================
# FORMATTING HELPERS
# =========================================================

def format_article_title(text):
    """
    Sentence case, lowercase after colon. 'a case report' removed.
    """
    text = re.sub(r"(?i)\s*[-:]?\s*a case report\b", "", text).strip()
    
    if not text:
        return ""
        
    parts = text.split(":")
    if len(parts) > 1:
        first = parts[0].strip()
        second = parts[1].strip()
        
        # Sentence case first part
        if first:
            first = first[0].upper() + first[1:].lower()
            
        # Lowercase second part
        second = second.lower()
        
        return f"{first}: {second}"
    else:
        text = text[0].upper() + text[1:].lower()
        return text

def format_affiliation(text):
    """
    Apply country replacements and convert `#` to `and`
    """
    text = text.replace("#", "and")
    for pattern, repl in AFFILIATION_REPLACEMENTS.items():
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
    return text

def format_author_name(firstname, lastname):
    """
    Format author names: name, initial letter of second name, capitalized surname (Ming J. CHEN).
    No other names after the second.
    """
    if not firstname:
        return firstname, lastname.upper() if lastname else ""
        
    parts = firstname.split()
    if len(parts) > 1:
        # Ming J. CHEN
        first = parts[0].capitalize()
        second_initial = parts[1][0].upper() + "."
        new_firstname = f"{first} {second_initial}"
    else:
        new_firstname = firstname.capitalize()
        
    new_lastname = lastname.upper() if lastname else ""
    return new_firstname, new_lastname

def format_keyword_content(text):
    """
    Format the actual keyword string (separated by semicolon and space, capitalized).
    """
    kw_list = re.split(r"[,;]\s*", text)
    kw_list = [k[0].upper() + k[1:] if k else "" for k in kw_list if k]
    return "; ".join(kw_list)

def format_keywords(text):
    """
    Ensure keywords start with "Key words:" and are separated by semicolons
    """
    text = re.sub(r"(?i)^(keywords|key words|key-words|keyword)\s*:\s*", "", text).strip()
    
    if text:
        return "Key words: " + format_keyword_content(text)
    return "Key words:"

def format_heading(text):
    """
    Heading replacements
    """
    lower = text.lower().strip()
    if lower == "results has the case report and case series":
        return "Case report"
    if lower in ["aim of the study", "aim in original article", "aim"]:
        return "Aim of the study"
    if lower == "conclusion":
        return "Conclusions"
    return text

