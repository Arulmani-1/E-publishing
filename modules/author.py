import re
from .utils import clean_text
from .styles import (
    apply_author_paragraph_style,
    apply_author_firstname_style,
    apply_author_lastname_style,
    apply_author_superscript_style
)
from .rules import format_author_name

def is_probable_author_line(text):
    text = clean_text(text)
    if len(text.split()) > 40:
        return False
        
    affiliation_words = ["department", "university", "hospital", "faculty", "institute", "college", "clinic", "school"]
    lower = text.lower()
    
    if "running title" in lower:
        return False
        
    for word in affiliation_words:
        if word in lower:
            return False
            
    words = text.split()
    names = 0
    for i in range(len(words)-1):
        w1, w2 = words[i], words[i+1]
        if w1 and w2 and w1[0].isupper() and w2[0].isupper():
            names += 1
    if names >= 2:
        return True
    return False

def parse_author(author_text):
    author_text = clean_text(author_text)
    sup_match = re.search(r"([\d\*\†\‡\,]+)$", author_text)
    superscript = ""
    if sup_match:
        superscript = sup_match.group(1)
        author_text = author_text[:sup_match.start()].strip()
        
    # Remove degrees or positions in parentheses (e.g., (MD))
    author_text = re.sub(r'\s*\([^)]*\)', '', author_text).strip()
        
    tokens = author_text.split()
    firstname_tokens = []
    lastname_tokens = []
    
    for token in tokens:
        clean_tok = "".join(c for c in token if c.isalpha())
        if clean_tok and clean_tok.isupper():
            lastname_tokens.append(token)
        else:
            firstname_tokens.append(token.capitalize())
            
    if not lastname_tokens and tokens:
        lastname_tokens.append(tokens[-1])
        firstname_tokens = tokens[:-1]
        
    firstname = " ".join(firstname_tokens)
    lastname = " ".join(lastname_tokens)
    
    firstname, lastname = format_author_name(firstname, lastname)
    
    return {
        "firstname": firstname,
        "lastname": lastname,
        "superscript": superscript
    }

def style_authors(paragraph):
    text = clean_text(paragraph.text)
    text = re.sub(r"^(authors?)\s*:\s*", "", text, flags=re.I).strip()
    paragraph.clear()
    
    authors = re.split(r',\s*(?=[A-Z])', text)
    authors = [a.strip() for a in authors if a.strip()]
    
    for idx, author in enumerate(authors):
        parsed = parse_author(author)
        firstname = parsed["firstname"]
        lastname = parsed["lastname"]
        superscript = parsed["superscript"]
        
        if firstname:
            run_fn = paragraph.add_run(firstname + " ")
            apply_author_firstname_style(run_fn)
            
        if lastname:
            run_ln = paragraph.add_run(lastname)
            apply_author_lastname_style(run_ln)
            
        if superscript:
            run_space = paragraph.add_run(" ")
            apply_author_firstname_style(run_space)
            for char in superscript:
                run_sup = paragraph.add_run(char)
                if char == '*':
                    apply_author_firstname_style(run_sup)
                else:
                    apply_author_superscript_style(run_sup)
            
        if idx < len(authors) - 1:
            sep = paragraph.add_run(", ")
            apply_author_firstname_style(sep)
            
    apply_author_paragraph_style(paragraph)


def extract_running_author(author_line):

    text = clean_text(author_line)

    authors = re.split(r',\s*(?=[A-Z])', text)

    if not authors:
        return ""

    first_author = authors[0]
    
    # Strip trailing numbers, asterisks, commas, and spaces from the name
    first_author = re.sub(r'[\d\*\†\‡\,\s]+$', '', first_author.strip()).strip()

    # Remove degrees or positions in parentheses
    first_author = re.sub(r'\s*\([^)]*\)', '', first_author).strip()

    tokens = first_author.split()

    # find uppercase surname
    for token in reversed(tokens):

        clean_tok = "".join(c for c in token if c.isalpha())

        if clean_tok.isupper() and len(clean_tok) > 1:

            return clean_tok.upper()

    # fallback
    if tokens:
        clean_tok = "".join(c for c in tokens[-1] if c.isalpha())
        return clean_tok.upper()

    return ""

def get_citation_author_list(authors_line):
    text = clean_text(authors_line)
    text = re.sub(r"^(authors?)\s*:\s*", "", text, flags=re.I).strip()
    authors = re.split(r',\s*(?=[A-Z])', text)
    authors = [a.strip() for a in authors if a.strip()]
    
    formatted_authors = []
    for author in authors:
        parsed = parse_author(author)
        firstname = parsed["firstname"]
        lastname = parsed["lastname"]
        
        surname = lastname.title() if lastname else ""
        initials = "".join([part[0].upper() for part in firstname.split() if part and part[0].isalpha()])
        
        name_str = f"{surname} {initials}".strip()
        if name_str:
            formatted_authors.append(name_str)
            
    return formatted_authors
