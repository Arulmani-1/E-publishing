import json
import urllib.request
import urllib.parse
import string
import re
from urllib.error import URLError

def clean_query_text(text: str) -> str:
    """
    Cleans up noise, unicode quotes/dashes, and common OCR or formatting artifacts
    that cause PubMed Entrez queries to fail.
    """
    if not text:
        return ""
    
    # Replace full-width Japanese / Unicode dashes with standard hyphen or space
    text = re.sub(r'[\uFF0D\u2010\u2011\u2012\u2013\u2014\u2015\u2212]', ' ', text)
    # Replace unicode quotes
    text = re.sub(r'[\u201C\u201D\u2018\u2019"\'`]', ' ', text)
    # Replace Greek symbols that PubMed struggles with in exact queries
    greek_map = {
        '\u2206': 'delta', '\u0394': 'delta', '\u03B4': 'delta',
        '\u03B1': 'alpha', '\u0391': 'alpha',
        '\u03B2': 'beta', '\u0392': 'beta',
        '\u03B3': 'gamma', '\u0393': 'gamma',
        '\u03BA': 'kappa', '\u039A': 'kappa'
    }
    for char, rep in greek_map.items():
        text = text.replace(char, rep)

    # Separate run-on words if detected
    text = re.sub(r'([a-z])(in|for|with|of|to|and)(cancer|tumour|tumor|patients|disease|lesions)\b', r'\1 \2 \3', text, flags=re.IGNORECASE)
    
    # Remove bracketed journal tags like [Japanese] or [PubMed]
    text = re.sub(r'\[.*?\]', ' ', text)
    
    # Remove trailing stray numbers/years (e.g. "Review. 9740" -> "Review.")
    text = re.sub(r'\s+\d{3,6}\.?$', '', text)
    
    # Normalize multiple whitespaces
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def execute_esearch(query: str) -> list:
    """Helper to execute an esearch query and return PMIDs."""
    if not query.strip():
        return []
    encoded_query = urllib.parse.quote_plus(query.strip())
    search_url = f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi?db=pubmed&term={encoded_query}&retmode=json&retmax=1&sort=relevance"
    req = urllib.request.Request(search_url, headers={'User-Agent': 'Mozilla/5.0'})
    try:
        with urllib.request.urlopen(req, timeout=10) as response:
            search_data = json.loads(response.read().decode('utf-8'))
        return search_data.get("esearchresult", {}).get("idlist", [])
    except Exception:
        return []

def fetch_from_crossref(query_text: str, verify_article: str = None) -> str | None:
    """
    Fallback resolver via Crossref API when an article is not indexed in PubMed MEDLINE.
    Retrieves full bibliographic metadata and returns a standard NLM/Vancouver citation with active DOI.
    """
    try:
        search_term = verify_article if verify_article else query_text
        cleaned_term = clean_query_text(search_term)
        encoded = urllib.parse.quote_plus(cleaned_term)
        url = f"https://api.crossref.org/works?query.bibliographic={encoded}&rows=1"
        req = urllib.request.Request(url, headers={'User-Agent': 'WordStylingApp/1.0 (mailto:admin@example.com)'})
        with urllib.request.urlopen(req, timeout=10) as response:
            data = json.loads(response.read().decode('utf-8'))
            
        items = data.get("message", {}).get("items", [])
        if not items:
            return None
            
        item = items[0]
        item_title = item.get("title", [""])[0] if item.get("title") else ""
        if not item_title:
            return None
            
        # Verify title overlap
        def normalize_words(s):
            s = clean_query_text(s)
            return set(s.translate(str.maketrans('', '', string.punctuation)).lower().split())
            
        bib_words = normalize_words(verify_article if verify_article else query_text)
        item_words = normalize_words(item_title)
        stop_words = {"a", "an", "the", "in", "on", "of", "and", "or", "for", "with", "at", "by", "to", "as", "is", "its", "into"}
        bib_meaningful = bib_words - stop_words
        if not bib_meaningful:
            bib_meaningful = bib_words
            
        matching = {bw for bw in bib_meaningful if bw in item_words or any(iw.startswith(bw[:4]) or bw.startswith(iw[:4]) for iw in item_words if len(bw) >= 4 and len(iw) >= 4)}
        overlap = len(matching) / len(bib_meaningful) if bib_meaningful else 0
        if overlap < 0.40 and len(matching) < 3:
            return None
            
        # Build formatted citation
        authors = item.get("author", [])
        author_strs = []
        for a in authors[:6]:
            fam = a.get("family", "")
            giv = a.get("given", "")
            initials = "".join([part[0] for part in giv.split() if part]) if giv else ""
            if fam:
                author_strs.append(f"{fam} {initials}".strip())
        if len(authors) > 6:
            author_text = ", ".join(author_strs) + ", et al"
        elif author_strs:
            author_text = ", ".join(author_strs)
        else:
            author_text = ""
            
        journal = item.get("container-title", [""])[0] if item.get("container-title") else ""
        issued = item.get("issued", {}).get("date-parts", [[None]])[0]
        year = issued[0] if issued and issued[0] else ""
        month = issued[1] if len(issued) > 1 and issued[1] else ""
        volume = item.get("volume", "")
        issue = item.get("issue", "")
        pages = item.get("page", "")
        doi = item.get("DOI", "")
        
        cit_parts = []
        if author_text:
            cit_parts.append(f"{author_text}.")
        cit_parts.append(f"{item_title.rstrip('.')}.")
        
        j_part = journal
        if year:
            j_part += f" {year}"
        if month:
            j_part += f" {month}"
        if volume:
            j_part += f";{volume}"
            if issue:
                j_part += f"({issue})"
            if pages:
                j_part += f":{pages}"
        elif pages:
            j_part += f":{pages}"
        j_part += "."
        cit_parts.append(j_part)
        
        if doi:
            cit_parts.append(f"https://doi.org/{doi}")
            
        crossref_citation = " ".join(cit_parts).strip()
        print(f"    [CrossRef] Success: Resolved via Crossref DOI ({len(crossref_citation)} chars)")
        return crossref_citation
    except Exception as e:
        return None

def fetch_pubmed_citation_api(query_text: str, verify_article: str = None) -> str | None:
    """
    Fetches formatted citations using NCBI PubMed API with intelligent fallbacks,
    and falls back to Crossref for non-MEDLINE/publisher-direct DOIs.
    """
    cleaned_query = clean_query_text(query_text)
    print(f"    [API] Searching PubMed for: {cleaned_query}")
    
    idlist = []
    try:
        idlist = execute_esearch(cleaned_query)
        
        if not idlist and verify_article:
            cleaned_title = clean_query_text(verify_article)
            first_author = query_text.split()[0] if query_text else ""
            
            # Subtitle split
            main_title_match = re.split(r'[:\-–—]', cleaned_title, maxsplit=1)
            main_title = main_title_match[0].strip() if main_title_match and len(main_title_match[0].split()) >= 3 else ""

            # Strategy 1: First Author + Main Title
            if first_author and main_title:
                author_main_query = f"{first_author} {main_title}"
                idlist = execute_esearch(author_main_query)

            # Strategy 2: Cleaned full title
            if not idlist:
                print(f"    [API] Relaxed search (Title Only): {cleaned_title}")
                idlist = execute_esearch(cleaned_title)
            
            # Strategy 3: Main title only
            if not idlist and main_title:
                print(f"    [API] Relaxed search (Main Title): {main_title}")
                idlist = execute_esearch(main_title)

            # Strategy 4: Author + First 4 title words
            if not idlist and first_author:
                title_words = cleaned_title.split()
                if len(title_words) >= 3:
                    short_title = " ".join(title_words[:4])
                    author_short_query = f"{first_author} {short_title}"
                    idlist = execute_esearch(author_short_query)

            # Strategy 5: Author + Key substantive medical keywords
            if not idlist and first_author:
                stop_words = {"a", "an", "the", "in", "on", "of", "and", "or", "for", "with", "at", "by", "to", "as", "is", "its", "into"}
                meaningful_words = [w for w in cleaned_title.split() if w.lower() not in stop_words and len(w) > 3]
                if len(meaningful_words) >= 2:
                    kw_query = f"{first_author} {' '.join(meaningful_words[:4])}"
                    print(f"    [API] Relaxed search (Keywords): {kw_query}")
                    idlist = execute_esearch(kw_query)

        pmid = idlist[0] if idlist else None
        if pmid:
            print(f"    [API] Found PMID: {pmid}")
        
    except Exception as e:
        print(f"    [API] Failed during search: {e}")
        pmid = None

    # Try fetching NLM citation from PubMed if PMID found
    if pmid:
        cite_url = f"https://api.ncbi.nlm.nih.gov/lit/ctxp/v1/pubmed/?format=citation&id={pmid}"
        try:
            req = urllib.request.Request(cite_url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=10) as response:
                cite_data = json.loads(response.read().decode('utf-8'))
                
            nlm_citation = cite_data.get("nlm", {}).get("orig")
            if nlm_citation:
                doi_match = re.search(r'doi:\s*(\S+)', nlm_citation, re.IGNORECASE)
                pmid_match = re.search(r'PMID:\s*(\d+)', nlm_citation, re.IGNORECASE)
                
                doi_val = None
                pmid_val = None
                
                if pmid_match:
                    pmid_val = pmid_match.group(1)
                if doi_match:
                    doi_val = doi_match.group(1)
                    if doi_val.endswith('.'):
                        doi_val = doi_val[:-1]
                        
                match = re.search(r'\s+(doi:|PMID:|PMCID:|Epub\s)', nlm_citation, re.IGNORECASE)
                if match:
                    new_citation = nlm_citation[:match.start()].strip()
                else:
                    new_citation = nlm_citation.strip()
                
                links = []
                if pmid_val:
                    links.append(f'https://www.ncbi.nlm.nih.gov/entrez/query.fcgi?cmd=Retrieve&db=PubMed&list_uids={pmid_val}&dopt=Abstract')
                if doi_val:
                    if not doi_val.startswith("http"):
                        links.append(f"https://doi.org/{doi_val}")
                    else:
                        links.append(doi_val)
                        
                if links:
                    nlm_citation = new_citation + " " + " ".join(links)

                if verify_article:
                    def normalize(s):
                        s = clean_query_text(s)
                        return s.translate(str.maketrans('', '', string.punctuation)).lower().strip()
                    
                    bib_words = set(normalize(verify_article).split())
                    stop_words = {"a", "an", "the", "in", "on", "of", "and", "or", "for", "with", "at", "by", "to", "as", "is", "its", "into"}
                    bib_meaningful = bib_words - stop_words or bib_words
                    nlm_words = set(normalize(nlm_citation).split())
                    
                    matching_words = {
                        bw for bw in bib_meaningful
                        if bw in nlm_words or any(nw.startswith(bw[:4]) or bw.startswith(nw[:4]) for nw in nlm_words if len(bw) >= 4 and len(nw) >= 4)
                    }
                    overlap = len(matching_words) / len(bib_meaningful)
                    
                    if overlap >= 0.30 or len(matching_words) >= 3:
                        print(f"    [API] Success: Citation retrieved ({len(nlm_citation)} chars)")
                        return nlm_citation
                    else:
                        print(f"    [API] PubMed mismatch (overlap {overlap:.2f}), trying Crossref...")
        except Exception:
            pass

    # Fallback to Crossref API
    print("    [API] Trying CrossRef bibliographic lookup...")
    crossref_res = fetch_from_crossref(query_text, verify_article)
    if crossref_res:
        return crossref_res

    print("    [API] Failed: No matching citation found across PubMed/CrossRef.")
    return None
