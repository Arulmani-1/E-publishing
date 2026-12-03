import re

def parse_reference(text): 
    """
    Parses a reference string into a list of tuples: (style_name, text_chunk)
    Styles:
      bib_number, bib_surname, bib_fname, bib_etal,
      bib_article, bib_journal, bib_year, bib_volume, bib_issue, bib_fpage, bib_lpage
    """
    parsed = []

    # ── 1. REFERENCE NUMBER ───────────────────────────────────────────────────
    num_match = re.match(r'^(\s*)(\[?\d+\]?\.?)(.*)', text, flags=re.DOTALL)
    if num_match:
        spacing = num_match.group(1)
        number  = num_match.group(2)
        rest    = num_match.group(3)
        if spacing:
            parsed.append((None, spacing))
        parsed.append(("bib_number", number))
    else:
        # No leading number found, parse the whole text as the reference body
        rest = text

    if not rest.strip():
        return parsed

    # ── 2. STRIP TRAILING URL / [Internet] BLOCK ──────────────────────────────
    # Removes:  [Internet]. 2023 May 9 [cited ...]; Available from: https://...
    # Also:     Available from: https://...
    # Also:     any trailing https://...
    # Must happen BEFORE pub_match so the URL doesn't confuse the regex.
    url_block = ""
    url_match = re.search(r'\s*(?:\[Internet\]\.?\s*)?(?:\[\s*cited[^\]]*\]\s*)?(?:(?:Available from|Available at):\s*)?(?:https?://\S+(?:\s+https?://\S+)*)$', rest, flags=re.IGNORECASE)
    if url_match:
        url_block = rest[url_match.start():]
        url_block = re.sub(r'(?i)(Available from|Available at):\s*', '', url_block)
        rest = rest[:url_match.start()].strip()


    # Do not strip bare [Internet] - users want to keep it as part of the journal name or title.

    # ── 3. EXTRACT PUBLICATION DATA FROM THE END ──────────────────────────────
    # Matches patterns like:
    #   2020. p. 69–74.          (book chapter with p.)
    #   2023 May 9;329(18):1605. (journal with date in year field)
    #   2022 Feb 15;10..         (volume only, no pages)
    #   2024 Jun 1;12(12)..      (volume+issue, no pages)
    #   2013;231(4):305-14.      (standard)
    #   2018 May 1;47(3):367–73. (en-dash page range)

    pub_match = re.search(
        r'\s*'
        r'(?:'
            # Branch 1: With Year
            r'\(?(?P<year>\d{4}(?:\s+[A-Za-z]+(?:\s+\d+)?)?)\)?'          # year (+ optional Month [Day])
            r'(?:(?:[;,]\s*|\s+)'
                r'(?P<vol1>[^\(:;\s]+?)'                           # volume (lazy)
                r'(?:\((?P<iss1>[^)]+)\))?'                      # optional (issue)
                r'(?:\s*:\s*'
                    r'(?:p\.\s*)?'                       # optional "p." for books
                    r'(?P<fpage1>[A-Za-z0-9]+)'                    # fpage
                    r'(?:\s*[-\u2013\u2014]\s*(?P<lpage1>[A-Za-z0-9]+))?'  # optional -lpage
                r')?'
            r')?'
        r'|'
            # Branch 2: No Year (must have a colon to identify as publication data)
            r'(?P<vol2>[^\(:;\s]+?)?'                 # volume (optional, no space at start)
            r'(?:\((?P<iss2>[^)]+)\))?'                      # optional (issue)
            r'\s*:\s*'                                       # REQUIRED colon
            r'(?:p\.\s*)?'
            r'(?P<fpage2>[A-Za-z0-9]+)'                      # fpage
            r'(?:\s*[-\u2013\u2014]\s*(?P<lpage2>[A-Za-z0-9]+))?'  # optional -lpage
        r')'
        r'\.?\s*\.?\s*$',                            # trailing dots (refs end with "..")
        rest
    )

    if pub_match:
        pub_start  = pub_match.start()
        main_text  = rest[:pub_start].strip()

        year       = (pub_match.group('year') or "").strip()
        volume     = (pub_match.group('vol1') or pub_match.group('vol2') or "").strip()
        issue      = (pub_match.group('iss1') or pub_match.group('iss2') or "").strip()
        fpage      = (pub_match.group('fpage1') or pub_match.group('fpage2') or "").strip()
        lpage      = (pub_match.group('lpage1') or pub_match.group('lpage2') or "").strip()

        # ── 3a. SPLIT main_text → authors / article / journal ─────────────────
        authors_str, article_str, journal_str = split_main_text(main_text)

        # ── 3b. EMIT AUTHORS ──────────────────────────────────────────────────
        if authors_str:
            parsed.append((None, " "))
            parsed.extend(parse_authors(authors_str))

        # ── 3c. EMIT ARTICLE ──────────────────────────────────────────────────
        if article_str:
            parsed.append((None, " "))
            parsed.append(("bib_article", article_str))

        # ── 3d. EMIT JOURNAL ──────────────────────────────────────────────────
        if journal_str:
            parsed.append((None, " "))
            parsed.append(("bib_journal", journal_str))

        # ── 3e. EMIT YEAR ─────────────────────────────────────────────────────
        if year:
            # Extract only the 4-digit year, dropping month/day
            year_match = re.search(r'\d{4}', year)
            if year_match:
                year = year_match.group(0)
            parsed.append((None, " "))
            parsed.append(("bib_year", year))

        # ── 3f. EMIT VOLUME / PAGES ───────────────────────────────────────────
        if volume:
            # Note: No space before or after the semicolon, per user request
            parsed.append((None, ";"))
            parsed.append(("bib_volume", volume))

        # Intentionally dropping the `issue` completely

        if fpage:
            parsed.append((None, ":"))
            parsed.append(("bib_fpage", fpage))
            if lpage:
                # Abbreviate lpage by stripping the common prefix it shares with fpage
                if len(fpage) == len(lpage) and fpage.isdigit() and lpage.isdigit() and int(fpage) < int(lpage):
                    i = 0
                    while i < len(fpage) and fpage[i] == lpage[i]:
                        i += 1
                    if i > 0:
                        lpage = lpage[i:]
                        
                parsed.append((None, "-"))
                parsed.append(("bib_lpage", lpage))

        parsed.append((None, "."))

    else:
        # ── FALLBACK: no pub data found — still split authors/article/journal ──
        authors_str, article_str, journal_str = split_main_text(rest.strip())

        if authors_str:
            parsed.append((None, " "))
            parsed.extend(parse_authors(authors_str))
        if article_str:
            parsed.append((None, " "))
            parsed.append(("bib_article", article_str))
        if journal_str:
            parsed.append((None, " "))
            parsed.append(("bib_journal", journal_str))

    if url_block:
        parsed.append((None, " " + url_block.strip()))

    return parsed


# ── HELPERS ───────────────────────────────────────────────────────────────────

def split_main_text(text):
    """
    Splits 'Authors. Article title. Journal name' into three parts.
    Returns (authors_str, article_str, journal_str) — any may be empty string.

    Heuristic:
      - Split on '. ' (period-space boundaries)
      - Last segment  → journal
      - Second-to-last → article
      - Everything before → authors
    Edge cases:
      - If only 1 segment, treat as authors only
      - If only 2 segments, treat as authors + article (no journal)
    """
    # Split carefully: only on '. ' not on abbreviations like 'Vol.' or initials 'R.'
    # We use a lookahead: split after '. ' only when followed by an uppercase word
    segments = re.split(r'\.\s+(?=[A-Z])', text)
    segments = [s.strip() for s in segments if s.strip()]

    if len(segments) >= 3:
        authors_str  = ". ".join(segments[:-2]) + "."
        article_str  = segments[-2] + "."
        journal_str  = segments[-1]
        # Strip trailing dots that got doubled
        journal_str  = journal_str.rstrip(".")
    elif len(segments) == 2:
        authors_str  = segments[0] + "."
        article_str  = segments[1] + "."
        journal_str  = ""
    elif len(segments) == 1:
        authors_str  = segments[0]
        article_str  = ""
        journal_str  = ""
    else:
        authors_str  = text
        article_str  = ""
        journal_str  = ""

    return authors_str, article_str, journal_str


def parse_authors(authors_str):
    """
    Parses the author string into (style, text) chunks.

    Handles three author name formats found in real references:
      1. 'Vaishya R'          → surname='Vaishya',  fname='R'
      2. 'Mudassar Rooh-ul-Muazzam' → surname='Mudassar', fname='Rooh-ul-Muazzam'
         (Full first-name style: first token is firstname, rest is surname — reversed)
      3. 'Lam FMH'            → surname='Lam',      fname='FMH'

    Detection rule:
      - If the last token (after last space) is ALL-CAPS initials (e.g. 'R', 'FMH', 'WWN'),
        treat it as fname and everything before as surname.
      - Otherwise treat first token as surname and the rest as fname.

    Also handles:
      - 'et al.' at end of author block
      - Trailing period on last author
    """
    chunks = []

    # First split off a trailing 'et al.' if present (may be preceded by comma)
    et_al_suffix = ""
    et_al_m = re.search(r',?\s*(et\s+al\.?)\s*$', authors_str, flags=re.IGNORECASE)
    if et_al_m:
        et_al_suffix = et_al_m.group(1)
        authors_str  = authors_str[:et_al_m.start()].strip()

    # Split author list on ', ' — but be careful: 'Lam FMH, Liao LR' splits cleanly
    # while 'Gonçalves de Oliveira R, Coutinho HMEL' also splits cleanly.
    author_tokens = re.split(r',\s*', authors_str.rstrip(". "))
    
    if len(author_tokens) > 6:
        author_tokens = author_tokens[:6]
        if not et_al_suffix:
            et_al_suffix = "et al."

    for i, raw in enumerate(author_tokens):
        raw = raw.strip()
        if not raw:
            continue

        if i > 0:
            chunks.append((None, ", "))

        # Detect format: initials-last  vs  firstname-first
        # Initials pattern: 1–4 uppercase letters at end, e.g. 'R', 'FMH', 'WWN', 'TCY'
        initials_last = re.match(r'^(.+?)\s+([A-Z]{1,4})$', raw)

        if initials_last:
            # Format: "Lam FMH"  or  "Vaishya R"
            surname = initials_last.group(1).strip()
            fname   = initials_last.group(2).strip()
        else:
            # Format: "Mudassar Rooh-ul-Muazzam"  — first word = firstname, rest = surname
            # OR single word surname
            parts   = raw.split(" ", 1)
            surname = parts[0]
            fname   = parts[1] if len(parts) > 1 else ""

        chunks.append(("bib_surname", surname))
        if fname:
            chunks.append((None, " "))
            chunks.append(("bib_fname", fname))

    # Trailing period after last author (before et al.)
    if not et_al_suffix:
        chunks.append((None, "."))

    # et al.
    if et_al_suffix:
        chunks.append((None, ", "))
        chunks.append(("bib_etal", et_al_suffix))
        if not et_al_suffix.endswith('.'):
            chunks.append((None, "."))

    return chunks
