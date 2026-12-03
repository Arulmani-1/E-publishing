import re
import os
import sys
from pathlib import Path
from zipfile import BadZipFile

# Fix Windows terminal to show special characters properly
if sys.platform.startswith("win"):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except AttributeError:
        pass

from docx import Document
from docx.shared import Pt
from modules.utils import clean_text, cleanup_document_text
from modules.styles import (
    create_document_styles, apply_abstract_title_style, apply_abstract_text_style,
    apply_keywords_text_style, apply_ack_title_style, apply_ack_text_style,
    apply_author_contrib_head_style, apply_author_contrib_style,
    apply_competing_interests_head_style, apply_competing_interests_style,
    apply_reference_head_style, apply_reference_style
)
from modules.title      import is_probable_title, style_title, insert_front_matter
from modules.author     import is_probable_author_line, style_authors, get_citation_author_list
from modules.affiliation import is_probable_affiliation, style_affiliation
from modules.corresponding import is_corresponding_author, merge_corresponding_block
from modules.keywords   import process_keywords
from modules.abstract   import is_structured_abstract, process_structured_abstract
from modules.body       import style_body, is_paragraph_heading
from modules.rules      import format_keyword_content, apply_global_text_replacements
from modules.table_styling import apply_table_and_figure_styles

# ── Folder paths ──────────────────────────────────────────────────────────────
import tempfile
if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys._MEIPASS)
    DATA_DIR = Path(tempfile.gettempdir()) / "WordStylingAutomation"
else:
    BASE_DIR = Path(__file__).resolve().parent
    DATA_DIR = BASE_DIR

INPUT_FOLDER  = DATA_DIR / "input"
OUTPUT_FOLDER = DATA_DIR / "output"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# ── Helper: words to stop collecting the corresponding-author block ───────────
CORRESPONDING_STOP = ["keywords", "introduction", "background", "acknowledgments", "acknowledgements", "research ethics", "informed consent", "author contributions", "references"]


# =============================================================================
# insert_citation_block
# Adds a "(Cite this article as: ...)" paragraph just before `para`.
# =============================================================================
def insert_citation_block(doc, para, title_text, authors_line, filename=""):
    cit = para.insert_paragraph_before()

    # Pick the best available style
    for style in ("CITAZIONE", "Body Text", "Normal"):
        if style in doc.styles:
            cit.style = doc.styles[style]
            break

    cit.add_run("(")
    cit.add_run("Cite this article as: ").italic = True

    authors = get_citation_author_list(authors_line)
    if len(authors) > 6:
        cit.add_run(", ".join(authors[:6]) + ", ")
        cit.add_run("et al. ").italic = True
    else:
        cit.add_run(", ".join(authors) + ". ")

    title = re.sub(r"'([A-Z])\b", lambda m: "'" + m.group(1).lower(),
                   title_text.strip().title())
    if not title.endswith("."):
        title += "."

    from modules.title import get_journal_info
    _, cite_block = get_journal_info(filename)

    cit.add_run(f"{title} {cite_block}. DOI: XXXXX)")

    for run in cit.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(11)


# =============================================================================
# clear_content_controls
# Removes Word "content control" wrappers while keeping the text inside them.
# =============================================================================
def clear_content_controls(doc):
    from docx.oxml.ns import qn
    for sdt in list(doc.element.iter(qn("w:sdt"))):
        parent  = sdt.getparent()
        content = sdt.find(qn("w:sdtContent"))
        if content is not None:
            pos = parent.index(sdt)
            for child in reversed(content):
                parent.insert(pos, child)
        parent.remove(sdt)


# =============================================================================
# _handle_section_with_optional_inline_content
# Many sections (Acknowledgments, References, …) share the same pattern:
#   - If the heading line also contains content → split into two paragraphs
#   - If it's a heading-only line            → style the heading in place
# This helper does that split so we don't repeat the logic six times.
# =============================================================================
def _split_heading_and_body(para, text, heading_label, heading_fn, body_fn):
    """
    para        – the paragraph being processed
    text        – cleaned text of that paragraph
    heading_label – e.g. "Acknowledgments:"
    heading_fn  – function to style the heading paragraph
    body_fn     – function to style the body paragraph
    Returns the body text (empty string if heading-only).
    """
    match = re.match(
        rf"(?i)^{re.escape(heading_label.rstrip(':'))}\s*:?\s*(.*)", text
    )
    body = match.group(1).strip() if match else ""
    if body:
        title_para = para.insert_paragraph_before(heading_label)
        heading_fn(title_para)
        body_fn(para, text=body)
    else:
        heading_fn(para, text=heading_label)
    return body


# =============================================================================
# process_document
# Reads a .docx, walks every paragraph top-to-bottom, applies the right style,
# then saves.  Sections are processed in document order:
#   Title → Authors → Affiliations → Corresponding → Abstract → Keywords
#   → Acknowledgments → Author Contributions → Conflict of Interest
#   → References → Body
# =============================================================================
def process_document(input_file, output_file, use_pubmed_api=True):
    # In reference styling find the article and copy then that will be paste in the broswe r "bib_article" + "pubmed" and find the cite then click the cite then copy the content from the cite then replace in the "bib_article" refernce. use playright

    # ── Setup ─────────────────────────────────────────────────────────────────
    doc = Document(input_file)
    clear_content_controls(doc)
    cleanup_document_text(doc)
    create_document_styles(doc)

    # ── State flags (track which section we are currently inside) ─────────────
    title_done              = False
    authors_done            = False
    abstract_started        = False
    inside_abstract         = False
    abstract_done           = False
    in_corresponding_block  = False
    corresponding_done      = False
    expect_keywords_content = False   # True when keyword content is on the next line
    keywords_done           = False
    in_acknowledgments      = False
    in_author_contrib       = False
    in_competing_interests  = False
    in_references           = False
    in_box_section          = False
    dropcap_applied         = False
    is_first_para           = True
    last_was_structured     = False   # Flips True for ONE loop after a structured-abstract para
    last_was_corresponding  = False   # Flips True for ONE loop after the corresponding block ends
    last_was_heading_global = False   # Tracks if the previous paragraph was a heading

    # ── Collected data ────────────────────────────────────────────────────────
    article_title_text    = ""
    authors_line_text     = ""
    corresponding_paras   = []         # Lines gathered to merge into one block
    corresponding_lines_count = 0

    # Anchor paragraphs — tell us where to insert the citation block later
    keywords_para          = None
    abstract_end_para      = None
    corresponding_end_para = None

    # Does the document already have an explicit "ABSTRACT" heading?
    has_explicit_abstract = any(
        clean_text(p.text).upper() == "ABSTRACT" or is_structured_abstract(clean_text(p.text))
        for p in doc.paragraphs
    )

    # =========================================================================
    # MAIN LOOP — one iteration per paragraph
    # =========================================================================
    for para in doc.paragraphs:
        text       = clean_text(para.text)
        lower_text = text.lower().strip()
        
        current_para_follows_heading = last_was_heading_global
        last_was_heading_global = False

        # ── One-shot bookkeeping after corresponding block ends ───────────────
        if last_was_corresponding:
            corresponding_end_para = corresponding_end_para or para
            last_was_corresponding = False

        # ── One-shot bookkeeping after a structured-abstract paragraph ────────
        if last_was_structured:
            abstract_end_para  = abstract_end_para or para
            last_was_structured = False
            abstract_done      = True

        # ── Skip/delete empty paragraphs ─────────────────────────────────────
        if not text:
            try:   para._element.getparent().remove(para._element)
            except: para.clear()
            continue

        # ── 1. TITLE ──────────────────────────────────────────────────────────
        if not title_done and is_probable_title(para, is_first_para):
            article_title_text = text
            filename = getattr(input_file, "name", str(input_file))
            insert_front_matter(doc, para, text, filename)
            style_title(para)
            title_done = True
            is_first_para = False
            continue

        is_first_para = False

        # ── 2. AUTHORS ────────────────────────────────────────────────────────
        if title_done and not authors_done:
            if is_probable_author_line(text):
                authors_line_text = text
                style_authors(para)
                continue
            elif is_probable_affiliation(text):
                authors_done = True          # First affiliation line = authors are done

        # ── 3. CORRESPONDING AUTHOR BLOCK ─────────────────────────────────────
        # Collect lines until we find an "@" (email) or a known section heading,
        # then merge everything into one styled paragraph.
        if not corresponding_done and is_corresponding_author(text) and not in_corresponding_block:
            in_corresponding_block    = True
            corresponding_lines_count = 0
            corresponding_paras       = [para]
            if "@" in text:                  # Email already on this line → done immediately
                in_corresponding_block = False
                corresponding_done     = True
                merge_corresponding_block(corresponding_paras)
                corresponding_paras    = []
                last_was_corresponding = True
            continue

        if in_corresponding_block:
            hit_stop = (
                text.upper() == "ABSTRACT"
                or is_structured_abstract(text)
                or any(lower_text.startswith(h) for h in CORRESPONDING_STOP)
            )
            if hit_stop:
                in_corresponding_block = False
                corresponding_done     = True
                corresponding_end_para = corresponding_end_para or para
                merge_corresponding_block(corresponding_paras)
                corresponding_paras    = []
                # Don't 'continue' — this line still needs to be processed below
            else:
                corresponding_paras.append(para)
                corresponding_lines_count += 1
                if "@" in text or corresponding_lines_count > 10:
                    in_corresponding_block = False
                    corresponding_done     = True
                    merge_corresponding_block(corresponding_paras)
                    corresponding_paras    = []
                    last_was_corresponding = True
                continue

        # ── 3b. CORRESPONDENCE CONTINUATION (phone / fax lines) ───────────────
        if corresponding_done and not abstract_started:
            if lower_text.startswith(("telephone", "tel:", "fax", "mobile")):
                from modules.styles import apply_corresponding_style
                apply_corresponding_style(para, symbol="", text=text)
                corresponding_end_para = para
                continue

        # ── 4. AFFILIATIONS ───────────────────────────────────────────────────
        if not abstract_started and not corresponding_done and not in_corresponding_block:
            if is_probable_affiliation(text):
                style_affiliation(para)
                continue

        # ── 5. STRUCTURED ABSTRACT ────────────────────────────────────────────
        # e.g. "Background: … Methods: …" all on one paragraph
        if not inside_abstract and not abstract_done and is_structured_abstract(text):
            abstract_started    = True
            process_structured_abstract(doc, para, add_title=True)
            last_was_structured = True
            continue

        # ── 6. UNSTRUCTURED ABSTRACT (no explicit "ABSTRACT" heading found) ───
        if not abstract_started and not abstract_done and not has_explicit_abstract and not in_corresponding_block:
            abstract_started = True
            stop_heads_check = [
                "keywords", "key words", "key-words",
                "introduction", "references", "discussion", "conclusion", "conclusions"
            ]
            if any(lower_text.startswith(h) for h in stop_heads_check):
                abstract_done = True          # Already past where the abstract would be
            else:
                title_para = para.insert_paragraph_before("")
                apply_abstract_title_style(title_para, text="ABSTRACT")
                inside_abstract = True
                apply_abstract_text_style(para)
                continue

        # ── 7. EXPLICIT "ABSTRACT" HEADING ────────────────────────────────────
        if not abstract_done and text.upper() == "ABSTRACT":
            inside_abstract  = True
            abstract_started = True
            apply_abstract_title_style(para, text="ABSTRACT")
            continue

        # ── 8. ABSTRACT BODY ──────────────────────────────────────────────────
        if inside_abstract:
            is_section_start = any(lower_text.startswith(h) for h in [
                "keywords", "key words", "key-words", "references"
            ]) or bool(re.match(
                r"^(\d+\.?\s*)?(introduction|background|methods|materials and methods"
                r"|results|discussion|conclusion|conclusions)$", lower_text
            ))
            if is_section_start:
                inside_abstract   = False
                abstract_done     = True
                abstract_end_para = abstract_end_para or para
                # Fall through — process this line as whatever it actually is
            elif is_structured_abstract(text):
                process_structured_abstract(doc, para)
                continue
            else:
                apply_abstract_text_style(para)
                continue

        # ── 9. KEYWORDS ───────────────────────────────────────────────────────
        # Case a) "Keywords: word1, word2"  — label + content on ONE line
        # Case b) "Keywords:"               — content on the NEXT line
        if expect_keywords_content:          # We're on the "next line" (case b)
            para.clear()
            para.add_run(format_keyword_content(text))
            apply_keywords_text_style(para)
            expect_keywords_content = False
            keywords_done           = True
            abstract_done           = True
            continue

        if not keywords_done and any(lower_text.startswith(k) for k in ["keywords", "key words", "key-words"]):
            keywords_para = keywords_para or para
            is_kw, has_content = process_keywords(para)
            if is_kw:
                expect_keywords_content = not has_content   # True → read content next iteration
                if has_content:
                    keywords_done = True
                abstract_done = True
                continue

        # ── 10. ACKNOWLEDGMENTS ───────────────────────────────────────────────
        if lower_text.startswith(("acknowledgments", "acknowledgements")):
            in_acknowledgments = True
            _split_heading_and_body(para, text, "Acknowledgments:",
                                    apply_ack_title_style, apply_ack_text_style)
            continue

        if in_acknowledgments:
            stop_ack = [
                "references", "funding", "conflict of interest", "research ethics",
                "informed consent", "author contributions", "what is known",
                "what is new", "introduction"
            ]
            is_heading, _ = is_paragraph_heading(para, text)
            if any(lower_text.startswith(x) for x in stop_ack) or is_heading:
                in_acknowledgments = False   # Fall through
            else:
                apply_ack_text_style(para)
                continue

        # ── 11. AUTHOR CONTRIBUTIONS ──────────────────────────────────────────
        auth_match = re.match(
            r"(?i)^(author['’`´]?s?['’`´]?\s*contributions?|contributions?(?:\s*of\s*authors?)?|authors?|contributors?)\s*(:?)\s*(.*)",
            text
        )
        is_auth_contrib_heading = False
        body_text = ""
        if auth_match:
            kw        = auth_match.group(1).lower()
            has_colon = bool(auth_match.group(2))
            body_text = auth_match.group(3).strip()
            is_auth_contrib_heading = kw not in ["author", "authors", "contributor", "contributors"] or has_colon or not body_text

        if is_auth_contrib_heading:
            in_author_contrib  = True
            in_acknowledgments = False
            if body_text:
                title_para = para.insert_paragraph_before("Author contributions:")
                apply_author_contrib_head_style(title_para)
                apply_author_contrib_style(para, text=body_text)
                in_author_contrib = False
            else:
                apply_author_contrib_head_style(para, text="Author contributions:")
            continue

        if in_author_contrib:
            stop_contrib = [
                "references", "funding", "conflict of interest", "research ethics",
                "informed consent", "acknowledgments", "acknowledgements"
            ]
            is_heading, _ = is_paragraph_heading(para, text)
            if any(lower_text.startswith(x) for x in stop_contrib) or is_heading:
                in_author_contrib = False
            else:
                apply_author_contrib_style(para)
                continue

        # ── 12. CONFLICT OF INTEREST ──────────────────────────────────────────
        if lower_text.startswith(("conflict of interest", "conflicts of interest", "competing interests")):
            in_competing_interests = True
            in_acknowledgments     = False
            in_author_contrib      = False
            _split_heading_and_body(para, text, "Conflict of interest:",
                                    apply_competing_interests_head_style,
                                    apply_competing_interests_style)
            continue

        if in_competing_interests:
            stop_competing = [
                "references", "funding", "research ethics", "informed consent",
                "acknowledgments", "acknowledgements", "author contributions", "contributions"
            ]
            is_heading, _ = is_paragraph_heading(para, text)
            if any(lower_text.startswith(x) for x in stop_competing) or is_heading:
                in_competing_interests = False
            else:
                apply_competing_interests_style(para)
                continue

        # ── 13. REFERENCES ────────────────────────────────────────────────────
        if lower_text.startswith("references"):
            in_references = True
            in_acknowledgments = in_author_contrib = in_competing_interests = False
            _split_heading_and_body(para, text, "References:",
                                    apply_reference_head_style, lambda p, text=None: apply_reference_style(p, text=text, use_pubmed_api=use_pubmed_api))
            continue

        if in_references:
            stop_ref = ["appendix", "appendices", "supplementary material"]
            is_heading, _ = is_paragraph_heading(para, text)
            if any(lower_text.startswith(x) for x in stop_ref) or is_heading:
                in_references = False
            else:
                for run in para.runs:
                    run.text = re.sub(r"(?i)BIBLIOGRAPHY", "", run.text)
                
                # Replace tabs with spaces
                ref_text = para.text.replace('\t', ' ')
                # Replace multiple spaces with a single space
                ref_text = re.sub(r'\s+', ' ', ref_text)
                # Remove leading/trailing spaces
                ref_text = ref_text.strip()
                
                # Update the paragraph text before applying reference style
                para.text = ref_text
                
                apply_reference_style(para, use_pubmed_api=use_pubmed_api)
                continue

        # ── 13.5 BOX SECTIONS (What is Known / What is New) ──────────────────
        box_match = re.match(r"(?i)^(what is known|what is new)\s*:?\s*(.*)", text)
        if box_match:
            in_box_section = True
            in_acknowledgments = in_author_contrib = in_competing_interests = in_references = False
            
            # Format title (e.g. "What is known")
            box_title_words = box_match.group(1).split()
            box_title = box_title_words[0].capitalize() + " " + " ".join(w.lower() for w in box_title_words[1:])
            body_text = box_match.group(2).strip()
            
            if body_text:
                title_para = para.insert_paragraph_before(box_title)
                try: title_para.style = doc.styles["Box_Title"]
                except: pass
                
                para.text = apply_global_text_replacements(body_text)
                try: para.style = doc.styles["Box_List1"]
                except: pass
            else:
                para.text = box_title
                try: para.style = doc.styles["Box_Title"]
                except: pass
            continue

        if in_box_section:
            is_heading, _ = is_paragraph_heading(para, text)
            stop_box = ["acknowledgments", "acknowledgements", "references", "author contributions", "conflict of interest", "funding"]
            if is_heading or any(lower_text.startswith(x) for x in stop_box):
                in_box_section = False
            else:
                para.text = apply_global_text_replacements(text)
                try: para.style = doc.styles["Box_List1"]
                except: pass
                continue

        # ── 14. BODY (everything else) ────────────────────────────────────────
        # style_body() will apply the dropcap to the first regular body paragraph it sees
        allow_dropcap = (abstract_done or keywords_done) and not dropcap_applied
        is_heading, applied_dropcap, is_heading_out = style_body(para, should_apply_dropcap=allow_dropcap, last_was_heading=current_para_follows_heading)
        if applied_dropcap:
            dropcap_applied = True
            
        last_was_heading_global = is_heading_out

    # =========================================================================
    # POST-LOOP
    # =========================================================================

    # Merge any remaining corresponding block that never got a closing signal
    if in_corresponding_block and corresponding_paras:
        merge_corresponding_block(corresponding_paras)

    # Insert citation block (priority: after keywords → after abstract → after corresponding)
    if article_title_text and authors_line_text:
        target = keywords_para or abstract_end_para or corresponding_end_para
        filename = getattr(input_file, "name", str(input_file))
        if target:
            insert_citation_block(doc, target, article_title_text, authors_line_text, filename)
        else:
            insert_citation_block(doc, doc.add_paragraph(), article_title_text, authors_line_text, filename)

    # Style all tables
    for table in doc.tables:
        try:   table.style = "Table Grid"
        except: pass
    apply_table_and_figure_styles(doc)

    doc.save(output_file)
    print(f"[SAVED] {output_file}")


# =============================================================================
# prepare_document_via_com  (Windows only — uses Word COM automation)
# Accepts all tracked changes, turns off tracking, and saves as .docx
# =============================================================================
def prepare_document_via_com(input_path, output_path, word_app):
    try:
        d = word_app.Documents.Open(str(input_path))
        if getattr(d.Revisions, "Count", 0) > 0:
            d.Revisions.AcceptAll()
        d.TrackRevisions = False
        d.SaveAs(str(output_path), FileFormat=16)   # 16 = wdFormatXMLDocument
        d.Close()
    except Exception as e:
        print(f"[COM ERROR] {e}")


# =============================================================================
# process_batch  — processes every .doc / .docx in the input folder
# =============================================================================
def process_batch(input_folder=INPUT_FOLDER, output_folder=OUTPUT_FOLDER, status_callback=None):
    files = [
        f for f in Path(input_folder).iterdir()
        if f.is_file()
        and not f.name.startswith("~$")          # skip Word lock files
        and not f.name.endswith("_temp.docx")    # skip temp files
        and f.suffix.lower() in (".docx", ".doc")
    ]

    if not files:
        print("No DOC or DOCX files found.")
        return []

    processed = []
    
    # Initialize COM Application once per batch
    import pythoncom, win32com.client as win32
    pythoncom.CoInitialize()
    word_app = None
    try:
        word_app = win32.Dispatch("Word.Application")
        word_app.Visible = False
    except Exception as e:
        print(f"[COM INIT ERROR] {e}")

    try:
        for file in files:
            output_file = Path(output_folder) / f"Styled_{file.stem}.docx"
            try:
                if status_callback: status_callback(file.name, "PROCESSING")
                temp = Path(input_folder) / f"{file.stem}_temp.docx"
                print(f"[PREPARING & CONVERTING] {file.name}")
                if word_app:
                    prepare_document_via_com(file.resolve(), temp.resolve(), word_app)
                else:
                    import shutil
                    shutil.copy2(file.resolve(), temp.resolve())
                    
                process_document(temp, output_file, use_pubmed_api=True)
                temp.unlink(missing_ok=True)
                if status_callback: status_callback(file.name, "SUCCESS")
                processed.append(output_file.name)
            except Exception as e:
                if status_callback: status_callback(file.name, "FAILED")
                print(f"[ERROR] {file.name}: {e}")
    finally:
        if word_app:
            try:
                word_app.Quit()
            except:
                pass

    return processed


# =============================================================================
# ENTRY POINT
# =============================================================================
if __name__ == "__main__":
    process_batch()
    print("\nAll files processed.")




# import re
# import os
# import sys
# from pathlib import Path
# from zipfile import BadZipFile

# # Ensure UTF-8 output on Windows to prevent UnicodeEncodeError in print
# if sys.platform.startswith("win"):
#     try:
#         sys.stdout.reconfigure(encoding='utf-8')
#         sys.stderr.reconfigure(encoding='utf-8')
#     except AttributeError:
#         pass

# from docx import Document
# from docx.shared import Pt

# # Import extracted modules
# from modules.utils import clean_text, cleanup_document_text
# from modules.styles import (
#     create_document_styles,
#     apply_abstract_title_style,
#     apply_abstract_text_style,
#     apply_keywords_text_style,
#     apply_ack_title_style,
#     apply_ack_text_style,
#     apply_author_contrib_head_style,
#     apply_author_contrib_style,
#     apply_competing_interests_head_style,
#     apply_competing_interests_style,
#     apply_reference_head_style,
#     apply_reference_style
# )
# from modules.title import is_probable_title, style_title, insert_front_matter
# from modules.author import is_probable_author_line, style_authors, get_citation_author_list
# from modules.affiliation import is_probable_affiliation, style_affiliation
# from modules.corresponding import is_corresponding_author, merge_corresponding_block
# from modules.keywords import process_keywords
# from modules.abstract import is_structured_abstract, process_structured_abstract
# from modules.body import style_body, is_paragraph_heading
# from modules.rules import format_keyword_content, apply_global_text_replacements
# from modules.table_styling import apply_table_and_figure_styles

# # =========================================================
# # BASE PATH
# # =========================================================

# BASE_DIR = Path(__file__).resolve().parent
# INPUT_FOLDER = BASE_DIR / "input"
# OUTPUT_FOLDER = BASE_DIR / "output"

# os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# # =========================================================
# # CITATION BLOCK
# # =========================================================

# # def insert_citation_block(doc, para, title_text, authors_line):
# #     cit_para = para.insert_paragraph_before("")
    
# #     try:
# #         cit_para.style = doc.styles["CITAZIONE"]
# #     except KeyError:
# #         try:
# #             cit_para.style = doc.styles["Body Text"]
# #         except KeyError:
# #             try:
# #                 cit_para.style = doc.styles["Normal"]
# #             except KeyError:
# #                 pass
            
# #     run_prefix = cit_para.add_run("(Cite this article as: ")
# #     run_prefix.italic = True
    
# #     authors_list = get_citation_author_list(authors_line)
# #     if len(authors_list) > 6:
# #         authors_text = ", ".join(authors_list[:6]) + ", "
# #         cit_para.add_run(authors_text)
# #         run_etal = cit_para.add_run("et al. ")
# #         run_etal.italic = True
# #     else:
# #         authors_text = ", ".join(authors_list) + ". "
# #         cit_para.add_run(authors_text)
        
# #     t = title_text.strip().title()
# #     t = re.sub(r"'([A-Z])\b", lambda m: "'" + m.group(1).lower(), t)
# #     if not t.endswith("."):
# #         t += "."
        
# #     cit_para.add_run(f"{t} Gazz Med Ital - Arch Sci Med 2026;185:000-000. DOI: 10.23736/S0393-3660.25.06336-3)")

# #     for run in cit_para.runs:
# #         run.font.name = 'Times New Roman'
# #         run.font.size = Pt(11)

# def insert_citation_block(doc, para, title_text, authors_line):
#     cit_para = para.insert_paragraph_before()

#     for style in ("CITAZIONE", "Body Text", "Normal"):
#         if style in doc.styles:
#             cit_para.style = doc.styles[style]
#             break

#     cit_para.add_run("(")
#     cit_para.add_run("Cite this article as: ").italic = True

#     authors = get_citation_author_list(authors_line)

#     if len(authors) > 6:
#         cit_para.add_run(", ".join(authors[:6]) + ", ")
#         cit_para.add_run("et al. ").italic = True
#     else:
#         cit_para.add_run(", ".join(authors) + ". ")

#     title = re.sub(r"'([A-Z])\b",lambda m: "'" + m.group(1).lower(),title_text.strip().title())

#     if not title.endswith("."):
#         title += "."

#     cit_para.add_run(f"{title} Gazz Med Ital - Arch Sci Med 2026;185:000-000. ""DOI: 10.23736/S0393-3660.25.06336-3)")

#     for run in cit_para.runs:
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)

# # def clear_content_controls(doc):
# #     """
# #     Remove <w:sdt> (content control) tags from the document 
# #     while preserving their content (<w:sdtContent>).
# #     """
# #     from docx.oxml.ns import qn
# #     while True:
# #         sdts = list(doc.element.iter(qn('w:sdt')))
# #         if not sdts:
# #             break
# #         sdt = sdts[0]
# #         sdtContent_list = list(sdt.iter(qn('w:sdtContent')))
# #         parent = sdt.getparent()
# #         if sdtContent_list:
# #             content = sdtContent_list[0]
# #             index = parent.index(sdt)
# #             for child in reversed(list(content)):
# #                 parent.insert(index, child)
# #         parent.remove(sdt)

# def clear_content_controls(doc):
#     from docx.oxml.ns import qn

#     for sdt in list(doc.element.iter(qn("w:sdt"))):
#         parent = sdt.getparent()
#         content = sdt.find(qn("w:sdtContent"))

#         if content is not None:
#             pos = parent.index(sdt)
#             for child in reversed(content):
#                 parent.insert(pos, child)

#         parent.remove(sdt)

# # =========================================================
# # PROCESS DOCUMENT
# # =========================================================

# # def process_document(input_file, output_file):

# #     try:

# #         doc = Document(input_file)
        
# #         clear_content_controls(doc)

# #         # ---------------------------------
# #         # PRE-PROCESS: CLEAN UP ALL UNWANTED JUNK
# #         # ---------------------------------
# #         cleanup_document_text(doc)

# #         create_document_styles(doc)

# #         title_done = False
# #         authors_done = False
# #         inside_abstract = False
# #         abstract_started = False
# #         abstract_done = False
# #         in_corresponding_block = False
# #         corresponding_paras = []
# #         corresponding_lines_count = 0
# #         expect_keywords_content = False
# #         in_acknowledgments = False
# #         in_author_contrib = False
# #         in_competing_interests = False
# #         in_references = False
# #         corresponding_done = False
# #         keywords_done = False
        
# #         article_title_text = ""
# #         authors_line_text = ""

# #         keywords_para = None
# #         abstract_end_para = None
# #         corresponding_end_para = None
# #         last_was_structured = False
# #         last_was_corresponding = False
# #         is_after_introduction = False

# #         has_explicit_abstract = False
# #         for p in doc.paragraphs:
# #             t = clean_text(p.text)
# #             if t.upper() == "ABSTRACT" or is_structured_abstract(t):
# #                 has_explicit_abstract = True
# #                 break

# #         is_first_para = True

# #         for para in doc.paragraphs:

# #             text = clean_text(para.text)
            
# #             if last_was_corresponding:
# #                 if not corresponding_end_para:
# #                     corresponding_end_para = para
# #                 last_was_corresponding = False

# #             if not text:
# #                 try:
# #                     para._element.getparent().remove(para._element)
# #                 except Exception:
# #                     para.clear()
# #                 continue

# #             # ---------------------------------
# #             # TITLE
# #             # ---------------------------------

# #             if not title_done and is_probable_title(para, is_first_para):

# #                 article_title_text = text

# #                 # INSERT FRONT MATTER
# #                 insert_front_matter(doc, para, text)

# #                 # STYLE ARTICLE TITLE
# #                 style_title(para)

# #                 title_done = True
# #                 is_first_para = False

# #                 print(f"[TITLE] {text}")

# #                 continue
            
# #             is_first_para = False

# #             # ---------------------------------
# #             # AUTHORS
# #             # ---------------------------------

# #             if title_done and not authors_done:

# #                 if is_probable_author_line(text):

# #                     authors_line_text = text

# #                     style_authors(para)

# #                     print(f"[AUTHORS] {text}")

# #                     continue

# #                 # affiliation starts only AFTER authors processed
# #                 elif is_probable_affiliation(text):

# #                     authors_done = True

# #             # ---------------------------------
# #             # CORRESPONDING AUTHOR BLOCK
# #             # ---------------------------------

# #             if not corresponding_done and is_corresponding_author(text) and not in_corresponding_block:

# #                 in_corresponding_block = True
# #                 corresponding_lines_count = 0
# #                 corresponding_paras = [para]

# #                 print(f"[CORRESPONDING START] {text}")

# #                 if "@" in text:
# #                     in_corresponding_block = False
# #                     corresponding_done = True
# #                     merge_corresponding_block(corresponding_paras)
# #                     corresponding_paras = []
# #                     last_was_corresponding = True

# #                 continue

# #             if in_corresponding_block:
# #                 stop_heads = ["keywords", "introduction", "background", "acknowledgments", "acknowledgements", "research ethics", "informed consent", "author contributions", "references"]
# #                 if text.upper() == "ABSTRACT" or is_structured_abstract(text) or any(text.lower().startswith(h) for h in stop_heads):
# #                     in_corresponding_block = False
# #                     corresponding_done = True
# #                     if not corresponding_end_para:
# #                         corresponding_end_para = para
# #                     merge_corresponding_block(corresponding_paras)
# #                     corresponding_paras = []
# #                 else:
# #                     corresponding_paras.append(para)
# #                     print(f"[CORRESPONDING BLOCK] {text}")
# #                     corresponding_lines_count += 1
                    
# #                     if "@" in text or corresponding_lines_count > 10:
# #                         in_corresponding_block = False
# #                         corresponding_done = True
# #                         merge_corresponding_block(corresponding_paras)
# #                         corresponding_paras = []
# #                         last_was_corresponding = True
                        
# #                     continue

# #             # ---------------------------------
# #             # CORRESPONDENCE CONTINUATION
# #             # ---------------------------------
# #             if corresponding_done and not abstract_started:
# #                 lower_t = text.lower()
# #                 if lower_t.startswith("telephone") or lower_t.startswith("tel:") or lower_t.startswith("fax") or lower_t.startswith("mobile"):
# #                     from modules.styles import apply_corresponding_style
# #                     apply_corresponding_style(para, symbol="", text=text)
# #                     print(f"[CORRESPONDING CONT] {text}")
# #                     # Update end para to this one
# #                     corresponding_end_para = para
# #                     continue

# #             # ---------------------------------
# #             # AFFILIATION
# #             # ---------------------------------

# #             if not abstract_started and not corresponding_done and not in_corresponding_block and is_probable_affiliation(text):

# #                 style_affiliation(para)

# #                 print(f"[AFFILIATION] {text}")

# #                 continue

# #             # ---------------------------------
# #             # STRUCTURED ABSTRACT SPLIT (Global check)
# #             # ---------------------------------

# #             if not inside_abstract and not abstract_done and is_structured_abstract(text):
                
# #                 abstract_started = True
# #                 process_structured_abstract(doc, para, add_title=True)
# #                 last_was_structured = True

# #                 print(f"[STRUCTURED ABSTRACT] {text[:50]}...")

# #                 continue
                
# #             if last_was_structured:
# #                 if not abstract_end_para:
# #                     abstract_end_para = para
# #                 last_was_structured = False
# #                 abstract_done = True

# #             # ---------------------------------
# #             # DETECT UNSTRUCTURED ABSTRACT START
# #             # ---------------------------------

# #             if not abstract_started and not abstract_done and not has_explicit_abstract and not in_corresponding_block:
# #                 abstract_started = True
                
# #                 if text.upper() != "ABSTRACT":
# #                     stop_heads_check = ["keywords", "key words", "key-words", "introduction", "references", "discussion", "conclusion", "conclusions"]
# #                     is_stop = any(text.lower().strip().startswith(h) for h in stop_heads_check)
                    
# #                     if is_stop:
# #                         abstract_done = True
# #                     else:
# #                         title_para = para.insert_paragraph_before("")
# #                         apply_abstract_title_style(title_para, text="ABSTRACT")
# #                         print("[ABSTRACT TITLE ADDED]")

# #                         inside_abstract = True
                        
# #                         apply_abstract_text_style(para)
# #                         continue

# #             # ---------------------------------
# #             # ABSTRACT TITLE
# #             # ---------------------------------

# #             if not abstract_done and text.upper() == "ABSTRACT":

# #                 inside_abstract = True
# #                 abstract_started = True

# #                 apply_abstract_title_style(para, text="ABSTRACT")

# #                 print("[ABSTRACT TITLE]")

# #                 continue

# #             # ---------------------------------
# #             # ABSTRACT CONTENT
# #             # ---------------------------------

# #             if inside_abstract:

# #                 # stop abstract block
# #                 lower = text.lower().strip()

# #                 stop_found = False

# #                 for h in ["keywords", "key words", "key-words", "references"]:
# #                     if lower.startswith(h):
# #                         stop_found = True
# #                         break
                
# #                 if not stop_found:
# #                     if re.match(r"^(\d+\.?\s*)?(introduction|background|methods|materials and methods|results|discussion|conclusion|conclusions)$", lower):
# #                         stop_found = True

# #                 if stop_found:

# #                     inside_abstract = False
# #                     abstract_done = True
# #                     if not abstract_end_para:
# #                         abstract_end_para = para

# #                 else:

# #                     # ---------------------------------
# #                     # STRUCTURED ABSTRACT SPLIT
# #                     # ---------------------------------

# #                     if is_structured_abstract(text):

# #                         process_structured_abstract(doc, para)

# #                         print("[STRUCTURED ABSTRACT]")

# #                     else:
# #                         apply_abstract_text_style(para)

# #                     continue
            
            
# #             # ---------------------------------
# #             # KEYWORDS
# #             # ---------------------------------

# #             if expect_keywords_content:
# #                 # Format keyword content
# #                 text = clean_text(para.text)
# #                 formatted_text = format_keyword_content(text)
# #                 para.clear()
# #                 para.add_run(formatted_text)
                
# #                 apply_keywords_text_style(para)
# #                 expect_keywords_content = False
# #                 keywords_done = True
# #                 abstract_done = True
# #                 print("[KEYWORDS CONTENT]")
# #                 continue

# #             lower_text = text.lower().strip()
# #             if not keywords_done and any(lower_text.startswith(k) for k in ["keywords", "key words", "key-words"]):
# #                 if not keywords_para:
# #                     keywords_para = para
                
# #                 is_kw, has_content = process_keywords(para)
# #                 if is_kw:
# #                     expect_keywords_content = not has_content
# #                     if has_content:
# #                         keywords_done = True
# #                     abstract_done = True
# #                     print(f"[KEYWORDS] {text[:30]}...")
# #                     continue
            
# #             # ---------------------------------
# #             # ACKNOWLEDGMENTS
# #             # ---------------------------------

# #             if lower_text.startswith("acknowledgments") or lower_text.startswith("acknowledgements"):
# #                 in_acknowledgments = True
                
# #                 # Check if it has content on the same line
# #                 content = lower_text.replace("acknowledgments", "").replace("acknowledgements", "").replace(":", "").strip()
# #                 if content:
# #                     title_para = para.insert_paragraph_before("Acknowledgments:")
# #                     apply_ack_title_style(title_para)
                    
# #                     match = re.match(r"(?i)^(acknowledgements|acknowledgments)\s*:?\s*(.*)", text)
# #                     actual_content = match.group(2) if match else content
                    
# #                     apply_ack_text_style(para, text=actual_content)
# #                     print("[ACKNOWLEDGMENTS INLINE SPLIT]")
# #                 else:
# #                     apply_ack_title_style(para, text="Acknowledgments:")
# #                     print("[ACKNOWLEDGMENTS TITLE]")
                
# #                 continue

# #             if in_acknowledgments:
# #                 # Stop conditions for Acknowledgments
# #                 stop_ack = ["references", "funding", "conflict of interest", "research ethics", "informed consent", "author contributions", "what is known", "what is new", "introduction"]
# #                 is_heading, _ = is_paragraph_heading(para, text)
# #                 if any(lower_text.startswith(x) for x in stop_ack) or is_heading:
# #                     in_acknowledgments = False
# #                 else:
# #                     apply_ack_text_style(para)
# #                     print("[ACKNOWLEDGMENTS TEXT]")
# #                     continue

# #             # ---------------------------------
# #             # AUTHOR CONTRIBUTIONS
# #             # ---------------------------------

# #             if lower_text.startswith("author contributions") or lower_text.startswith("contributions"):
# #                 # We have a clash where "contributions" might match something else? 
# #                 # Let's be careful. The user said "Author contributions/contributions these section titles"
# #                 if lower_text == "author contributions" or lower_text == "contributions" or lower_text.startswith("author contributions:") or lower_text.startswith("contributions:"):
# #                     in_author_contrib = True
# #                     in_acknowledgments = False # break out of ack if we are in it
                    
# #                     content = lower_text.replace("author contributions", "").replace("contributions", "").replace(":", "").strip()
# #                     if content:
# #                         title_para = para.insert_paragraph_before("Author contributions:")
# #                         apply_author_contrib_head_style(title_para)
                        
# #                         match = re.match(r"(?i)^(author contributions|contributions)\s*:?\s*(.*)", text)
# #                         actual_content = match.group(2) if match else content
                        
# #                         apply_author_contrib_style(para, text=actual_content)
# #                         print("[AUTHOR CONTRIB INLINE SPLIT]")
# #                         in_author_contrib = False
# #                     else:
# #                         apply_author_contrib_head_style(para, text="Author contributions:")
# #                         print("[AUTHOR CONTRIB TITLE]")
                    
# #                     continue

# #             if in_author_contrib:
# #                 # Stop conditions for Author Contributions
# #                 stop_contrib = ["references", "funding", "conflict of interest", "research ethics", "informed consent", "acknowledgments", "acknowledgements"]
# #                 is_heading, _ = is_paragraph_heading(para, text)
                
# #                 if any(lower_text.startswith(x) for x in stop_contrib) or is_heading:
# #                     in_author_contrib = False
# #                 else:
# #                     apply_author_contrib_style(para)
# #                     print("[AUTHOR CONTRIB TEXT]")
# #                     continue

# #             # ---------------------------------
# #             # CONFLICT OF INTEREST
# #             # ---------------------------------

# #             if lower_text.startswith("conflict of interest") or lower_text.startswith("conflicts of interest") or lower_text.startswith("competing interests"):
# #                 in_competing_interests = True
# #                 in_acknowledgments = False
# #                 in_author_contrib = False
                
# #                 content = lower_text.replace("conflict of interest", "").replace("conflicts of interest", "").replace("competing interests", "").replace(":", "").strip()
# #                 if content:
# #                     title_para = para.insert_paragraph_before("Conflict of interest:")
# #                     apply_competing_interests_head_style(title_para)
                    
# #                     match = re.match(r"(?i)^(conflict of interest|conflicts of interest|competing interests)\s*:?\s*(.*)", text)
# #                     actual_content = match.group(2) if match else content
                    
# #                     apply_financial_disclosure_style(para, text=actual_content)
# #                     print("[COMPETING INTERESTS INLINE SPLIT]")
# #                 else:
# #                     apply_competing_interests_head_style(para, text="Conflict of interest:")
# #                     print("[COMPETING INTERESTS TITLE]")
                
# #                 continue

# #             if in_competing_interests:
# #                 stop_competing = ["references", "funding", "research ethics", "informed consent", "acknowledgments", "acknowledgements", "author contributions", "contributions"]
# #                 is_heading, _ = is_paragraph_heading(para, text)
                
# #                 if any(lower_text.startswith(x) for x in stop_competing) or is_heading:
# #                     in_competing_interests = False
# #                 else:
# #                     apply_financial_disclosure_style(para)
# #                     print("[COMPETING INTERESTS TEXT]")
# #                     continue

# #             # ---------------------------------
# #             # REFERENCES
# #             # ---------------------------------

# #             if lower_text.startswith("references"):
# #                 in_references = True
# #                 in_acknowledgments = False
# #                 in_author_contrib = False
# #                 in_competing_interests = False
                
# #                 content = lower_text.replace("references", "").replace(":", "").strip()
# #                 if content:
# #                     title_para = para.insert_paragraph_before("References:")
# #                     apply_reference_head_style(title_para)
                    
# #                     match = re.match(r"(?i)^(references)\s*:?\s*(.*)", text)
# #                     actual_content = match.group(2) if match else content
                    
# #                     apply_reference_style(para, text=actual_content)
# #                     print("[REFERENCES INLINE SPLIT]")
# #                 else:
# #                     apply_reference_head_style(para, text="References:")
# #                     print("[REFERENCES TITLE]")
                
# #                 continue

# #             if in_references:
# #                 # Stop conditions for References are usually very few, maybe tables/figures at the end
# #                 # but we will rely on standard headings if any (like Appendices)
# #                 stop_ref = ["appendix", "appendices", "supplementary material"]
# #                 is_heading, _ = is_paragraph_heading(para, text)
                
# #                 if any(lower_text.startswith(x) for x in stop_ref) or is_heading:
# #                     in_references = False
# #                 else:
# #                     # Remove "BIBLIOGRAPHY" artifact often injected by reference managers like EndNote
# #                     if "BIBLIOGRAPHY" in text.upper():
# #                         for run in para.runs:
# #                             if "BIBLIOGRAPHY" in run.text.upper():
# #                                 import re as regex_lib
# #                                 run.text = regex_lib.sub(r'(?i)BIBLIOGRAPHY', '', run.text)
                    
# #                     apply_reference_style(para)
# #                     print("[REFERENCE TEXT]")
# #                     continue

# #             # ---------------------------------
# #             # BODY
# #             # ---------------------------------

# #             is_intro = style_body(para, is_after_introduction=is_after_introduction)
# #             # Only set is_after_introduction to True if it was the Introduction heading
# #             # We want it to only apply to the IMMEDIATELY following paragraph, so we reset it to False if it wasn't the Introduction heading.
# #             # Wait, what if the immediately following paragraph is blank? 
# #             # Blank paragraphs are skipped earlier in the loop (`if not text: continue`).
# #             is_after_introduction = is_intro

# #         if in_corresponding_block and corresponding_paras:
# #             merge_corresponding_block(corresponding_paras)
            
# #         # =====================================
# #         # INSERT CITATION BLOCK
# #         # =====================================
# #         target_para = None
# #         if keywords_para:
# #             target_para = keywords_para
# #         elif abstract_end_para:
# #             target_para = abstract_end_para
# #         elif corresponding_end_para:
# #             target_para = corresponding_end_para
            
# #         if target_para and article_title_text and authors_line_text:
# #             insert_citation_block(doc, target_para, article_title_text, authors_line_text)
# #         elif article_title_text and authors_line_text:
# #             new_p = doc.add_paragraph()
# #             insert_citation_block(doc, new_p, article_title_text, authors_line_text)

# #         # -------------------------------------
# #         # TABLES
# #         # -------------------------------------

# #         for table in doc.tables:

# #             try:
# #                 table.style = "Table Grid"
# #             except:
# #                 pass

# #         # -------------------------------------
# #         # TABLE AND FIGURE CAPTIONS / TABLE STYLING
# #         # -------------------------------------

# #         apply_table_and_figure_styles(doc)

# #         # -------------------------------------
# #         # SAVE
# #         # -------------------------------------

# #         doc.save(output_file)

# #         print(f"[SAVED] {output_file}\n")

# #     except BadZipFile:

# #         print(f"[INVALID DOCX] {input_file}")

# #     except Exception as e:

# #         print(f"[ERROR] {input_file}")
# #         print(e)

# def process_document(input_file, output_file):
#     """
#     Reads a Word document, formats it section by section, and saves the result.
#     Sections handled in order: Title → Authors → Affiliations → Corresponding Author
#                                → Abstract → Keywords → Body Sections → References
#     """

#     # --- SETUP ---
#     doc = Document(input_file)
#     clear_content_controls(doc)
#     cleanup_document_text(doc)
#     create_document_styles(doc)

#     # --- FLAGS: track where we are ---
#     title_done              = False
#     authors_done            = False
#     abstract_started        = False
#     inside_abstract         = False
#     abstract_done           = False
#     in_corresponding_block  = False
#     corresponding_done      = False
#     expect_keywords_content = False   # True when keywords label and content are on separate lines
#     keywords_done           = False
#     in_acknowledgments      = False
#     in_author_contrib       = False
#     in_competing_interests  = False
#     in_references           = False
#     is_after_introduction   = False
#     is_first_para           = True
#     last_was_structured     = False   # True for one iteration after a structured abstract para
#     last_was_corresponding  = False   # True for one iteration after the corresponding block ends

#     # --- STORAGE ---
#     article_title_text   = ""
#     authors_line_text    = ""
#     corresponding_paras  = []         # Collect paras to merge into one block
#     corresponding_lines_count = 0

#     # Anchor paragraphs — used to decide WHERE to insert the citation block
#     keywords_para          = None
#     abstract_end_para      = None
#     corresponding_end_para = None

#     # Check upfront whether the doc has an explicit "ABSTRACT" heading
#     has_explicit_abstract = any(clean_text(p.text).upper() == "ABSTRACT" or is_structured_abstract(clean_text(p.text)) for p in doc.paragraphs)

#     # =========================================================
#     # MAIN LOOP
#     # =========================================================
#     for para in doc.paragraphs:
#         text = clean_text(para.text)

#         # --- One-shot bookkeeping (runs once right after corresponding block ends) ---
#         if last_was_corresponding:
#             if not corresponding_end_para:
#                 corresponding_end_para = para
#             last_was_corresponding = False

#         # --- One-shot bookkeeping (runs once right after a structured abstract para) ---
#         if last_was_structured:
#             if not abstract_end_para:
#                 abstract_end_para = para
#             last_was_structured = False
#             abstract_done = True

#         # Skip and delete empty paragraphs
#         if not text:
#             try:
#                 para._element.getparent().remove(para._element)
#             except Exception:
#                 para.clear()
#             continue

#         lower_text = text.lower().strip()

#         # ── 1. TITLE ──────────────────────────────────────────
#         if not title_done and is_probable_title(para, is_first_para):
#             article_title_text = text
#             insert_front_matter(doc, para, text)
#             style_title(para)
#             title_done    = True
#             is_first_para = False
#             continue

#         is_first_para = False

#         # ── 2. AUTHORS ────────────────────────────────────────
#         if title_done and not authors_done:
#             if is_probable_author_line(text):
#                 authors_line_text = text
#                 style_authors(para)
#                 continue
#             elif is_probable_affiliation(text):
#                 authors_done = True   # Affiliation line signals authors are done

#         # ── 3. CORRESPONDING AUTHOR BLOCK ─────────────────────
#         #    Collect all lines until we hit an "@" or a known stop-word,
#         #    then merge them into a single styled paragraph.
#         if not corresponding_done and is_corresponding_author(text) and not in_corresponding_block:
#             in_corresponding_block    = True
#             corresponding_lines_count = 0
#             corresponding_paras       = [para]

#             # Single-line case: email already on same line
#             if "@" in text:
#                 in_corresponding_block = False
#                 corresponding_done     = True
#                 merge_corresponding_block(corresponding_paras)
#                 corresponding_paras    = []
#                 last_was_corresponding = True
#             continue

#         if in_corresponding_block:
#             stop_heads = [
#                 "keywords", "introduction", "background", "acknowledgments",
#                 "acknowledgements", "research ethics", "informed consent",
#                 "author contributions", "references"
#             ]
#             hit_stop = (
#                 text.upper() == "ABSTRACT"
#                 or is_structured_abstract(text)
#                 or any(lower_text.startswith(h) for h in stop_heads)
#             )
#             if hit_stop:
#                 # Stop collecting — merge what we have
#                 in_corresponding_block = False
#                 corresponding_done     = True
#                 if not corresponding_end_para:
#                     corresponding_end_para = para
#                 merge_corresponding_block(corresponding_paras)
#                 corresponding_paras = []
#                 # Don't 'continue' — this line still needs processing below
#             else:
#                 corresponding_paras.append(para)
#                 corresponding_lines_count += 1
#                 # Also stop if we found the email or block is suspiciously long
#                 if "@" in text or corresponding_lines_count > 10:
#                     in_corresponding_block = False
#                     corresponding_done     = True
#                     merge_corresponding_block(corresponding_paras)
#                     corresponding_paras    = []
#                     last_was_corresponding = True
#                 continue

#         # ── 3b. CORRESPONDENCE CONTINUATION ───────────────────
#         #    Telephone / fax lines that follow the main block
#         if corresponding_done and not abstract_started:
#             if lower_text.startswith(("telephone", "tel:", "fax", "mobile")):
#                 from modules.styles import apply_corresponding_style
#                 apply_corresponding_style(para, symbol="", text=text)
#                 corresponding_end_para = para
#                 continue

#         # ── 4. AFFILIATIONS ───────────────────────────────────
#         if not abstract_started and not corresponding_done and not in_corresponding_block:
#             if is_probable_affiliation(text):
#                 style_affiliation(para)
#                 continue

#         # ── 5. STRUCTURED ABSTRACT ────────────────────────────
#         #    Detected anywhere before abstract_done (e.g. "Background: ... Methods: ...")
#         if not inside_abstract and not abstract_done and is_structured_abstract(text):
#             abstract_started  = True
#             process_structured_abstract(doc, para, add_title=True)
#             last_was_structured = True
#             continue

#         # ── 6. UNSTRUCTURED ABSTRACT (no explicit heading) ────
#         if not abstract_started and not abstract_done and not has_explicit_abstract and not in_corresponding_block:
#             abstract_started = True
#             stop_heads_check = [
#                 "keywords", "key words", "key-words",
#                 "introduction", "references", "discussion", "conclusion", "conclusions"
#             ]
#             if any(lower_text.startswith(h) for h in stop_heads_check):
#                 abstract_done = True   # This line is already past the abstract
#             else:
#                 # Insert an "ABSTRACT" label above this paragraph
#                 title_para = para.insert_paragraph_before("")
#                 apply_abstract_title_style(title_para, text="ABSTRACT")
#                 inside_abstract = True
#                 apply_abstract_text_style(para)
#                 continue

#         # ── 7. EXPLICIT "ABSTRACT" HEADING ────────────────────
#         if not abstract_done and text.upper() == "ABSTRACT":
#             inside_abstract  = True
#             abstract_started = True
#             apply_abstract_title_style(para, text="ABSTRACT")
#             continue

#         # ── 8. ABSTRACT BODY ──────────────────────────────────
#         if inside_abstract:
#             stop_found = any(lower_text.startswith(h) for h in [
#                 "keywords", "key words", "key-words", "references"
#             ]) or bool(re.match(
#                 r"^(\d+\.?\s*)?(introduction|background|methods|materials and methods|results|discussion|conclusion|conclusions)$",
#                 lower_text
#             ))

#             if stop_found:
#                 inside_abstract = False
#                 abstract_done   = True
#                 if not abstract_end_para:
#                     abstract_end_para = para
#                 # Fall through — this line still needs processing below
#             elif is_structured_abstract(text):
#                 process_structured_abstract(doc, para)
#                 continue
#             else:
#                 apply_abstract_text_style(para)
#                 continue

#         # ── 9. KEYWORDS ───────────────────────────────────────
#         #    Two sub-cases:
#         #      a) "Keywords: word1, word2"  — label and content on ONE line
#         #      b) "Keywords:"               — content is on the NEXT line
#         if expect_keywords_content:
#             # This paragraph is the keyword content line (case b)
#             formatted = format_keyword_content(text)
#             para.clear()
#             para.add_run(formatted)
#             apply_keywords_text_style(para)
#             expect_keywords_content = False
#             keywords_done           = True
#             abstract_done           = True
#             continue

#         if not keywords_done and any(lower_text.startswith(k) for k in ["keywords", "key words", "key-words"]):
#             if not keywords_para:
#                 keywords_para = para
#             is_kw, has_content = process_keywords(para)
#             if is_kw:
#                 expect_keywords_content = not has_content   # True → look for content on next line
#                 if has_content:
#                     keywords_done = True
#                 abstract_done = True
#                 continue

#         # ── 10. ACKNOWLEDGMENTS ───────────────────────────────
#         #    If content is on the same line as the heading, split into two paragraphs.
#         if lower_text.startswith(("acknowledgments", "acknowledgements")):
#             in_acknowledgments = True
#             content = re.match(r"(?i)^(acknowledgements|acknowledgments)\s*:?\s*(.*)", text)
#             body    = content.group(2).strip() if content else ""
#             if body:
#                 title_para = para.insert_paragraph_before("Acknowledgments:")
#                 apply_ack_title_style(title_para)
#                 apply_ack_text_style(para, text=body)
#             else:
#                 apply_ack_title_style(para, text="Acknowledgments:")
#             continue

#         if in_acknowledgments:
#             stop_ack = [
#                 "references", "funding", "conflict of interest",
#                 "research ethics", "informed consent", "author contributions",
#                 "what is known", "what is new", "introduction"
#             ]
#             is_heading, _ = is_paragraph_heading(para, text)
#             if any(lower_text.startswith(x) for x in stop_ack) or is_heading:
#                 in_acknowledgments = False   # Fall through to process this line
#             else:
#                 apply_ack_text_style(para)
#                 continue

#         # ── 11. AUTHOR CONTRIBUTIONS ──────────────────────────
#         auth_match = re.match(r"(?i)^(author'?s?'?\s*contributions?|contributions?(?:\s*of\s*authors?)?|authors?|contributors?)\s*(:?)\s*(.*)", text)
#         is_auth_contrib_heading = False
#         if auth_match:
#             kw = auth_match.group(1).lower()
#             has_colon = bool(auth_match.group(2))
#             body_text = auth_match.group(3).strip()
            
#             if kw in ["author", "authors", "contributor", "contributors"]:
#                 if has_colon or not body_text:
#                     is_auth_contrib_heading = True
#             else:
#                 is_auth_contrib_heading = True

#         if is_auth_contrib_heading:
#             in_author_contrib  = True
#             in_acknowledgments = False
            
#             if body_text:
#                 title_para = para.insert_paragraph_before("Author contributions:")
#                 apply_author_contrib_head_style(title_para)
#                 apply_author_contrib_style(para, text=body_text)
#                 in_author_contrib = False
#             else:
#                 apply_author_contrib_head_style(para, text="Author contributions:")
#             continue

#         if in_author_contrib:
#             stop_contrib = [
#                 "references", "funding", "conflict of interest",
#                 "research ethics", "informed consent",
#                 "acknowledgments", "acknowledgements"
#             ]
#             is_heading, _ = is_paragraph_heading(para, text)
#             if any(lower_text.startswith(x) for x in stop_contrib) or is_heading:
#                 in_author_contrib = False
#             else:
#                 apply_author_contrib_style(para)
#                 continue

#         # ── 12. CONFLICT OF INTEREST ──────────────────────────
#         if lower_text.startswith(("conflict of interest", "conflicts of interest", "competing interests")):
#             in_competing_interests = True
#             in_acknowledgments     = False
#             in_author_contrib      = False
#             content = re.match(r"(?i)^(conflict of interest|conflicts of interest|competing interests)\s*:?\s*(.*)", text)
#             body    = content.group(2).strip() if content else ""
#             if body:
#                 title_para = para.insert_paragraph_before("Conflict of interest:")
#                 apply_competing_interests_head_style(title_para)
#                 apply_competing_interests_style(para, text=body)
#             else:
#                 apply_competing_interests_head_style(para, text="Conflict of interest:")
#             continue

#         if in_competing_interests:
#             stop_competing = [
#                 "references", "funding", "research ethics", "informed consent",
#                 "acknowledgments", "acknowledgements", "author contributions", "contributions"
#             ]
#             is_heading, _ = is_paragraph_heading(para, text)
#             if any(lower_text.startswith(x) for x in stop_competing) or is_heading:
#                 in_competing_interests = False
#             else:
#                 apply_competing_interests_style(para)
#                 continue

#         # ── 13. REFERENCES ────────────────────────────────────
#         if lower_text.startswith("references"):
#             in_references      = True
#             in_acknowledgments = False
#             in_author_contrib  = False
#             in_competing_interests = False
#             content = re.match(r"(?i)^(references)\s*:?\s*(.*)", text)
#             body    = content.group(2).strip() if content else ""
#             if body:
#                 title_para = para.insert_paragraph_before("References:")
#                 apply_reference_head_style(title_para)
#                 apply_reference_style(para, text=body)
#             else:
#                 apply_reference_head_style(para, text="References:")
#             continue

#         if in_references:
#             stop_ref   = ["appendix", "appendices", "supplementary material"]
#             is_heading, _ = is_paragraph_heading(para, text)
#             if any(lower_text.startswith(x) for x in stop_ref) or is_heading:
#                 in_references = False
#             else:
#                 # Strip any "BIBLIOGRAPHY" artifact injected by reference managers
#                 for run in para.runs:
#                     if "BIBLIOGRAPHY" in run.text.upper():
#                         run.text = re.sub(r"(?i)BIBLIOGRAPHY", "", run.text)
#                 apply_reference_style(para)
#                 continue

#         # ── 14. BODY ──────────────────────────────────────────
#         #    Everything else — headings, body text, intro paragraph, etc.
#         #    style_body() returns True if this paragraph was the Introduction heading,
#         #    so the next paragraph (first body para) can be styled differently.
#         is_intro             = style_body(para, is_after_introduction=is_after_introduction)
#         is_after_introduction = is_intro

#     # =========================================================
#     # POST-LOOP CLEANUP
#     # =========================================================

#     # Merge any remaining corresponding block that never closed
#     if in_corresponding_block and corresponding_paras:
#         merge_corresponding_block(corresponding_paras)

#     # ── INSERT CITATION BLOCK ─────────────────────────────────
#     #    Place it after keywords → abstract → corresponding block (in priority order)
#     if article_title_text and authors_line_text:
#         target_para = keywords_para or abstract_end_para or corresponding_end_para
#         if target_para:
#             insert_citation_block(doc, target_para, article_title_text, authors_line_text)
#         else:
#             insert_citation_block(doc, doc.add_paragraph(), article_title_text, authors_line_text)

#     # ── TABLES ───────────────────────────────────────────────
#     for table in doc.tables:
#         try:
#             table.style = "Table Grid"
#         except Exception:
#             pass

#     apply_table_and_figure_styles(doc)

#     # ── SAVE ─────────────────────────────────────────────────
#     doc.save(output_file)
#     print(f"[SAVED] {output_file}")

# # =========================================================
# # PROCESS BATCH
# # =========================================================

# def convert_doc_to_docx(doc_path, docx_path):
#     import pythoncom
#     import win32com.client as win32
#     pythoncom.CoInitialize()
#     word = win32.Dispatch("Word.Application")
#     word.Visible = False
#     try:
#         doc = word.Documents.Open(str(doc_path))
#         doc.SaveAs(str(docx_path), FileFormat=16) # 16 = wdFormatXMLDocument
#         doc.Close()
#     finally:
#         word.Quit()

# def process_batch(input_folder=INPUT_FOLDER, output_folder=OUTPUT_FOLDER):

#     files = []

#     for f in Path(input_folder).iterdir():

#         if not f.is_file():
#             continue

#         if f.name.startswith("~$"):
#             continue

#         if f.suffix.lower() not in [".docx", ".doc"]:
#             continue

#         files.append(f)

#     if not files:

#         print("No DOC or DOCX files found.")
#         return []

#     processed_files = []

#     for file in files:

#         output_name = f"Styled_{file.stem}.docx"
#         output_file = Path(output_folder) / output_name
        
#         if file.suffix.lower() == ".doc":
#             temp_docx = Path(input_folder) / f"{file.stem}_temp.docx"
#             try:
#                 print(f"[CONVERTING DOC] {file.name} to DOCX")
#                 convert_doc_to_docx(file.resolve(), temp_docx.resolve())
#                 process_document(temp_docx, output_file)
#                 if temp_docx.exists():
#                     os.remove(temp_docx)
#                 processed_files.append(output_name)
#             except Exception as e:
#                 print(f"[ERROR CONVERTING] {file.name}")
#                 print(e)
#                 if temp_docx.exists():
#                     try:
#                         os.remove(temp_docx)
#                     except:
#                         pass
#         else:
#             process_document(file, output_file)
#             processed_files.append(output_name)
            
#     return processed_files


# # =========================================================
# # MAIN
# # =========================================================

# if __name__ == "__main__":

#     process_batch()

#     print("\nAll files processed.")
