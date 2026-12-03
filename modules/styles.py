from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.style import WD_STYLE_TYPE

# =========================================================
# CREATE DOCUMENT STYLES
# =========================================================
# def create_document_styles(doc):
#     styles = doc.styles

#     if "Article_Title" not in [s.name for s in styles]:
#         style = styles.add_style("Article_Title", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(18)
#         style.font.bold = True

#     if "Authors" not in [s.name for s in styles]:
#         style = styles.add_style("Authors", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "Affiliations" not in [s.name for s in styles]:
#         style = styles.add_style("Affiliations", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(10)

#     if "Correspondence" not in [s.name for s in styles]:
#         style = styles.add_style("Correspondence", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(10)

#     if "keywords-title" not in [s.name for s in styles]:
#         style = styles.add_style("keywords-title", WD_STYLE_TYPE.PARAGRAPH)
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True

#     if "Keywords" not in [s.name for s in styles]:
#         style = styles.add_style("Keywords", WD_STYLE_TYPE.PARAGRAPH)
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "paragraph" not in [s.name for s in styles]:
#         style = styles.add_style("paragraph", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "Paragraph_DropCap_§" not in [s.name for s in styles]:
#         style = styles.add_style("Paragraph_DropCap_§", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     for i in range(1, 5):
#         h_name = f"Head{i}"
#         if h_name not in [s.name for s in styles]:
#             style = styles.add_style(h_name, WD_STYLE_TYPE.PARAGRAPH)
#             style.base_style = styles["Normal"]
#             style.hidden = False
#             style.quick_style = True
#             style.font.name = "Times New Roman"
#             style.font.size = Pt(11)
#             if i in [1, 2]:
#                 style.font.bold = True
#             if i == 3:
#                 style.font.italic = True

#     if "Acknowledgement_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Acknowledgement_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True

#     if "Acknowledgement" not in [s.name for s in styles]:
#         style = styles.add_style("Acknowledgement", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "Abstract_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Abstract_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(12)
#         style.font.bold = True

#     if "Abstract" not in [s.name for s in styles]:
#         style = styles.add_style("Abstract", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "au_fname" not in [s.name for s in styles]:
#         style = styles.add_style("au_fname", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["au_fname"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(11)

#     if "au_surname" not in [s.name for s in styles]:
#         style = styles.add_style("au_surname", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["au_surname"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(11)
#     style.font.bold = False

#     if "cite_fn" not in [s.name for s in styles]:
#         style = styles.add_style("cite_fn", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["cite_fn"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(12)
#     style.font.superscript = True

#     if "cite_fig" not in [s.name for s in styles]:
#         style = styles.add_style("cite_fig", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["cite_fig"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(11)
#     style.font.bold = True

#     if "cite_tbl" not in [s.name for s in styles]:
#         style = styles.add_style("cite_tbl", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["cite_tbl"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(11)
#     style.font.bold = True

#     if "bib_number" not in [s.name for s in styles]:
#         style = styles.add_style("bib_number", WD_STYLE_TYPE.CHARACTER)
#     else:
#         style = styles["bib_number"]
#     style.font.name = "Times New Roman"
#     style.font.size = Pt(11)

#     bib_char_styles = [
#         "bib_surname", "bib_fname", "bib_etal", "bib_article", 
#         "bib_journal", "bib_year", "bib_volume", "bib_issue", "bib_fpage", "bib_lpage"
#     ]
#     for b_style in bib_char_styles:
#         if b_style not in [s.name for s in styles]:
#             st = styles.add_style(b_style, WD_STYLE_TYPE.CHARACTER)
#         else:
#             st = styles[b_style]
#         st.font.name = "Times New Roman"
#         st.font.size = Pt(11)

#     if "COPYRIGHT" not in [s.name for s in styles]:
#         style = styles.add_style("COPYRIGHT", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(10)

#     if "CITAZIONE" not in [s.name for s in styles]:
#         style = styles.add_style("CITAZIONE", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "TESTATINA PRIMO AUTORE" not in [s.name for s in styles]:
#         style = styles.add_style("TESTATINA PRIMO AUTORE", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "TESTATINA TITOLO CORRENTE" not in [s.name for s in styles]:
#         style = styles.add_style("TESTATINA TITOLO CORRENTE", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "DOI" not in [s.name for s in styles]:
#         style = styles.add_style("DOI", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(10)

#     if "TIPO_ARTICOLO" not in [s.name for s in styles]:
#         style = styles.add_style("TIPO_ARTICOLO", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(12)

#     if "Table_Title" not in [s.name for s in styles]:
#         style = styles.add_style("Table_Title", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "Fig_Caption" not in [s.name for s in styles]:
#         style = styles.add_style("Fig_Caption", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.hidden = False
#         style.quick_style = True
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)

#     if "Table_Footnote" not in [s.name for s in styles]:
#         style = styles.add_style("Table_Footnote", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(10)

#     if "TABLE_HEAD_CENTERED" not in [s.name for s in styles]:
#         style = styles.add_style("TABLE_HEAD_CENTERED", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True
#         style.alignment = WD_ALIGN_PARAGRAPH.CENTER

#     if "Table_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Table_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True
#         style.alignment = WD_ALIGN_PARAGRAPH.LEFT

#     if "TABLE_BODY_CENTERED" not in [s.name for s in styles]:
#         style = styles.add_style("TABLE_BODY_CENTERED", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.alignment = WD_ALIGN_PARAGRAPH.CENTER

#     if "Table_Body" not in [s.name for s in styles]:
#         style = styles.add_style("Table_Body", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.alignment = WD_ALIGN_PARAGRAPH.LEFT


#     if "Author_Contrib_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Author_Contrib_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True
#         style.alignment = WD_ALIGN_PARAGRAPH.LEFT

#     if "Author_Contrib" not in [s.name for s in styles]:
#         style = styles.add_style("Author_Contrib", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

#     if "Competing_Interests_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Competing_Interests_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True
#         style.alignment = WD_ALIGN_PARAGRAPH.LEFT

#     if "Competing_Interests" not in [s.name for s in styles]:
#         style = styles.add_style("Competing_Interests", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

#     if "Reference_Head" not in [s.name for s in styles]:
#         style = styles.add_style("Reference_Head", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.font.bold = True
#         style.alignment = WD_ALIGN_PARAGRAPH.LEFT

#     if "References" not in [s.name for s in styles]:
#         style = styles.add_style("References", WD_STYLE_TYPE.PARAGRAPH)
#         style.base_style = styles["Normal"]
#         style.font.name = "Times New Roman"
#         style.font.size = Pt(11)
#         style.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# =========================================================
# HELPER FUNCTION - CREATE PARAGRAPH STYLE
# =========================================================
def add_para_style(styles, name, size, bold=False, italic=False, align=None, base_style_name="Normal"):
    """
    Creates a paragraph style if it doesn't already exist.

    Parameters:
        styles : Word document style collection
        name   : Style name
        size   : Font size
        bold   : True/False for bold text
        italic : True/False for italic text
        align  : Paragraph alignment
    """

    # Skip if style already exists
    if name in [s.name for s in styles]:
        return

    # Create new paragraph style
    style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)

    # Use specified base style if available
    try:
        if base_style_name in styles:
            style.base_style = styles[base_style_name]
        else:
            style.base_style = styles["Normal"]
    except KeyError:
        pass

    # Font settings
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic

    # Apply alignment if provided
    if align:
        style.alignment = align


# =========================================================
# HELPER FUNCTION - CREATE CHARACTER STYLE
# =========================================================
def add_char_style(styles, name, size, bold=False, superscript=False):
    """
    Creates a character style.

    Character styles are used for formatting
    specific words or runs inside a paragraph.

    Example:
        Author name
        Citation number
        Figure reference
    """

    # Create style if it doesn't exist
    if name not in [s.name for s in styles]:
        style = styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
    else:
        style = styles[name]

    # Font settings
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.superscript = superscript


# =========================================================
# MAIN FUNCTION
# =========================================================
def create_document_styles(doc):
    """
    Creates all custom styles required for the journal/article.

    Styles created:
        - Article Title
        - Authors
        - Affiliations
        - Abstract
        - Headings
        - Tables
        - References
        - Character styles
    """

    styles = doc.styles

    # Shortcuts for alignment
    J = WD_ALIGN_PARAGRAPH.JUSTIFY
    C = WD_ALIGN_PARAGRAPH.CENTER

    # =====================================================
    # PARAGRAPH STYLES
    # =====================================================
    #
    # Format:
    # (Style Name, Font Size, Bold, Italic, Alignment)
    #
    para_styles = [

        # ---------- Front Matter ----------
        ("Article_Title", 18, True, False, None),
        ("Authors", 11, False, False, None),
        ("Affiliations", 10, False, False, None),
        ("Correspondence", 10, False, False, None),

        # ---------- Keywords ----------
        ("keywords-title", 11, True, False, None),
        ("Keywords", 11, False, False, None),

        # ---------- Body Text ----------
        ("paragraph", 11, False, False, None),
        ("Paragraph_DropCap_§", 11, False, False, None),
        ("Paragraph_Post_Head", 11, False, False, None),

        # ---------- Headings ----------
        ("Head1", 11, True, False, None),
        ("Head2", 11, True, False, None),
        ("Head3", 11, False, True, None),
        ("Head4", 11, False, False, None),

        # ---------- Box Styles ----------
        ("Box_Title", 11, True, False, None, "Normal"),
        ("Box_List1", 11, False, False, None, "List Bullet"),

        # ---------- Abstract ----------
        ("Abstract_Head", 12, True, False, None),
        ("Abstract", 11, False, False, None),

        # ---------- Acknowledgement ----------
        ("Acknowledgement_Head", 11, True, False, None),
        ("Acknowledgement", 11, False, False, None),

        # ---------- Journal Metadata ----------
        ("COPYRIGHT", 10, False, False, None),
        ("CITAZIONE", 11, False, False, None),
        ("TESTATINA PRIMO AUTORE", 11, False, False, None),
        ("TESTATINA TITOLO CORRENTE", 11, False, False, None),
        ("DOI", 10, False, False, None),
        ("TIPO_ARTICOLO", 12, False, False, None),

        # ---------- Figure / Table ----------
        ("Table_Title", 11, False, False, None),
        ("Fig_Caption", 11, False, False, None),
        ("Table_Footnote", 10, False, False, None),

        # ---------- Table Styles ----------
        ("TABLE_HEAD_CENTERED", 11, True, False, C),
        ("Table_Head", 11, True, False, None),
        ("TABLE_BODY_CENTERED", 11, False, False, C),
        ("Table_Body", 11, False, False, None),

        # ---------- Author Contribution ----------
        ("Author_Contrib_Head", 11, True, False, None),
        ("Author_Contrib", 11, False, False, J),

        # ---------- Competing Interests ----------
        ("Competing_Interests_Head", 11, True, False, None),
        ("Competing_Interests", 11, False, False, J),

        # ---------- References ----------
        ("Reference_Head", 11, True, False, None),
        ("References", 11, False, False, J),
    ]

    # Create all paragraph styles
    for style_tuple in para_styles:
        if len(style_tuple) == 6:
            name, size, bold, italic, align, base_style_name = style_tuple
            add_para_style(styles, name, size, bold, italic, align, base_style_name)
        else:
            name, size, bold, italic, align = style_tuple
            add_para_style(styles, name, size, bold, italic, align)

    # =====================================================
    # CHARACTER STYLES
    # =====================================================
    #
    # Format:
    # (Style Name, Font Size, Bold, Superscript)
    #
    char_styles = [

        # ---------- Author Names ----------
        ("au_fname", 11, False, False),
        ("au_surname", 11, False, False),

        # ---------- Citation ----------
        ("cite_fn", 12, False, True),
        ("cite_fig", 11, True, False),
        ("cite_tbl", 11, True, False),

        # ---------- Reference Elements ----------
        ("bib_number", 11, False, False),
        ("bib_surname", 11, False, False),
        ("bib_fname", 11, False, False),
        ("bib_etal", 11, False, False),
        ("bib_article", 11, False, False),
        ("bib_journal", 11, False, False),
        ("bib_year", 11, False, False),
        ("bib_volume", 11, False, False),
        ("bib_issue", 11, False, False),
        ("bib_fpage", 11, False, False),
        ("bib_lpage", 11, False, False),
    ]

    # Create all character styles
    for name, size, bold, superscript in char_styles:
        add_char_style(styles, name, size, bold, superscript)
        

from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
import re


# ─── tiny helpers ────────────────────────────────────────────────────────────

def _set_run(run, size, bold=False, italic=False, color=None, superscript=False,
             underline=False, highlight=None):
    """Apply common font settings to a run in one call."""
    run.font.name = "Times New Roman"
    run.font.size = size
    if bold:        run.bold = True
    if italic:      run.italic = True
    if color:       run.font.color.rgb = color
    if underline:   run.font.underline = True
    if superscript: run.font.superscript = True
    if highlight:   run.font.highlight_color = highlight

def _set_para(para, style, align):
    """Apply style + alignment to a paragraph."""
    para.style = style
    para.alignment = align

def _clear_and_add(para, text, size, bold=False, italic=False,
                   highlight=None, superscript=False):
    """Clear paragraph, add one run, return the run."""
    para.clear()
    run = para.add_run(text)
    _set_run(run, size, bold=bold, italic=italic,
             highlight=highlight, superscript=superscript)
    return run

def _fix_existing_runs(para, size):
    """Re-font every existing run, apply global replacements, and auto-style citations."""
    from modules.rules import apply_global_text_replacements
    import re
    
    pattern = (r"(?i)\b(?:(?:supplementary|supplementry|supplement|suppl\.?)\s+)?"
               r"(?:figure|fig\.?|table|tbl\.?|tab\.?)\s*"
               r"(?:[0-9]+|[ivxlcdm]+)[a-z]?\.?\b")
               
    old_runs = []
    for run in para.runs:
        old_runs.append({
            'text': apply_global_text_replacements(run.text),
            'bold': run.bold,
            'italic': run.italic,
            'underline': run.font.underline,
            'superscript': run.font.superscript,
            'color': run.font.color.rgb if run.font.color else None,
            'highlight': run.font.highlight_color,
            'style': run.style.name if run.style else None
        })
        
    para.clear()
    
    for r_data in old_runs:
        text = r_data['text']
        if not text:
            continue
            
        last = 0
        for m in re.finditer(pattern, text):
            s, e = m.span()
            if s > last:
                r = para.add_run(text[last:s])
                _set_run(r, size, bold=r_data['bold'], italic=r_data['italic'], color=r_data['color'], superscript=r_data['superscript'], underline=r_data['underline'], highlight=r_data['highlight'])
                if r_data['style'] and r_data['style'] != 'Default Paragraph Font':
                    try: r.style = r_data['style']
                    except: pass
                    
            word = text[s:e]
            r = para.add_run(word)
            r.style = "cite_tbl" if ("table" in word.lower() or "tbl" in word.lower()) else "cite_fig"
            last = e
            
        if last < len(text):
            r = para.add_run(text[last:])
            _set_run(r, size, bold=r_data['bold'], italic=r_data['italic'], color=r_data['color'], superscript=r_data['superscript'], underline=r_data['underline'], highlight=r_data['highlight'])
            if r_data['style'] and r_data['style'] != 'Default Paragraph Font':
                try: r.style = r_data['style']
                except: pass


# ─── citation scanner ─────────────────────────────────────────────────────────

def _add_runs_with_citations(para, text, size=Pt(11), is_bold=False):
    """Add text runs, auto-styling any Figure/Table citations found."""
    para.clear()
    pattern = (r"(?i)\b(?:(?:supplementary|supplementry|supplement|suppl\.?)\s+)?"
               r"(?:figure|fig\.?|table|tbl\.?|tab\.?)\s*"
               r"(?:[0-9]+|[ivxlcdm]+)[a-z]?\.?\b")
    last = 0
    for m in re.finditer(pattern, text):
        s, e = m.span()
        if s > last:                          # plain text before the citation
            r = para.add_run(text[last:s])
            _set_run(r, size, bold=is_bold)
        word = text[s:e]                      # the citation itself
        r = para.add_run(word)
        r.style = "cite_tbl" if ("table" in word.lower() or "tbl" in word.lower()) else "cite_fig"
        last = e
    if last < len(text):                      # any trailing plain text
        r = para.add_run(text[last:])
        _set_run(r, size, bold=is_bold)


# ─── apply_* functions ────────────────────────────────────────────────────────

def apply_title_style(para, text=None):
    if text:
        _clear_and_add(para, text, Pt(18), bold=True)
    _set_para(para, "Article_Title", WD_ALIGN_PARAGRAPH.CENTER)


def apply_front_matter_style(para, text, item_type):
    para.clear()

    # Special case: ONLINE needs two differently-styled runs
    if item_type == "ONLINE":
        _set_run(para.add_run("Online version at "), Pt(10))
        r2 = para.add_run("https://www.minervamedica.it")
        _set_run(r2, Pt(10), color=RGBColor(0, 0, 255), underline=True)
        _set_para(para, "COPYRIGHT", WD_ALIGN_PARAGRAPH.LEFT)
        return

    # All other types: one run, then style/align from table
    TYPES = {
        #  item_type          style_name                   size     bold   italic  highlight                    align
        "NOTES":         (None,                            Pt(10),  True,  True,   WD_COLOR_INDEX.YELLOW,       WD_ALIGN_PARAGRAPH.LEFT),
        "NOTE_TEXT":     (None,                            Pt(10),  False, False,  WD_COLOR_INDEX.YELLOW,       WD_ALIGN_PARAGRAPH.LEFT),
        "RUNNING_AUTHOR":("TESTATINA PRIMO AUTORE",        Pt(11),  False, False,  None,                        WD_ALIGN_PARAGRAPH.LEFT),
        "RUNNING_TITLE": ("TESTATINA TITOLO CORRENTE",     Pt(11),  False, False,  None,                        WD_ALIGN_PARAGRAPH.LEFT),
        "PUBLISHER":     ("COPYRIGHT",                     Pt(10),  False, False,  None,                        WD_ALIGN_PARAGRAPH.LEFT),
        "JOURNAL":       ("DOI",                           Pt(10),  False, False,  None,                        WD_ALIGN_PARAGRAPH.RIGHT),
        "DOI":           ("DOI",                           Pt(10),  False, False,  None,                        WD_ALIGN_PARAGRAPH.RIGHT),
        "ARTICLE_TYPE":  ("TIPO_ARTICOLO",                 Pt(12),  False, False,  None,                        WD_ALIGN_PARAGRAPH.CENTER),
    }
    style_name, size, bold, italic, highlight, align = TYPES.get(
        item_type, (None, Pt(10), False, False, None, WD_ALIGN_PARAGRAPH.LEFT)
    )
    run = para.add_run(text)
    _set_run(run, size, bold=bold, italic=italic, highlight=highlight)
    if style_name:
        para.style = style_name
    para.alignment = align


def apply_author_paragraph_style(para):
    _set_para(para, "Authors", WD_ALIGN_PARAGRAPH.LEFT)

def apply_author_firstname_style(run):   run.style = "au_fname"
def apply_author_lastname_style(run):    run.style = "au_surname"
def apply_author_superscript_style(run): run.style = "cite_fn"


def apply_affiliation_style(para, label=None, text=None):
    _set_para(para, "Affiliations", WD_ALIGN_PARAGRAPH.LEFT)
    if label is not None or text is not None:
        para.clear()
        if label:
            r = para.add_run(label)
            _set_run(r, Pt(12), superscript=True)
            para.add_run(" ")
        if text:
            _set_run(para.add_run(text), Pt(10))


def apply_corresponding_style(para, symbol=None, text=None):
    _set_para(para, "Correspondence", WD_ALIGN_PARAGRAPH.LEFT)
    if symbol is not None or text is not None:
        para.clear()
        if symbol:
            r = para.add_run(symbol)
            _set_run(r, Pt(12), superscript=True)
            para.add_run(" ")
        if text:
            _set_run(para.add_run(text), Pt(10))


def apply_abstract_title_style(para, text=None):
    if text:
        _clear_and_add(para, text, Pt(12), bold=True)
    _set_para(para, "Abstract_Head", WD_ALIGN_PARAGRAPH.LEFT)


def apply_abstract_text_style(para, keyword=None, text=None):
    if keyword or text:
        para.clear()
        if keyword: _set_run(para.add_run(keyword), Pt(11), bold=True)
        if text:    _set_run(para.add_run(text),    Pt(11))
    else:
        _fix_existing_runs(para, Pt(11))
    _set_para(para, "Abstract", WD_ALIGN_PARAGRAPH.JUSTIFY)


def apply_keywords_title_style(para, text=None):
    if text:
        _clear_and_add(para, text, Pt(11), bold=True)
    _set_para(para, "keywords-title", WD_ALIGN_PARAGRAPH.LEFT)


def apply_keywords_text_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Keywords", WD_ALIGN_PARAGRAPH.JUSTIFY)


def apply_body_style(para, text=None):
    if text: _add_runs_with_citations(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "paragraph", WD_ALIGN_PARAGRAPH.JUSTIFY)
    para.paragraph_format.first_line_indent = Inches(0.2)

def apply_post_head_style(para, text=None):
    if text: _add_runs_with_citations(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Paragraph_Post_Head", WD_ALIGN_PARAGRAPH.JUSTIFY)
    para.paragraph_format.first_line_indent = 0


def apply_dropcap_style(para, text=None):
    if text: _add_runs_with_citations(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Paragraph_DropCap_§", WD_ALIGN_PARAGRAPH.JUSTIFY)
    para.paragraph_format.first_line_indent = Inches(0.2)


def apply_head_style(para, level, text=None):
    if text:
        para.clear()
        r = para.add_run(text)
        _set_run(r, Pt(11), bold=(level in [1, 2]), italic=(level == 3))
    _set_para(para, f"Head{level}",
              WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT)


# The four "head + body" pairs below all follow the same pattern:
#   title → bold run   body → plain run (or fix existing)

def apply_ack_title_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11), bold=True)
    _set_para(para, "Acknowledgement_Head", WD_ALIGN_PARAGRAPH.LEFT)

def apply_ack_text_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Acknowledgement", WD_ALIGN_PARAGRAPH.JUSTIFY)

def apply_author_contrib_head_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11), bold=True)
    _set_para(para, "Author_Contrib_Head", WD_ALIGN_PARAGRAPH.LEFT)

def apply_author_contrib_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Author_Contrib", WD_ALIGN_PARAGRAPH.JUSTIFY)

def apply_competing_interests_head_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11), bold=True)
    _set_para(para, "Competing_Interests_Head", WD_ALIGN_PARAGRAPH.LEFT)

def apply_competing_interests_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11))
    else:    _fix_existing_runs(para, Pt(11))
    _set_para(para, "Competing_Interests", WD_ALIGN_PARAGRAPH.JUSTIFY)

def apply_reference_head_style(para, text=None):
    if text: _clear_and_add(para, text, Pt(11), bold=True)
    _set_para(para, "Reference_Head", WD_ALIGN_PARAGRAPH.LEFT)


def apply_reference_style(para, text=None, use_pubmed_api=False):
    from modules.reference_parser import parse_reference
    src = text or para.text
    if src.strip():
        chunks = parse_reference(src)

        pubmed_failed = False
        if use_pubmed_api:
            # Extract bib_article and first author to fetch
            bib_article = ""
            first_author = ""
            bib_year = ""
            for s_name, chunk in chunks:
                if s_name == "bib_article":
                    bib_article += chunk
                elif s_name == "bib_surname" and not first_author:
                    first_author = chunk
                elif s_name == "bib_year":
                    bib_year = chunk
            
            # Extract prefix (original numbering)
            prefix_chunks = []
            for s_name, chunk in chunks:
                prefix_chunks.append((s_name, chunk))
                if s_name == "bib_number":
                    break
            if not any(s == "bib_number" for s, c in prefix_chunks):
                prefix_chunks = []

            if bib_article.strip():
                from modules.pubmed_api import fetch_pubmed_citation_api
                query_text = f"{first_author} {bib_article} {bib_year}".strip()
                new_citation = fetch_pubmed_citation_api(query_text, verify_article=bib_article.strip())
                if new_citation:
                    # Prepend a dummy number so parse_reference successfully parses the NLM string
                    dummy_citation = "1. " + new_citation
                    new_chunks = parse_reference(dummy_citation)
                    
                    # Remove the dummy number chunk from the parsed results
                    if len(new_chunks) >= 2 and new_chunks[0][0] == "bib_number":
                        new_chunks = new_chunks[2:]
                    elif len(new_chunks) >= 1 and new_chunks[0][0] == "bib_number":
                        new_chunks = new_chunks[1:]
                        
                    if prefix_chunks:
                        if new_chunks and new_chunks[0][0] is None and new_chunks[0][1].isspace():
                            new_chunks = prefix_chunks + new_chunks
                        else:
                            new_chunks = prefix_chunks + [(None, " ")] + new_chunks
                            
                    # Inject [Internet] from original into the PubMed citation
                    import re
                    orig_journal = ""
                    for s_name, chunk_txt in chunks:
                        if s_name == "bib_journal":
                            orig_journal += chunk_txt
                            
                    internet_match = re.search(r'\[Internet\]', orig_journal, re.IGNORECASE)
                    
                    for i, (ns_name, nchunk_txt) in enumerate(new_chunks):
                        if ns_name == "bib_journal":
                            if internet_match:
                                parts = nchunk_txt.split('.', 1)
                                if len(parts) == 2:
                                    nchunk_txt = parts[0] + ' [Internet].' + parts[1]
                                else:
                                    nchunk_txt = nchunk_txt.replace(';', ' [Internet];')
                            
                            # Clean up double semicolons or double spaces
                            nchunk_txt = re.sub(r';+', ';', nchunk_txt)
                            nchunk_txt = re.sub(r'\s+', ' ', nchunk_txt)
                            new_chunks[i] = (ns_name, nchunk_txt)
                            
                        elif ns_name == "bib_year":
                            nchunk_txt = re.sub(r'\s+', ' ', nchunk_txt)
                            new_chunks[i] = (ns_name, nchunk_txt)
                            
                        # Ensure no chunk text has unwanted double spaces
                        elif ns_name is not None and isinstance(nchunk_txt, str):
                            new_chunks[i] = (ns_name, re.sub(r'\s+', ' ', nchunk_txt))
                            
                    # Remove any standalone double semicolons in None chunks
                    for i, (ns_name, nchunk_txt) in enumerate(new_chunks):
                        if ns_name is None and isinstance(nchunk_txt, str):
                            new_chunks[i] = (ns_name, nchunk_txt.replace(';;', ';').replace('  ', ' '))
                            

                    chunks = new_chunks
                else:
                    pubmed_failed = True

        para.clear()
        for style_name, chunk in chunks:
            if not chunk: continue
            r = para.add_run(chunk)
            if style_name: r.style = style_name
            else:          _set_run(r, Pt(11))
            
            from docx.enum.text import WD_COLOR_INDEX
            if style_name == "bib_surname":
                r.font.highlight_color = WD_COLOR_INDEX.BRIGHT_GREEN
            elif style_name == "bib_fname":
                r.font.highlight_color = WD_COLOR_INDEX.TURQUOISE
            
            if pubmed_failed and style_name == "bib_article":
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
                
    _set_para(para, "References", WD_ALIGN_PARAGRAPH.JUSTIFY)

# =========================================================
# HELPER STYLING FUNCTIONS
# =========================================================
import re

# def _add_runs_with_citations(para, text, base_font_size=Pt(11), is_bold=False):
#     pattern = r"(?i)\b(?:(?:supplementary|supplementry|supplement|suppl\.?)\s+)?(?:figure|fig\.?|table|tbl\.?|tab\.?)\s*(?:[0-9]+|[ivxlcdm]+)[a-z]?\.?\b"
#     last_end = 0
#     for match in re.finditer(pattern, text):
#         start, end = match.span()
#         if start > last_end:
#             run = para.add_run(text[last_end:start])
#             run.font.name = "Times New Roman"
#             run.font.size = base_font_size
#             if is_bold:
#                 run.bold = True
        
#         matched_str = text[start:end]
#         run_cite = para.add_run(matched_str)
#         if "table" in matched_str.lower() or "tbl" in matched_str.lower():
#             run_cite.style = "cite_tbl"
#         else:
#             run_cite.style = "cite_fig"
            
#         last_end = end
#     if last_end < len(text):
#         run = para.add_run(text[last_end:])
#         run.font.name = "Times New Roman"
#         run.font.size = base_font_size
#         if is_bold:
#             run.bold = True

# def apply_title_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(18)
#     para.style = "Article_Title"
#     para.alignment = WD_ALIGN_PARAGRAPH.CENTER

# def apply_front_matter_style(para, text, item_type):
#     para.clear()
    
#     if item_type == "ONLINE":
#         para.style = "COPYRIGHT"
#         run1 = para.add_run("Online version at ")
#         run1.font.name = "Times New Roman"
#         run1.font.size = Pt(10)
        
#         run2 = para.add_run("https://www.minervamedica.it")
#         run2.font.name = "Times New Roman"
#         run2.font.size = Pt(10)
#         run2.font.color.rgb = RGBColor(0, 0, 255)
#         run2.font.underline = True
        
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT
#         return

#     run = para.add_run(text)
#     run.font.name = "Times New Roman"
    
#     if item_type == "NOTES":
#         run.bold = True
#         run.italic = True
#         run.font.size = Pt(10)
#         run.font.highlight_color = WD_COLOR_INDEX.YELLOW
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
#     elif item_type == "NOTE_TEXT":
#         run.font.size = Pt(10)
#         run.font.highlight_color = WD_COLOR_INDEX.YELLOW
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
#     elif item_type == "RUNNING_AUTHOR":
#         para.style = "TESTATINA PRIMO AUTORE"
#         run.font.size = Pt(11)
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT

#     elif item_type == "RUNNING_TITLE":
#         para.style = "TESTATINA TITOLO CORRENTE"
#         run.font.size = Pt(11)
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
#     elif item_type == "PUBLISHER":
#         para.style = "COPYRIGHT"
#         run.font.size = Pt(10)
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
#     elif item_type in ["JOURNAL", "DOI"]:
#         para.style = "DOI"
#         run.font.size = Pt(10)
#         para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        
#     elif item_type == "ARTICLE_TYPE":
#         para.style = "TIPO_ARTICOLO"
#         run.font.size = Pt(12)
#         para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
#     else:
#         run.font.size = Pt(10)
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_author_paragraph_style(para):
#     para.style = "Authors"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_author_firstname_style(run):
#     run.style = "au_fname"

# def apply_author_lastname_style(run):
#     run.style = "au_surname"

# def apply_author_superscript_style(run):
#     run.style = "cite_fn"

# def apply_affiliation_style(para, label=None, text=None):
#     para.style = "Affiliations"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT
#     if label is not None or text is not None:
#         para.clear()
#         if label:
#             run_label = para.add_run(label)
#             run_label.font.name = "Times New Roman"
#             run_label.font.size = Pt(12)
#             run_label.font.superscript = True
#             para.add_run(" ")
#         if text:
#             run_text = para.add_run(text)
#             run_text.font.name = "Times New Roman"
#             run_text.font.size = Pt(10)

# def apply_corresponding_style(para, symbol=None, text=None):
#     para.style = "Correspondence"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT
#     if symbol is not None or text is not None:
#         para.clear()
#         if symbol:
#             run_symbol = para.add_run(symbol)
#             run_symbol.font.superscript = True
#             run_symbol.font.name = "Times New Roman"
#             run_symbol.font.size = Pt(12)
#             para.add_run(" ")
#         if text:
#             run_text = para.add_run(text)
#             run_text.font.name = "Times New Roman"
#             run_text.font.size = Pt(10)

# def apply_abstract_title_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(12)
#     para.style = "Abstract_Head"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_abstract_text_style(para, keyword=None, text=None):
#     if keyword or text:
#         para.clear()
#         if keyword:
#             run_kw = para.add_run(keyword)
#             run_kw.bold = True
#             run_kw.font.name = "Times New Roman"
#             run_kw.font.size = Pt(11)
#         if text:
#             run_text = para.add_run(text)
#             run_text.font.name = "Times New Roman"
#             run_text.font.size = Pt(11)
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Abstract"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# def apply_keywords_title_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     para.style = "keywords-title"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_keywords_text_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Keywords"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# def apply_body_style(para, text=None):
#     if text is not None:
#         para.clear()
#         _add_runs_with_citations(para, text, Pt(11))
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "paragraph"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
#     para.paragraph_format.first_line_indent = Inches(0.2)

# def apply_dropcap_style(para, text=None):
#     if text is not None:
#         para.clear()
#         _add_runs_with_citations(para, text, Pt(11))
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Paragraph_DropCap_§"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
#     para.paragraph_format.first_line_indent = Inches(0.2)

# def apply_head_style(para, level, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#         if level in [1, 2]:
#             run.bold = True
#         if level == 3:
#             run.italic = True
    
#     para.style = f"Head{level}"
    
#     if level == 1:
#         para.alignment = WD_ALIGN_PARAGRAPH.CENTER
#     else:
#         para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_ack_title_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     para.style = "Acknowledgement_Head"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_ack_text_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Acknowledgement"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# def apply_author_contrib_head_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     para.style = "Author_Contrib_Head"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_author_contrib_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Author_Contrib"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# def apply_competing_interests_head_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     para.style = "Competing_Interests_Head"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_competing_interests_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     else:
#         for run in para.runs:
#             run.font.name = "Times New Roman"
#             run.font.size = Pt(11)
#     para.style = "Competing_Interests"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# def apply_reference_head_style(para, text=None):
#     if text is not None:
#         para.clear()
#         run = para.add_run(text)
#         run.bold = True
#         run.font.name = "Times New Roman"
#         run.font.size = Pt(11)
#     para.style = "Reference_Head"
#     para.alignment = WD_ALIGN_PARAGRAPH.LEFT

# def apply_reference_style(para, text=None):
#     from modules.reference_parser import parse_reference
    
#     if text is not None:
#         para.clear()
#         chunks = parse_reference(text)
#         for style_name, chunk_text in chunks:
#             if not chunk_text:
#                 continue
#             run = para.add_run(chunk_text)
#             if style_name:
#                 run.style = style_name
#             else:
#                 run.font.name = "Times New Roman"
#                 run.font.size = Pt(11)
#     else:
#         # If we need to process the paragraph in place, we can extract the full text,
#         # clear it, and apply the parsed chunks, effectively discarding original runs
#         # since references typically shouldn't have arbitrary bold/italic formatting 
#         # unless it's handled by character styles.
#         full_text = para.text
#         if full_text.strip():
#             para.clear()
#             chunks = parse_reference(full_text)
#             for style_name, chunk_text in chunks:
#                 if not chunk_text:
#                     continue
#                 run = para.add_run(chunk_text)
#                 if style_name:
#                     run.style = style_name
#                 else:
#                     run.font.name = "Times New Roman"
#                     run.font.size = Pt(11)

#     para.style = "References"
#     para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
