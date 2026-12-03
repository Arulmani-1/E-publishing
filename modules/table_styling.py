import re
from docx.table import Table


# =========================================================
# REGEX
# =========================================================

TABLE_CAPTION_PATTERN = re.compile(
    r'^(?:'
    r'Table|TABLE|table|Tab\.?|Tbl\.?|'
    r'(?:Supplement(?:ary|ry)?|Suppl\.?)\s+(?:Table|Tab\.?|Tbl\.?)|'
    r'S\d+\s*Table|'
    r'Table\s*S\d+|'
    r'Appendix\s+Table|'
    r'Annex\s+Table'
    r')\s*-?\s*(?:[A-Z]?\d+|[IVXLC]+)?(?:[.:\-\–\—]|\s+|$)',
    re.IGNORECASE
)

FIGURE_CAPTION_PATTERN = re.compile(
    r'^(?:'
    r'Figure|FIGURE|figure|Fig\.?|'
    r'(?:Supplement(?:ary|ry)?|Suppl\.?)\s+(?:Figure|Fig\.?)|'
    r'S\d+\s*Figure|'
    r'Figure\s*S\d+|'
    r'Appendix\s+Figure|'
    r'Annex\s+Figure|'
    r'Graph|Image|Plate|Scheme|Chart'
    r')\s*-?\s*(?:[A-Z]?\d+|[IVXLC]+)?(?:[.:\-\–\—]|\s+|$)',
    re.IGNORECASE
)


# =========================================================
# HELPER
# =========================================================

def is_numeric_or_short(text):
    """
    Detect numeric/short centered content
    """
    text = text.strip()

    if not text:
        return False

    if len(text.split()) <= 3:
        return True

    return False


# =========================================================
# MAIN FUNCTION
# =========================================================

def apply_table_and_figure_styles(doc):

    # -----------------------------------------------------
    # PARAGRAPH LEVEL
    # -----------------------------------------------------

    for para in doc.paragraphs:

        text = para.text.strip()

        if not text:
            continue

        # ---------------------------------------------
        # SKIP ALREADY STYLED CORRESPONDENCE
        # ---------------------------------------------
        if para.style and para.style.name == "Correspondence":
            continue

        # ---------------------------------------------
        # TABLE CAPTION
        # ---------------------------------------------
        if TABLE_CAPTION_PATTERN.match(text):

            try:
                para.style = "Table_Title"
                print(f"[TABLE CAPTION] {text}")
            except Exception as e:
                print(f"Table_Title style error: {e}")

            continue

        # ---------------------------------------------
        # FIGURE CAPTION
        # ---------------------------------------------
        if FIGURE_CAPTION_PATTERN.match(text):

            try:
                para.style = "Fig_Caption"
                print(f"[FIGURE CAPTION] {text}")
            except Exception as e:
                print(f"Fig_Caption style error: {e}")

            continue

        # ---------------------------------------------
        # TABLE FOOTNOTE
        # ---------------------------------------------
        if (
            text.startswith("*")
            or text.startswith("†")
            or text.startswith("‡")
            or text.lower().startswith("note")
            or text.lower().startswith("data are")
            or text.lower().startswith("abbreviations")
        ):

            try:
                para.style = "Table_Footnote"
                print(f"[TABLE FOOTNOTE] {text[:50]}")
            except Exception as e:
                print(f"Table_Footnote style error: {e}")

    # -----------------------------------------------------
    # TABLE LEVEL
    # -----------------------------------------------------

    for table in doc.tables:

        rows = table.rows

        if not rows:
            continue

        start_idx = 0
        
        # =================================================
        # CAPTION ROW CHECK
        # =================================================
        first_row = rows[0]
        is_caption_row = False
        
        for cell in first_row.cells:
            for para in cell.paragraphs:
                if TABLE_CAPTION_PATTERN.match(para.text.strip()):
                    is_caption_row = True
                    break
            if is_caption_row:
                break
                
        if is_caption_row:
            for cell in first_row.cells:
                for para in cell.paragraphs:
                    if para.text.strip():
                        para.style = "Table_Title"
            start_idx = 1

        if start_idx >= len(rows):
            continue

        # =================================================
        # HEADER ROW
        # =================================================

        header_row = rows[start_idx]

        for cell in header_row.cells:

            for para in cell.paragraphs:

                text = para.text.strip()

                if not text:
                    continue

                try:
                    if is_numeric_or_short(text):
                        para.style = "TABLE_HEAD_CENTERED"
                    else:
                        para.style = "Table_Head"
                except Exception as e:
                    print(f"Header style error: {e}")

        # =================================================
        # BODY ROWS
        # =================================================

        for row in rows[start_idx+1:]:

            for cell in row.cells:

                for para in cell.paragraphs:

                    text = para.text.strip()

                    if not text:
                        continue

                    try:
                        lower_text = text.lower()
                        # ---------------------------------
                        # FOOTNOTE DETECTION
                        # ---------------------------------
                        if (
                            text.startswith("*")
                            or text.startswith("†")
                            or text.startswith("‡")
                            or lower_text.startswith("note")
                            or lower_text.startswith("data are")
                            or lower_text.startswith("abbreviations")
                            or lower_text.startswith("sd =")
                            or (len(text) > 1 and text[1] == " " and text[0].islower()) # Matches "a n = 6 per group"
                            or (len(text) > 0 and text[0] in 'abcdefghijklmnopqrstuvwxyz*' and len(text.split()) > 4 and (not is_numeric_or_short(text)))
                        ):
                            para.style = "Table_Footnote"

                        # ---------------------------------
                        # CENTERED BODY
                        # ---------------------------------
                        elif is_numeric_or_short(text):
                            para.style = "TABLE_BODY_CENTERED"

                        # ---------------------------------
                        # NORMAL BODY
                        # ---------------------------------
                        else:
                            para.style = "Table_Body"

                    except Exception as e:
                        print(f"Body style error: {e}")
