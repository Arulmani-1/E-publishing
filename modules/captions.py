import re

# ---------------------------------------------------------
# TABLE CAPTION DETECTION
# ---------------------------------------------------------

TABLE_PATTERN = re.compile(
    r'^(?:'
    r'Table|TABLE|table|'
    r'Tab\.?|Tbl\.?|'
    r'Supplementary\s+Table|'
    r'S\d+\s*Table|'
    r'Table\s*S\d+|'
    r'Appendix\s+Table|'
    r'Annex\s+Table'
    r')'
    r'\s*-?\s*'
    r'(?:[A-Z]?\d+|[IVXLC]+)?'
    r'[.:]?',
    re.IGNORECASE
)


# ---------------------------------------------------------
# FIGURE CAPTION DETECTION
# ---------------------------------------------------------

FIGURE_PATTERN = re.compile(
    r'^(?:'
    r'Figure|FIGURE|figure|'
    r'Fig\.?|'
    r'Supplementary\s+Figure|'
    r'Supplementary\s+Fig\.?|'
    r'S\d+\s*Figure|'
    r'Figure\s*S\d+|'
    r'Appendix\s+Figure|'
    r'Annex\s+Figure|'
    r'Graph|Image|Plate|Scheme|Chart'
    r')'
    r'\s*-?\s*'
    r'(?:[A-Z]?\d+|[IVXLC]+)?'
    r'[.:]?',
    re.IGNORECASE
)


# ---------------------------------------------------------
# MAIN FUNCTION
# ---------------------------------------------------------

def apply_table_figure_caption_styles(doc):
    """
    Apply:
        - Table_Title style for table captions
        - Fig_Caption style for figure captions
    """

    for para in doc.paragraphs:

        text = para.text.strip()

        if not text:
            continue

        # ---------------------------------------------
        # TABLE CAPTION
        # ---------------------------------------------
        if TABLE_PATTERN.match(text):

            try:
                para.style = "Table_Title"
                print(f"[TABLE CAPTION] {text}")

            except Exception as e:
                print(f"Failed Table_Title style: {e}")

            continue

        # ---------------------------------------------
        # FIGURE CAPTION
        # ---------------------------------------------
        if FIGURE_PATTERN.match(text):

            try:
                para.style = "Fig_Caption"
                print(f"[FIGURE CAPTION] {text}")

            except Exception as e:
                print(f"Failed Fig_Caption style: {e}")

            continue
