import re

def clean_text(text):
    if not text:
        return ""
    # remove tabs
    text = text.replace("\t", " ")
    # remove multiple spaces
    text = re.sub(r"\s+", " ", text)
    # remove strange unicode spaces
    text = text.replace("\xa0", " ")
    return text.strip()

def cleanup_document_text(doc):
    """
    Cleans up tabs, multiple spaces, newlines, and unicode spaces in all paragraphs and tables,
    and removes entirely empty paragraphs, WITHOUT destroying run-level formatting.
    """
    # 1. Clean up body paragraphs
    for para in list(doc.paragraphs):
        if not para.text.strip():
            p = para._element
            p.getparent().remove(p)
            para._p = para._element = None
            continue
            
        _clean_runs(para)
        
    # 2. Clean up table paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in list(cell.paragraphs):
                    if not para.text.strip() and len(cell.paragraphs) > 1:
                        # only remove empty paras if it's not the ONLY para in the cell
                        p = para._element
                        p.getparent().remove(p)
                        para._p = para._element = None
                        continue
                        
                    _clean_runs(para)

def _clean_runs(para):
    for run in para.runs:
        if not run.text:
            continue
        if "\t" in run.text:
            run.text = run.text.replace("\t", " ")
        if "\xa0" in run.text:
            run.text = run.text.replace("\xa0", " ")
        if "\n" in run.text:
            run.text = run.text.replace("\n", " ")
        if "  " in run.text:
            run.text = re.sub(r" +", " ", run.text)
            
    runs = [r for r in para.runs if r.text]
    if runs:
        runs[0].text = runs[0].text.lstrip()
        runs[-1].text = runs[-1].text.rstrip()
