import time
from urllib.parse import quote_plus
from playwright.sync_api import sync_playwright, Page, TimeoutError

def fetch_pubmed_citation(page: Page, query_text: str) -> str | None:
    """
    1. Navigate to PubMed directly with query_text
    2. Click the first result (if on search page)
    3. Click Cite button
    4. Extract citation text
    """
    print(f"    Searching PubMed for: {query_text[:80]} ...")

    # 1. Direct PubMed search
    encoded_query = quote_plus(query_text)
    page.goto(f"https://pubmed.ncbi.nlm.nih.gov/?term={encoded_query}")
    
    # 2. Check if we are on a results page or the article page directly
    try:
        # Wait for either the search results list or the cite button (increased timeout for Cloudflare checks)
        page.wait_for_selector(".docsum-title, button.cite-button, button[data-ga-action='open_cite_modal']", timeout=30000)
        
        # If there are search results, click the first one
        first_result = page.locator(".docsum-title").first
        if first_result.count() > 0:
            first_result.click()
            page.wait_for_load_state("domcontentloaded", timeout=30000)
    except TimeoutError:
        print("    Failed: Could not load results or article page on PubMed (Timeout waiting for security check).")
        return None
    except Exception as e:
        print(f"    Failed: Error navigating PubMed results: {e}")
        return None

    # 3. Click Cite button
    try:
        cite_btn = page.locator("button.cite-button, button[data-ga-action='open_cite_modal'], button:has-text('Cite')").first
        cite_btn.wait_for(state="visible", timeout=30000)
        cite_btn.click()
    except TimeoutError:
        print("    Failed: Cite button not found on the article page.")
        return None

    # 4. Read citation text directly from the dialog/textarea
    try:
        time.sleep(1) # Give it a moment to render the dialog
        citation_locator = page.locator("#citation-text, div.citation-text").first
        if citation_locator.count() == 0:
            citation_locator = page.locator("textarea, div[role='dialog'] div:has-text('doi:')").first
            
        if citation_locator.count() > 0:
            citation = citation_locator.evaluate("el => el.value || el.innerText")
            if citation:
                import re
                citation = citation.strip()
                citation = citation.split('\nCopy\n')[0].split('\nDownload')[0].strip()
                
                # Format the DOI and PMID into links
                doi_match = re.search(r'doi:\s*(\S+)', citation, re.IGNORECASE)
                pmid_match = re.search(r'PMID:\s*(\d+)', citation, re.IGNORECASE)
                
                doi_val = None
                pmid_val = None
                
                if pmid_match:
                    pmid_val = pmid_match.group(1)
                if doi_match:
                    doi_val = doi_match.group(1)
                    if doi_val.endswith('.'):
                        doi_val = doi_val[:-1]
                        
                # Truncate anything starting from doi:, PMID:, PMCID:, or Epub
                match = re.search(r'\s+(doi:|PMID:|PMCID:|Epub\s)', citation, re.IGNORECASE)
                if match:
                    new_citation = citation[:match.start()].strip()
                else:
                    new_citation = citation.strip()
                
                links = []
                if pmid_val:
                    links.append(f'https://www.ncbi.nlm.nih.gov/entrez/query.fcgi?cmd=Retrieve&db=PubMed&list_uids={pmid_val}&dopt=Abstract')
                if doi_val:
                    if not doi_val.startswith("http"):
                        links.append(f"https://doi.org/{doi_val}")
                    else:
                        links.append(doi_val)
                        
                if links:
                    citation = new_citation + " " + " ".join(links)
                
                print(f"    Success: Citation retrieved ({len(citation)} chars)")
                return citation
        
        print("    Failed: Could not read citation from dialog.")
        return None
    except Exception as e:
        print(f"    Failed: Error extracting citation: {e}")
        return None
