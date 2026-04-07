import re
from utils.text import normalize

def extract_ruta_juridica(pdf_path: str) -> str:
    """
    Read DTJ PDF and classify the ruta juridica by searching for the 
    specific 'ruta a aplicar' sentence.
    """
    try:
        import pdfplumber
        text = ""
        with pdfplumber.open(pdf_path) as pdf:
            # Page limit to speed up processing
            for page in pdf.pages[:10]: 
                t = page.extract_text()
                if t:
                    text += t + "\n"
        
        if not text.strip():
            return ""
        
        text_norm = normalize(text)
        
        # 1. Search for the EXPLICIT conclusion sentence typically in section 5.9
        import re
        conclusion_match = re.search(r"ruta a aplicar.*?es:\s*([A-Z\s,]+)", text_norm, re.IGNORECASE)
        
        if conclusion_match:
            conclusion = conclusion_match.group(1).strip()
            if "baldio" in conclusion or "adjudicacion" in conclusion:
                return "Ruta Administrativa - Baldíos"
            if "formalizar" in conclusion or "902" in conclusion or "administrativa" in conclusion:
                return "Ruta Administrativa"
            if "notarial" in conclusion or "compraventa" in conclusion:
                return "Trámite Notarial de Compraventa Parcial"
        
        # 2. FALLBACK: Highly specific patterns only
        specific_notarial = [
            "tramite notarial de compraventa parcial",
        ]
        
        if any(p in text_norm for p in specific_notarial):
            return "Trámite Notarial de Compraventa Parcial"
        
        return ""
    except Exception as e:
        print(f"[PDF] Error reading {pdf_path}: {e}")
        return ""

def extract_case_id_predio(pdf_path: str) -> str:
    """
    Extract the Case ID (UUID) from the top area of the PDF.
    Example: 'CASE ID PREDIO | add940d8-af9d-43bc-85f3-3b5c7ab87f0b'
    """
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            # Case ID is always on page 1
            text = pdf.pages[0].extract_text()
            if text:
                # Flexible regex for various layouts
                match = re.search(r"CASE ID PREDIO[:\|\s]+([a-f0-9-]{30,})", text, re.IGNORECASE)
                if match:
                    cid = match.group(1).strip()
                    print(f"[DEBUG PDF] Extracted Case ID: {cid} from {pdf_path}")
                    return cid
    except Exception as e:
        print(f"[PDF] Error extracting Case ID from {pdf_path}: {e}")
    return ""
