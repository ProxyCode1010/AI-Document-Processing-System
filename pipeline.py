# # pipeline.py - Using FREE Groq API instead of OpenAI
# from langchain_groq import ChatGroq
# from langchain_core.prompts import PromptTemplate
# from langchain_core.output_parsers import StrOutputParser
# import os
# from dotenv import load_dotenv
# from utils import clean_text

# load_dotenv()

# # -------------------------------------------------------
# # STEP 1: Initialize FREE Groq LLM
# # -------------------------------------------------------
# def get_llm():
#     return ChatGroq(
#         api_key=os.getenv("GROQ_API_KEY"),
#         model="llama-3.3-70b-versatile",  # Free model
#         temperature=0.3
#     )

# # -------------------------------------------------------
# # STEP 2: Prompt Templates
# # -------------------------------------------------------
# SUMMARY_PROMPT = PromptTemplate(
#     input_variables=["document"],
#     template="""
#     You are an AI assistant that helps process business documents.
#     Read the following document carefully and provide:
#     1. A concise summary (3-4 sentences)
#     2. Key entities mentioned (people, organizations, dates, amounts)
#     3. Document category (Invoice / Report / Email / Contract / Other)
#     4. Action items or important points (bullet list)
#     Document:
#     {document}
#     Respond in clean, structured format.
#     """
# )

# EXTRACTION_PROMPT = PromptTemplate(
#     input_variables=["document"],
#     template="""
#     You are a data extraction AI. Extract the following fields from the document below.
#     If a field is not found, write "Not Found".
#     Fields to extract:
#     - Name / Person
#     - Organization / Company
#     - Date
#     - Amount / Value
#     - Location
#     - Contact (email/phone)
#     - Purpose / Subject
#     Document:
#     {document}
#     Return ONLY the extracted fields in this exact format:
#     Name: ...
#     Organization: ...
#     Date: ...
#     Amount: ...
#     Location: ...
#     Contact: ...
#     Purpose: ...
#     """
# )

# CLASSIFICATION_PROMPT = PromptTemplate(
#     input_variables=["document"],
#     template="""
#     Classify the following document into exactly ONE of these categories:
#     - Invoice
#     - Business Report
#     - Email
#     - Legal Contract
#     - Resume
#     - News Article
#     - Medical Record
#     - Other
#     Also give a confidence score from 0 to 100.
#     Document:
#     {document}
#     Respond in this format only:
#     Category: ...
#     Confidence: ...%
#     Reason: (one line explanation)
#     """
# )

# # -------------------------------------------------------
# # STEP 3: Build Chain
# # -------------------------------------------------------
# def build_chain(prompt_template):
#     llm = get_llm()
#     parser = StrOutputParser()
#     return prompt_template | llm | parser

# # -------------------------------------------------------
# # STEP 4: Main Processing Functions
# # -------------------------------------------------------
# def summarize_document(raw_text: str) -> str:
#     cleaned = clean_text(raw_text)
#     chain = build_chain(SUMMARY_PROMPT)
#     return chain.invoke({"document": cleaned})

# def extract_information(raw_text: str) -> str:
#     cleaned = clean_text(raw_text)
#     chain = build_chain(EXTRACTION_PROMPT)
#     return chain.invoke({"document": cleaned})

# def classify_document(raw_text: str) -> str:
#     cleaned = clean_text(raw_text)
#     chain = build_chain(CLASSIFICATION_PROMPT)
#     return chain.invoke({"document": cleaned})

# def full_pipeline(raw_text: str) -> dict:
#     cleaned = clean_text(raw_text)
#     print("🔄 Running classification...")
#     classification = classify_document(cleaned)
#     print("🔄 Running extraction...")
#     extraction = extract_information(cleaned)
#     print("🔄 Running summarization...")
#     summary = summarize_document(cleaned)
#     return {
#         "classification": classification,
#         "extraction": extraction,
#         "summary": summary
#     }






# pipeline.py
from langchain_groq import ChatGroq
from langchain_core.prompts import PromptTemplate
from langchain_core.output_parsers import StrOutputParser
import os
from dotenv import load_dotenv

load_dotenv()

def get_llm():
    return ChatGroq(
        api_key=os.getenv("GROQ_API_KEY"),
        model="llama-3.3-70b-versatile",
        temperature=0.3
    )

def build_chain(prompt_template):
    return prompt_template | get_llm() | StrOutputParser()

def _clean(text: str) -> str:
    try:
        from utils import clean_text
        return clean_text(text)
    except ImportError:
        return " ".join(text.split())

# ── Classify ──────────────────────────────────────────────────────────────────
CLASSIFICATION_PROMPT = PromptTemplate(
    input_variables=["document"],
    template="""Classify the following document into exactly ONE category:
- Invoice
- Business Email
- Business Report
- Legal Contract
- Resume
- News Article
- Medical Record
- Other

Document:
{document}

Respond ONLY in this format:
Category: ...
Confidence: ...%
Reason: (one line)
"""
)

# ── Invoice extraction — field names MUST match analytics.py _parse() keys ────
INVOICE_EXTRACTION_PROMPT = PromptTemplate(
    input_variables=["document"],
    template="""You are a financial document extraction AI. Extract every field below from this invoice.
Write "Not Found" if absent. Do NOT add extra fields.

Document:
{document}

Respond ONLY in this exact format (field name: value), one per line:
Invoice Number: ...
Invoice Date: ...
Due Date: ...
Seller Name: ...
Seller Address: ...
Seller GSTIN: ...
Buyer Name: ...
Buyer Address: ...
Buyer GSTIN: ...
Item Description: ...
Quantity: ...
Unit Price: ...
Subtotal: ...
GST / Tax Rate: ...
GST / Tax Amount: ...
Total Amount Due: ...
Payment Method: ...
Bank Details / UPI: ...
"""
)

# ── Email extraction ──────────────────────────────────────────────────────────
EMAIL_EXTRACTION_PROMPT = PromptTemplate(
    input_variables=["document"],
    template="""You are an email extraction AI. Extract every field below from this business email.
Write "Not Found" if absent.

Document:
{document}

Respond ONLY in this exact format, one per line:
From: ...
To: ...
CC: ...
Date Sent: ...
Subject: ...
Priority: ...
Key People: ...
Organization: ...
Action Required: ...
Deadline: ...
Attachments: ...
Email Summary: ...
"""
)

# ── Report extraction ─────────────────────────────────────────────────────────
REPORT_EXTRACTION_PROMPT = PromptTemplate(
    input_variables=["document"],
    template="""You are a business intelligence extraction AI. Extract every field below from this report.
Write "Not Found" if absent.

Document:
{document}

Respond ONLY in this exact format, one per line:
Report Title: ...
Company: ...
Report Period: ...
Prepared By: ...
Date: ...
Revenue: ...
Profit / Loss: ...
Growth Rate: ...
Key KPIs: ...
Top Segment: ...
Risks: ...
Recommendations: ...
Conclusion: ...
"""
)

SUMMARY_PROMPT = PromptTemplate(
    input_variables=["document"],
    template="""Summarize the following document in 3-4 clear sentences. Then list 2-3 key action items.

Document:
{document}

Respond in plain text without markdown bold markers.
"""
)

# ── Routing ───────────────────────────────────────────────────────────────────
def _extraction_prompt(category: str) -> PromptTemplate:
    c = category.lower()
    if "invoice" in c:  return INVOICE_EXTRACTION_PROMPT
    if "email"   in c:  return EMAIL_EXTRACTION_PROMPT
    if "report"  in c:  return REPORT_EXTRACTION_PROMPT
    return None  # no extraction for other types

# ── Public API ────────────────────────────────────────────────────────────────
def classify_document(raw_text: str) -> str:
    return build_chain(CLASSIFICATION_PROMPT).invoke({"document": _clean(raw_text)})

def extract_information(raw_text: str, category: str = "") -> str:
    prompt = _extraction_prompt(category)
    if prompt is None:
        return "Extraction not supported for this document type."
    return build_chain(prompt).invoke({"document": _clean(raw_text)})

def summarize_document(raw_text: str) -> str:
    return build_chain(SUMMARY_PROMPT).invoke({"document": _clean(raw_text)})

def full_pipeline(raw_text: str) -> dict:
    cleaned        = _clean(raw_text)
    classification = classify_document(cleaned)

    category = ""
    for line in classification.splitlines():
        if line.strip().lower().startswith("category:"):
            category = line.split(":", 1)[1].strip()
            break

    extraction = extract_information(cleaned, category)
    summary    = summarize_document(cleaned)

    return {
        "classification": classification,
        "category":       category,
        "extraction":     extraction,
        "summary":        summary,
    }

def save_results_to_excel(raw_text: str, results: dict) -> dict:
    from analytics import save_document_result
    return save_document_result(raw_text, results)

