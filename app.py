# # app.py
# import streamlit as st
# from pipeline import summarize_document, extract_information, classify_document, full_pipeline

# st.set_page_config(
#     page_title="Azure AI Document Processor",
#     page_icon="🤖",
#     layout="wide"
# )

# st.title("🤖 AI Document Processing System")
# st.markdown("""
# > **Project** — Built using LangChain + GROQ  
# > Automates manual document processing using Generative AI workflows
# """)

# st.divider()

# # Sidebar
# st.sidebar.title("⚙️ Settings")
# mode = st.sidebar.radio(
#     "Select Processing Mode:",
#     ["🔁 Full Pipeline", "📋 Summarize Only", "🔍 Extract Info Only", "🏷️ Classify Only"]
# )

# # Sample documents
# sample_docs = {
#     "Select a sample...": "",
#     "📧 Business Email": """
#     From: rajesh.kumar@techcorp.com
#     To: priya.sharma@techcorp.com
#     Date: March 15, 2025
#     Subject: Q1 Budget Approval Required
#     ...
#     """,
#     "📄 Business Report": """
#     QUARTERLY PERFORMANCE REPORT — Q3 2024
#     TechVentures India Pvt. Ltd.
#     ...
#     """,
#     "📑 Invoice": """
#     INVOICE
#     Invoice Number: INV-2024-00892
#     ...
#     """
# }

# # Main layout
# col1, col2 = st.columns([1, 1])

# with col1:
#     st.subheader("📥 Input Document")
#     selected_sample = st.selectbox("Load a sample document:", list(sample_docs.keys()))
#     default_text = sample_docs[selected_sample]
#     user_input = st.text_area(
#         "Or paste your own document here:",
#         value=default_text,
#         height=300,
#         placeholder="Paste any document — email, report, invoice, contract..."
#     )
#     process_btn = st.button("🚀 Process Document", type="primary", use_container_width=True)

# with col2:
#     st.subheader("📤 AI Analysis Results")
#     if process_btn:
#         if not user_input.strip():
#             st.warning("⚠️ Please enter a document to process.")
#         else:
#             with st.spinner("🔄 AI pipeline running..."):
#                 try:
#                     if mode == "🔁 Full Pipeline":
#                         results = full_pipeline(user_input)
#                         st.success("✅ Full Pipeline Complete!")
#                         st.markdown("### 🏷️ Classification")
#                         st.info(results["classification"])
#                         st.markdown("### 🔍 Extraction")
#                         st.info(results["extraction"])
#                         st.markdown("### 📋 Summary")
#                         st.info(results["summary"])
#                     elif mode == "📋 Summarize Only":
#                         result = summarize_document(user_input)
#                         st.success("✅ Done!")
#                         st.info(result)
#                     elif mode == "🔍 Extract Info Only":
#                         result = extract_information(user_input)
#                         st.success("✅ Done!")
#                         st.info(result)
#                     elif mode == "🏷️ Classify Only":
#                         result = classify_document(user_input)
#                         st.success("✅ Done!")
#                         st.info(result)
#                 except Exception as e:
#                     st.error(f"❌ Error: {str(e)}")







# app.py
import os
import streamlit as st
from pipeline import (
    summarize_document, extract_information,
    classify_document, full_pipeline, save_results_to_excel
)
from analytics import (
    load_invoice_log, load_email_log, load_report_log,
    INVOICE_FILE, EMAIL_FILE, REPORT_FILE,
    INVOICE_COLS, EMAIL_COLS, REPORT_COLS
)
from pdf_utils import extract_text_from_pdf, pdf_page_count
import pandas as pd

st.set_page_config(page_title="AI Document Processor", page_icon="🤖", layout="wide")

st.title("🤖 AI Document Processing System")
st.markdown("""
> **LangChain + GROQ** — Type-specific extraction with **separate Excel files** per document type  
> 📑 Invoices include GST & GSTIN &nbsp;|&nbsp; 📧 Emails include sender/action/deadline &nbsp;|&nbsp; 📄 Reports include KPIs/revenue/risks
""")
st.divider()

# ── Sidebar ───────────────────────────────────────────────────────────────────
st.sidebar.title("⚙️ Settings")
mode = st.sidebar.radio(
    "Processing Mode:",
    ["🔁 Full Pipeline", "📋 Summarize Only", "🔍 Extract Info Only", "🏷️ Classify Only"]
)
st.sidebar.divider()
st.sidebar.markdown("**Separate Excel files:**")
st.sidebar.markdown("📑 `invoices_log.xlsx`\n\n📧 `emails_log.xlsx`\n\n📄 `reports_log.xlsx`")

# ── Sample docs ───────────────────────────────────────────────────────────────
sample_docs = {
    "Select a sample...": "",
    "📑 Invoice (with GST)": (
        "TAX INVOICE\n"
        "Invoice Number: INV-2024-00892\n"
        "Invoice Date: 01-Oct-2024\n"
        "Due Date: 31-Oct-2024\n\n"
        "Seller: TechCorp Pvt. Ltd.\n"
        "Address: 12 MG Road, Bengaluru - 560001\n"
        "GSTIN: 29ABCDE1234F1Z5\n\n"
        "Buyer: Acme Solutions Ltd.\n"
        "Address: 5 Nariman Point, Mumbai - 400021\n"
        "GSTIN: 27FGHIJ5678K2Z3\n\n"
        "Item: Web Development Services Phase 2\n"
        "Quantity: 1    Unit Price: Rs 38,136\n"
        "Subtotal: Rs 38,136\n"
        "GST Rate: 18%\n"
        "GST Amount: Rs 6,864\n"
        "Total Amount Due: Rs 45,000\n\n"
        "Payment: NEFT\n"
        "Bank: HDFC Bank, A/C 00112233445566, IFSC: HDFC0001234"
    ),
    "📧 Business Email": (
        "From: rajesh.kumar@techcorp.com\n"
        "To: priya.sharma@techcorp.com\n"
        "CC: cfo@techcorp.com\n"
        "Date: March 15, 2025, 10:30 AM\n"
        "Subject: Q1 Budget Approval Required — URGENT\n\n"
        "Hi Priya,\n\n"
        "Please review and approve the Q1 budget of Rs 12,00,000 by EOD Friday, March 18.\n"
        "CFO needs signed document before board meeting Monday.\n"
        "Attached: detailed budget breakdown.\n\n"
        "Regards, Rajesh Kumar, Finance Manager"
    ),
    "📄 Business Report": (
        "QUARTERLY PERFORMANCE REPORT — Q3 2024\n"
        "TechVentures India Pvt. Ltd.\n"
        "Prepared by: Strategy Team | Date: October 10, 2024\n\n"
        "Revenue: Rs 4.2 Cr (up 18% YoY)\n"
        "Net Profit: Rs 63 Lakhs (margin 15%)\n"
        "Top Segment: SaaS Products (42% of revenue)\n"
        "Key KPIs: CAC down 12%, NPS 72, Churn 4.2%\n\n"
        "Risks: INR depreciation, supply-chain delays\n"
        "Recommendations: Expand SaaS internationally, reduce hardware dependency\n"
        "Conclusion: Strong quarter driven by SaaS growth."
    ),
}

# ── Session state ─────────────────────────────────────────────────────────────
for k in ("last_results", "last_input"):
    if k not in st.session_state:
        st.session_state[k] = None

# ── Tabs ──────────────────────────────────────────────────────────────────────
tab_process, tab_analytics = st.tabs(["🧠 Process Document", "📊 Day-wise Analytics"])

# ═════════════════════════════════════════════════════════════════════════════
# TAB 1 — Process
# ═════════════════════════════════════════════════════════════════════════════
with tab_process:
    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📥 Input Document")
        input_method = st.radio("Input method:", ["✍️ Paste / Type Text", "📄 Upload PDF"], horizontal=True)
        user_input = ""

        if input_method == "✍️ Paste / Type Text":
            sel = st.selectbox("Load sample:", list(sample_docs.keys()))
            user_input = st.text_area(
                "Or paste your own document:",
                value=sample_docs[sel], height=340,
                placeholder="Paste invoice, email, report, contract..."
            )
        else:
            pdf_file = st.file_uploader("Upload PDF", type=["pdf"])
            if pdf_file:
                pdf_bytes = pdf_file.read()
                try:
                    pages = pdf_page_count(pdf_bytes)
                    st.info(f"**{pdf_file.name}** — {pages} page(s)")
                    with st.spinner("Extracting text..."):
                        user_input = extract_text_from_pdf(pdf_bytes)
                    st.success(f"Extracted {len(user_input):,} characters")
                    with st.expander("👁️ Preview"):
                        st.text(user_input[:2000] + ("…" if len(user_input) > 2000 else ""))
                except ValueError as e:
                    st.error(f"❌ {e}")
                except Exception as e:
                    st.error(f"❌ {e}")

        st.button("🚀 Process Document", type="primary",
                  use_container_width=True, key="process_btn",
                  disabled=not user_input.strip())

    with col2:
        st.subheader("📤 AI Analysis Results")

        if st.session_state.get("process_btn") and user_input.strip():
            with st.spinner("🔄 Running AI pipeline..."):
                try:
                    if mode == "🔁 Full Pipeline":
                        results = full_pipeline(user_input)
                        st.session_state["last_results"] = results
                        st.session_state["last_input"]   = user_input
                        cat = results.get("category", "Unknown")
                        st.success(f"✅ Complete — detected: **{cat}**")
                        st.markdown("### 🏷️ Classification")
                        st.info(results["classification"])
                        st.markdown(f"### 🔍 {cat} Extraction")
                        st.info(results["extraction"])
                        st.markdown("### 📋 Summary")
                        st.info(results["summary"])

                    elif mode == "📋 Summarize Only":
                        result = summarize_document(user_input)
                        st.session_state["last_results"] = {"summary": result}
                        st.session_state["last_input"]   = user_input
                        st.success("✅ Done!")
                        st.info(result)

                    elif mode == "🔍 Extract Info Only":
                        cls = classify_document(user_input)
                        cat = ""
                        for line in cls.splitlines():
                            if line.strip().lower().startswith("category:"):
                                cat = line.split(":", 1)[1].strip(); break
                        result = extract_information(user_input, cat)
                        st.session_state["last_results"] = {
                            "extraction": result, "classification": cls, "category": cat
                        }
                        st.session_state["last_input"] = user_input
                        st.success(f"✅ Extracted as **{cat}**")
                        st.info(result)

                    elif mode == "🏷️ Classify Only":
                        result = classify_document(user_input)
                        st.session_state["last_results"] = {"classification": result}
                        st.session_state["last_input"]   = user_input
                        st.success("✅ Done!")
                        st.info(result)

                except Exception as e:
                    st.error(f"❌ {e}")

        # ── Save + Download section ───────────────────────────────────────────
        if st.session_state.get("last_results"):
            st.divider()
            save_col, dl_col = st.columns(2)

            with save_col:
                if st.button("💾 Save to Excel", use_container_width=True):
                    with st.spinner("Saving..."):
                        try:
                            info = save_results_to_excel(
                                st.session_state["last_input"],
                                st.session_state["last_results"]
                            )
                            if info["filepath"]:
                                st.success(f"✅ Saved to `{info['filepath']}`")
                            else:
                                st.warning("Document type not supported for saving (Invoice / Email / Report only).")
                        except Exception as e:
                            st.error(f"❌ {e}")

            with dl_col:
                # Determine which file to offer for download
                results = st.session_state["last_results"]
                cat = results.get("category", "")
                if "invoice" in cat.lower() and os.path.exists(INVOICE_FILE):
                    fname, fpath = "invoices_log.xlsx", INVOICE_FILE
                elif "email" in cat.lower() and os.path.exists(EMAIL_FILE):
                    fname, fpath = "emails_log.xlsx", EMAIL_FILE
                elif "report" in cat.lower() and os.path.exists(REPORT_FILE):
                    fname, fpath = "reports_log.xlsx", REPORT_FILE
                else:
                    fname, fpath = None, None

                if fpath:
                    with open(fpath, "rb") as fh:
                        st.download_button(
                            label=f"⬇️ Download {fname}",
                            data=fh.read(),
                            file_name=fname,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="dl_process"
                        )
                else:
                    st.button("⬇️ Download Excel", disabled=True,
                              use_container_width=True, help="Save first")

# ═════════════════════════════════════════════════════════════════════════════
# TAB 2 — Analytics
# ═════════════════════════════════════════════════════════════════════════════
with tab_analytics:
    st.subheader("📊 Day-wise Document Analytics")

    inv_df = load_invoice_log()
    eml_df = load_email_log()
    rep_df = load_report_log()

    total_inv = len(inv_df)
    total_eml = len(eml_df)
    total_rep = len(rep_df)
    total_all = total_inv + total_eml + total_rep

    if total_all == 0:
        st.info("📭 No data yet. Process documents and click **💾 Save to Excel**.")
    else:
        # ── KPIs ──────────────────────────────────────────────────────────────
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("📄 Total Documents", total_all)
        k2.metric("📑 Invoices",        total_inv)
        k3.metric("📧 Emails",          total_eml)
        k4.metric("📄 Reports",         total_rep)

        st.divider()

        # ── Day-wise bar chart ────────────────────────────────────────────────
        st.markdown("#### 📅 Documents per Day")
        all_dates = {}
        for df, label in [(inv_df, "Invoices"), (eml_df, "Emails"), (rep_df, "Reports")]:
            if not df.empty and "Date Saved" in df.columns:
                for date, cnt in df.groupby("Date Saved").size().items():
                    all_dates.setdefault(str(date), {"Invoices": 0, "Emails": 0, "Reports": 0})
                    all_dates[str(date)][label] = cnt

        if all_dates:
            chart_df = pd.DataFrame(all_dates).T.fillna(0).astype(int)
            st.bar_chart(chart_df)

        st.divider()

        # ── Per-type log tabs ──────────────────────────────────────────────────
        st.markdown("#### 📋 Detailed Logs")
        t1, t2, t3 = st.tabs(["📑 Invoices", "📧 Emails", "📄 Reports"])

        def _show_df(tab, df, key):
            with tab:
                if df.empty:
                    st.info("No records yet.")
                    return
                dates = ["All dates"] + sorted(df["Date Saved"].dropna().unique().tolist(), reverse=True)
                sel   = st.selectbox("Filter by date:", dates, key=f"flt_{key}")
                filt  = df if sel == "All dates" else df[df["Date Saved"] == sel]
                st.dataframe(filt.reset_index(drop=True), use_container_width=True, hide_index=True)
                st.caption(f"{len(filt)} record(s)")

        _show_df(t1, inv_df, "inv")
        _show_df(t2, eml_df, "eml")
        _show_df(t3, rep_df, "rep")

        st.divider()

        # ── Download all 3 files ───────────────────────────────────────────────
        st.markdown("#### ⬇️ Download Excel Files")
        d1, d2, d3 = st.columns(3)

        def _dl_btn(col, fpath, fname, key):
            with col:
                if os.path.exists(fpath):
                    with open(fpath, "rb") as fh:
                        col.download_button(
                            label=f"⬇️ {fname}",
                            data=fh.read(),
                            file_name=fname,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=key
                        )
                else:
                    col.button(f"⬇️ {fname}", disabled=True, use_container_width=True)

        _dl_btn(d1, INVOICE_FILE, "invoices_log.xlsx",  "dl_inv")
        _dl_btn(d2, EMAIL_FILE,   "emails_log.xlsx",    "dl_eml")
        _dl_btn(d3, REPORT_FILE,  "reports_log.xlsx",   "dl_rep")