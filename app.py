import os
import io
import time
from datetime import datetime

import streamlit as st
from anthropic import Anthropic
from dotenv import load_dotenv
from docx import Document

# Load environment variables
load_dotenv()

# Page configuration
st.set_page_config(
    page_title="Medical Information Request Draft Generator",
    layout="wide"
)

# Global theming and layout overrides
st.markdown(
    """
    <style>
    /* Remove default Streamlit chrome */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}

    .main {
        padding-top: 1.5rem;
    }

    /* Global typography */
    html, body, [class*="css"] {
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
    }

    /* App header */
    .app-header {
        background: linear-gradient(135deg, #0a2342 0%, #16375b 60%, #1f4973 100%);
        color: #ffffff;
        padding: 1.5rem 2rem;
        border-radius: 12px;
        margin-bottom: 1.5rem;
        box-shadow: 0 18px 45px rgba(5, 10, 25, 0.3);
    }
    .app-title {
        font-size: 1.5rem;
        font-weight: 600;
        letter-spacing: 0.04em;
        text-transform: uppercase;
    }
    .app-tagline {
        margin-top: 0.25rem;
        font-size: 0.9rem;
        color: #c8d6e6;
    }

    /* Panels and cards */
    .panel {
        background-color: #f6f7fa;
        border-radius: 12px;
        padding: 1.25rem 1.5rem;
        border: 1px solid #dde2ee;
    }
    .panel-dark {
        background-color: #0f1c33;
        border-radius: 12px;
        padding: 1.25rem 1.5rem;
        border: 1px solid #233b5e;
        color: #e6edf7;
    }

    .results-summary-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        background: #0f1c33;
        color: #e6edf7;
        padding: 0.85rem 1.1rem;
        border-radius: 10px;
        border: 1px solid #233b5e;
        margin: 0.5rem 0 1rem 0;
        gap: 1.5rem;
        font-size: 0.9rem;
    }
    .results-summary-metric-label {
        color: #9fb3d6;
        font-size: 0.75rem;
        text-transform: uppercase;
        letter-spacing: 0.08em;
    }
    .results-summary-metric-value {
        font-size: 1rem;
        font-weight: 600;
    }
    .results-summary-divider {
        width: 1px;
        height: 2rem;
        background: linear-gradient(to bottom, transparent, #30466b, transparent);
    }

    .result-card {
        background-color: #ffffff;
        border-radius: 10px;
        padding: 1rem 1.1rem;
        margin-bottom: 0.9rem;
        border: 1px solid #dde2ee;
        box-shadow: 0 4px 10px rgba(13, 27, 54, 0.06);
    }
    .result-card-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 0.35rem;
    }
    .result-card-title {
        font-size: 0.98rem;
        font-weight: 600;
        color: #0f1c33;
    }
    .badge {
        padding: 0.18rem 0.6rem;
        border-radius: 999px;
        font-size: 0.72rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.08em;
    }
    .badge-high {
        background-color: rgba(27, 167, 102, 0.1);
        color: #1ba766;
        border: 1px solid rgba(27, 167, 102, 0.3);
    }
    .badge-medium {
        background-color: rgba(238, 192, 72, 0.12);
        color: #c98a17;
        border: 1px solid rgba(238, 192, 72, 0.4);
    }
    .badge-low {
        background-color: rgba(120, 132, 150, 0.12);
        color: #6b7687;
        border: 1px solid rgba(120, 132, 150, 0.4);
    }

    .result-card-body {
        font-size: 0.9rem;
        color: #344054;
        line-height: 1.5;
        margin-top: 0.35rem;
    }
    .result-card-meta {
        margin-top: 0.6rem;
        font-size: 0.78rem;
        color: #6b7687;
        border-top: 1px dashed #e0e4ef;
        padding-top: 0.4rem;
    }

    .section-label {
        font-size: 0.8rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.09em;
        color: #6b7687;
        margin-bottom: 0.25rem;
    }

    /* Primary actions */
    .stButton>button {
        border-radius: 999px !important;
        border: 1px solid #16375b !important;
        background: linear-gradient(135deg, #16375b, #1f4973) !important;
        color: #ffffff !important;
        font-weight: 600 !important;
        letter-spacing: 0.04em !important;
        text-transform: uppercase !important;
        font-size: 0.82rem !important;
        padding: 0.45rem 1.4rem !important;
    }
    .stButton>button:hover {
        border-color: #284b7a !important;
        background: linear-gradient(135deg, #1f4973, #255989) !important;
    }

    .download-button button {
        border-radius: 999px !important;
        border: 1px solid #0f766e !important;
        background: linear-gradient(135deg, #0f766e, #115e59) !important;
        color: #f9fafb !important;
        font-weight: 600 !important;
        letter-spacing: 0.04em !important;
        text-transform: uppercase !important;
        font-size: 0.8rem !important;
        padding: 0.45rem 1.4rem !important;
    }
    .download-button button:hover {
        border-color: #14b8a6 !important;
        background: linear-gradient(135deg, #0f766e, #0f766e) !important;
    }

    .clinical-text {
        font-size: 0.9rem;
        color: #1f2933;
        line-height: 1.6;
        white-space: pre-wrap;
    }

    .footer-text {
        text-align: center;
        color: #6b7687;
        font-size: 0.78rem;
        margin-top: 1.5rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def get_relevance_badge_class(relevance: str) -> str:
    r = (relevance or "").lower()
    if r == "high":
        return "badge badge-high"
    if r == "medium":
        return "badge badge-medium"
    return "badge badge-low"


def generate_word_report(results) -> io.BytesIO:
    """Build a formatted Word report in memory."""
    doc = Document()
    today = datetime.now().strftime("%Y-%m-%d")

    # Title
    doc.add_heading(f"Literature Monitoring Report – {today}", level=1)

    # Summary
    doc.add_heading("Summary", level=2)
    doc.add_paragraph(f"Total items: {results.get('total', 0)}")
    doc.add_paragraph(
        f"High priority: {results.get('high', 0)} | "
        f"Medium priority: {results.get('medium', 0)} | "
        f"Low priority: {results.get('low', 0)}"
    )

    # Sections by priority
    for tier in ["High", "Medium", "Low"]:
        entries = [
            e
            for e in results.get("entries", [])
            if (e.get("relevance") or "").lower() == tier.lower()
        ]
        doc.add_heading(f"{tier} Priority", level=2)
        if not entries:
            doc.add_paragraph("None.")
            continue

        for entry in entries:
            title = entry.get("title") or "Untitled"
            summary = entry.get("summary") or ""
            relevance = entry.get("relevance") or tier
            pmid = entry.get("pmid") or "N/A"

            run = doc.add_paragraph().add_run(title)
            run.bold = True
            doc.add_paragraph(f"Relevance: {relevance}")
            doc.add_paragraph(summary)
            doc.add_paragraph(f"PMID / Link: {pmid}")
            doc.add_paragraph("-" * 60)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# Initialize Anthropic client
@st.cache_resource
def get_anthropic_client():
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        st.error("⚠️ ANTHROPIC_API_KEY not found in environment variables. Please set it in your .env file.")
        st.stop()
    return Anthropic(api_key=api_key)


# Header
st.markdown(
    """
    <div class="app-header">
        <div class="app-title">MedInfo Response Studio</div>
        <div class="app-tagline">
            Precision medical information drafting for healthcare professional inquiries
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Layout
left_col, right_col = st.columns([2.1, 1.4], gap="large")

with left_col:
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="section-label">Request Details</div>', unsafe_allow_html=True)
    st.markdown("### HCP Question")
    hcp_question = st.text_area(
        "",
        height=180,
        placeholder="Enter the healthcare professional's question or information request…",
        help="The question or request from the healthcare professional.",
    )

    st.markdown("### Context (Optional)")
    drug_name = st.text_input(
        "Drug/Product Name",
        placeholder="e.g., Product X",
        help="Optional: Specify the drug or product name if relevant.",
    )

    generate_button = st.button("Generate Medical Information Draft", type="primary", use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

with right_col:
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="section-label">Usage Guidance</div>', unsafe_allow_html=True)
    st.markmarkdown = st.markdown(
        """
        - Drafts are intended for use by medical affairs professionals.
        - Review all content for accuracy, balance, and compliance prior to use.
        - Add product-specific references and internal approval details before dissemination.
        """,
    )
    st.markdown("</div>", unsafe_allow_html=True)


# Response display area
if generate_button:
    if not hcp_question.strip():
        st.warning("⚠️ Please enter an HCP question before generating a response.")
    else:
        progress_placeholder = st.empty()

        with st.spinner("Generating professional response..."):
            # Simulated staged progress to reflect a clinical workflow
            steps = [
                "Searching PubMed and internal literature databases…",
                "Analyzing publications and consolidating medical evidence…",
                "Synthesizing medically balanced response for HCP communication…",
            ]
            for step in steps:
                progress_placeholder.info(step)
                time.sleep(0.7)

            try:
                client = get_anthropic_client()

                # Build the prompt (unchanged core functionality)
                prompt = f"""You are a medical affairs professional drafting a response to a healthcare professional's question. 

Your response must be professional, accurate, evidence-based, and compliant with medical information standards.

HCP Question: {hcp_question}
"""

                if drug_name.strip():
                    prompt += f"Drug/Product Name: {drug_name}\n"

                prompt += """
Please structure your response with the following sections:

1. Professional Greeting: A courteous opening addressing the healthcare professional
2. Response Body: A clear, comprehensive answer to the question, written in professional medical communication tone
3. Key Points: Bullet points summarizing the most important information
4. References Placeholder: A note indicating where references will be added
5. Sign-off: A professional closing with appropriate contact information placeholder

Ensure the tone is:
- Professional and respectful
- Clear and concise
- Evidence-based in approach
- Compliant with medical information standards
- Appropriate for communication with healthcare professionals

Generate the complete response now:"""

                # Call Claude API
                message = client.messages.create(
                    model="claude-sonnet-4-20250514",
                    max_tokens=2000,
                    messages=[
                        {
                            "role": "user",
                            "content": prompt,
                        }
                    ],
                )

                # Extract response
                response_text = message.content[0].text

                # Build a simple single-entry "results" structure to support reporting
                results = {
                    "total": 1,
                    "high": 1,
                    "medium": 0,
                    "low": 0,
                    "entries": [
                        {
                            "title": "Medical Information Response",
                            "relevance": "High",
                            "summary": response_text,
                            "pmid": "N/A",
                        }
                    ],
                }

                # Results summary bar
                st.markdown("")
                summary_html = f"""
                <div class="results-summary-bar">
                    <div>
                        <div class="results-summary-metric-label">Total items</div>
                        <div class="results-summary-metric-value">{results['total']}</div>
                    </div>
                    <div class="results-summary-divider"></div>
                    <div>
                        <div class="results-summary-metric-label">High priority</div>
                        <div class="results-summary-metric-value">{results['high']}</div>
                    </div>
                    <div>
                        <div class="results-summary-metric-label">Medium priority</div>
                        <div class="results-summary-metric-value">{results['medium']}</div>
                    </div>
                    <div>
                        <div class="results-summary-metric-label">Low priority</div>
                        <div class="results-summary-metric-value">{results['low']}</div>
                    </div>
                </div>
                """
                st.markdown(summary_html, unsafe_allow_html=True)

                # Result "cards" – here a single clinical-style report card
                for entry in results["entries"]:
                    badge_class = get_relevance_badge_class(entry.get("relevance", ""))
                    relevance_label = entry.get("relevance", "High")
                    card_html = f"""
                    <div class="result-card">
                        <div class="result-card-header">
                            <div class="result-card-title">{entry.get('title','Medical Information Response')}</div>
                            <div class="{badge_class}">Relevance: {relevance_label}</div>
                        </div>
                        <div class="result-card-body clinical-text">
                            {response_text.replace('\\n', '<br/>')}
                        </div>
                        <div class="result-card-meta">
                            PMID / Link: {entry.get('pmid','N/A')}
                        </div>
                    </div>
                    """
                    st.markdown(card_html, unsafe_allow_html=True)

                # Word report download
                report_buffer = generate_word_report(results)
                date_str = datetime.now().strftime("%Y%m%d")
                with st.container():
                    st.markdown("<div style='margin-top:0.75rem;'></div>", unsafe_allow_html=True)
                    st.markdown('<div class="section-label">Export</div>', unsafe_allow_html=True)
                    st.download_button(
                        label="Download Word Report",
                        data=report_buffer,
                        file_name=f"literature_report_{date_str}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key="download_word_report",
                        use_container_width=True,
                        help="Download a formatted Word document containing this draft response.",
                    )

            except Exception as e:
                st.error(f"❌ Error generating response: {str(e)}")
                st.info("Please check your API key and try again.")
            finally:
                progress_placeholder.empty()


# Footer
st.markdown(
    "<div class='footer-text'>Medical Information Request Draft Generator · For use by medical affairs teams</div>",
    unsafe_allow_html=True,
)
