import streamlit as st
import pdfplumber
from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import json
from datetime import datetime

# Page configuration
st.set_page_config(
    page_title="Investment Deal Flow Analyzer",
    page_icon="📊",
    layout="wide"
)

# Initialize OpenAI client
@st.cache_resource
def get_openai_client():
    try:
        return OpenAI(api_key=st.secrets["OPENAI_API_KEY"])
    except:
        return None

client = get_openai_client()

# Function to extract text from PDF
def extract_pdf_text(uploaded_file):
    """Extract text from uploaded PDF file"""
    text = ""
    try:
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        st.error(f"Error extracting PDF: {str(e)}")
    return text

# Function to analyze document with AI
def analyze_investment_document(text, doc_type):
    """Analyze investment document using OpenAI"""

    prompt = f"""You are an expert investment analyst. Analyze the following {doc_type} and extract key information.

Document Text:
{text[:15000]}  # Limiting to avoid token limits

Please provide a structured analysis in JSON format with the following sections:

1. **deal_summary**: Brief 2-3 sentence overview
2. **key_metrics**: Extract these metrics (use "Not Found" if unavailable):
   - Company Name
   - Valuation
   - Revenue (current year)
   - Revenue Growth Rate (%)
   - EBITDA
   - EBITDA Multiple
   - Stage/Round
   - Industry/Sector
3. **comparable_deals**: List 2-3 similar recent deals if mentioned
4. **red_flags**: List potential concerns or risks (minimum 3-5 items):
   - Financial red flags
   - Market/competitive concerns
   - Team/execution risks
   - Legal/regulatory issues
5. **investment_highlights**: Top 3-5 positive aspects
6. **recommendation**: One of: "Strong Pass", "Pass", "Consider", "Pursue", "Strong Pursue"
7. **confidence_score**: Rate confidence in analysis (1-10)

Return ONLY valid JSON, no additional text."""

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are an expert investment analyst specializing in deal flow analysis. Provide structured, data-driven insights."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.3,
            max_tokens=2000
        )

        result = response.choices[0].message.content
        # Try to parse JSON
        try:
            return json.loads(result)
        except:
            # If not valid JSON, return structured error
            return {
                "deal_summary": result[:500],
                "key_metrics": {},
                "comparable_deals": [],
                "red_flags": ["Unable to parse structured data"],
                "investment_highlights": [],
                "recommendation": "Review Required",
                "confidence_score": 0
            }

    except Exception as e:
        st.error(f"AI Analysis Error: {str(e)}")
        return None

# Function to create Word document
def create_word_report(analysis_data, doc_type, file_name):
    """Generate a 2-page executive summary in Word format"""

    doc = Document()

    # Set margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Title
    title = doc.add_heading('Investment Deal Flow Analysis', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Document info
    info = doc.add_paragraph()
    info.add_run(f'Document Type: {doc_type}\n').bold = True
    info.add_run(f'Source File: {file_name}\n')
    info.add_run(f'Analysis Date: {datetime.now().strftime("%B %d, %Y")}\n')
    info.add_run(f'Confidence Score: {analysis_data.get("confidence_score", "N/A")}/10\n')

    # Recommendation Section
    doc.add_heading('Investment Recommendation', level=1)
    rec_para = doc.add_paragraph()
    rec_run = rec_para.add_run(analysis_data.get('recommendation', 'N/A'))
    rec_run.bold = True
    rec_run.font.size = Pt(14)

    # Deal Summary
    doc.add_heading('Executive Summary', level=1)
    doc.add_paragraph(analysis_data.get('deal_summary', 'No summary available'))

    # Key Metrics
    doc.add_heading('Key Investment Metrics', level=1)
    metrics = analysis_data.get('key_metrics', {})
    table = doc.add_table(rows=len(metrics)+1, cols=2)
    table.style = 'Light Grid Accent 1'

    # Table headers
    header_cells = table.rows[0].cells
    header_cells[0].text = 'Metric'
    header_cells[1].text = 'Value'

    # Fill metrics
    for idx, (key, value) in enumerate(metrics.items(), start=1):
        row_cells = table.rows[idx].cells
        row_cells[0].text = str(key)
        row_cells[1].text = str(value)

    # Investment Highlights
    doc.add_heading('Investment Highlights', level=1)
    highlights = analysis_data.get('investment_highlights', [])
    for highlight in highlights:
        doc.add_paragraph(highlight, style='List Bullet')

    # Red Flags Section
    doc.add_heading('Red Flags & Risk Factors', level=1)
    red_flags = analysis_data.get('red_flags', [])
    for flag in red_flags:
        p = doc.add_paragraph(flag, style='List Bullet')
        # Make red flags red
        for run in p.runs:
            run.font.color.rgb = RGBColor(192, 0, 0)

    # Comparable Deals
    if analysis_data.get('comparable_deals'):
        doc.add_heading('Comparable Transactions', level=1)
        for deal in analysis_data.get('comparable_deals', []):
            doc.add_paragraph(deal, style='List Bullet')

    # Save to bytes
    doc_buffer = io.BytesIO()
    doc.save(doc_buffer)
    doc_buffer.seek(0)

    return doc_buffer

# Streamlit UI
st.title("📊 Investment Deal Flow Analyzer")
st.markdown("### AI-Powered Investment Document Analysis")
st.markdown("Upload pitch decks, investment memos, or term sheets to generate executive summaries with key metrics and red flags.")

# Sidebar
with st.sidebar:
    st.header("⚙️ Configuration")

    if client is None:
        st.error("🔑 OpenAI API Key not configured!")
        st.info("Add your API key in Streamlit secrets (see README)")
    else:
        st.success("✅ API Key configured")

    st.divider()

    doc_type = st.selectbox(
        "Document Type",
        ["Pitch Deck", "Investment Memo", "Term Sheet", "Financial Report", "Other"]
    )

    st.divider()
    st.markdown("### About")
    st.markdown("""
    This tool uses AI to:
    - Extract key metrics
    - Identify red flags
    - Generate executive summaries
    - Compare with market standards
    """)

# Main content
if client is None:
    st.warning("⚠️ Please configure your OpenAI API key to use this tool.")
    st.code("""
    # Add to .streamlit/secrets.toml:
    OPENAI_API_KEY = "your-api-key-here"
    """)
else:
    uploaded_file = st.file_uploader(
        "Upload Investment Document (PDF)",
        type=['pdf'],
        help="Upload pitch deck, investment memo, or term sheet in PDF format"
    )

    if uploaded_file is not None:
        st.success(f"✅ File uploaded: {uploaded_file.name}")

        col1, col2 = st.columns([1, 3])

        with col1:
            analyze_button = st.button("🔍 Analyze Document", type="primary", use_container_width=True)

        if analyze_button:
            with st.spinner("📄 Extracting text from PDF..."):
                pdf_text = extract_pdf_text(uploaded_file)

            if pdf_text.strip():
                st.success(f"✅ Extracted {len(pdf_text)} characters")

                with st.expander("📝 View Extracted Text (Preview)"):
                    st.text_area("PDF Content", pdf_text[:2000] + "...", height=200)

                with st.spinner("🤖 AI is analyzing the document..."):
                    analysis = analyze_investment_document(pdf_text, doc_type)

                if analysis:
                    st.success("✅ Analysis complete!")

                    # Display results
                    st.divider()
                    st.subheader("Analysis Results")

                    # Recommendation banner
                    rec = analysis.get('recommendation', 'N/A')
                    if 'Strong Pursue' in rec:
                        st.success(f"**Recommendation:** {rec}")
                    elif 'Pursue' in rec or 'Consider' in rec:
                        st.info(f"**Recommendation:** {rec}")
                    else:
                        st.warning(f"**Recommendation:** {rec}")

                    col1, col2 = st.columns(2)

                    with col1:
                        st.markdown("#### 📊 Key Metrics")
                        metrics = analysis.get('key_metrics', {})
                        for key, value in metrics.items():
                            st.metric(key, value)

                    with col2:
                        st.markdown("#### 🎯 Investment Highlights")
                        for highlight in analysis.get('investment_highlights', []):
                            st.markdown(f"✅ {highlight}")

                    st.markdown("#### 🚩 Red Flags")
                    red_flags = analysis.get('red_flags', [])
                    for flag in red_flags:
                        st.markdown(f"⚠️ {flag}")

                    if analysis.get('comparable_deals'):
                        st.markdown("#### 🔄 Comparable Deals")
                        for deal in analysis.get('comparable_deals', []):
                            st.markdown(f"• {deal}")

                    st.divider()

                    # Generate Word document
                    st.subheader("📥 Download Executive Summary")

                    with st.spinner("📝 Generating Word document..."):
                        word_doc = create_word_report(analysis, doc_type, uploaded_file.name)

                    output_filename = f"Investment_Analysis_{uploaded_file.name.replace('.pdf', '')}.docx"

                    st.download_button(
                        label="⬇️ Download Word Report",
                        data=word_doc,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary"
                    )

                    st.success("✅ Report generated successfully!")

                else:
                    st.error("Failed to analyze document. Please try again.")
            else:
                st.error("No text could be extracted from the PDF. Please check the file.")

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: #666; font-size: 0.9em;'>
    <p>Investment Deal Flow Analyzer | Powered by OpenAI GPT-4 & Python</p>
    <p>⚠️ This tool provides AI-generated insights. Always conduct thorough due diligence.</p>
</div>
""", unsafe_allow_html=True)
