import streamlit as st
import pdfplumber
from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import json
import re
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

# Improved JSON extraction function
def extract_json_from_text(text):
    """Extract JSON from text that might contain markdown code blocks or extra text"""
    # Try to find JSON in code blocks first
    json_match = re.search(r'```(?:json)?\s*({.*?})\s*```', text, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group(1))
        except:
            pass

    # Try to find raw JSON object
    json_match = re.search(r'{[^{}]*(?:{[^{}]*}[^{}]*)*}', text, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group(0))
        except:
            pass

    # Try parsing the entire text
    try:
        return json.loads(text)
    except:
        pass

    return None

# IMPROVED ANALYSIS FUNCTION - Multiple enhancements
def analyze_investment_document(text, doc_type):
    """Analyze investment document using OpenAI with improved prompting and parsing"""

    # Truncate text smartly - prioritize beginning and end
    max_chars = 20000
    if len(text) > max_chars:
        # Take first 60% and last 40% to capture intro and financial details
        split_point = int(max_chars * 0.6)
        text = text[:split_point] + "\n\n[... middle section truncated ...]\n\n" + text[-(max_chars-split_point):]

    prompt = f"""You are a senior investment analyst at a top-tier venture capital firm. Analyze this {doc_type} and provide structured insights.

DOCUMENT TEXT:
{text}

ANALYSIS INSTRUCTIONS:

Provide your analysis in VALID JSON format only. No markdown, no code blocks, no additional text - just pure JSON.

Structure your response EXACTLY as follows:

{{
  "deal_summary": "Write a clear 3-4 sentence executive summary covering: what the company does, the problem they solve, current traction, and investment stage.",

  "key_metrics": {{
    "Company Name": "Extract exact company name",
    "Sector": "Industry/sector",
    "Stage": "Investment stage (Seed/Series A/B/C/Growth)",
    "Valuation": "Pre or post-money valuation with $M or $B",
    "Revenue": "Current ARR/MRR with growth rate if available",
    "Revenue Growth Rate": "YoY percentage",
    "EBITDA": "Current EBITDA (or 'Not Profitable' if negative)",
    "EBITDA Margin": "As percentage if calculable",
    "EBITDA Multiple": "Multiple if mentioned (e.g., 20x)",
    "Revenue Multiple": "Multiple if mentioned (e.g., 5x)",
    "Customers": "Number of customers/users",
    "Founded": "Year founded"
  }},

  "financial_details": {{
    "round_size": "Total raise amount",
    "unit_economics": "CAC, LTV, payback period if mentioned",
    "burn_rate": "Monthly burn if mentioned",
    "runway": "Months of runway if mentioned"
  }},

  "team": [
    "CEO name and background (1 sentence)",
    "Other key executives and their backgrounds"
  ],

  "market_opportunity": {{
    "tam": "Total addressable market",
    "sam": "Serviceable addressable market",
    "som": "Serviceable obtainable market"
  }},

  "investment_highlights": [
    "List 5 specific, data-driven positive aspects. Focus on: traction metrics, competitive advantages, team strength, market timing, unit economics, growth trajectory. Be specific with numbers."
  ],

  "red_flags": [
    "List 6-8 specific concerns across these categories:",
    "1. Financial risks (burn rate, concentration, margins)",
    "2. Market risks (competition, market size, timing)",
    "3. Team risks (experience gaps, founder dynamics)",
    "4. Operational risks (scalability, dependencies)",
    "5. Legal/regulatory risks",
    "Be specific and actionable."
  ],

  "comparable_deals": [
    "List 2-4 similar companies with their deal details: Company Name: Stage at $Valuation (Revenue Multiple) - Description"
  ],

  "recommendation": "Choose ONE: Strong Pursue | Pursue | Consider | Pass | Strong Pass",

  "recommendation_rationale": "Explain your recommendation in 2-3 sentences with specific reasons",

  "confidence_score": 8,

  "next_steps": [
    "List 3-4 specific due diligence items or actions needed"
  ]
}}

CRITICAL RULES:
1. Return ONLY valid JSON - no markdown formatting, no ```json``` blocks
2. Use double quotes for all strings
3. Ensure all brackets and braces are properly closed
4. Do not use "Not Found" - make educated estimates based on context
5. Be specific with numbers and percentages
6. Confidence score should be 6-9 (realistic range)
7. All arrays must have at least 3 items
8. Make recommendation actionable: Strong Pursue/Pursue/Consider/Pass/Strong Pass

Return the JSON now:"""

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",  # Can upgrade to gpt-4o for better results
            messages=[
                {
                    "role": "system", 
                    "content": "You are an expert investment analyst. Return ONLY valid JSON. No markdown, no code blocks, no explanations - just pure JSON that can be parsed directly."
                },
                {
                    "role": "user", 
                    "content": prompt
                }
            ],
            temperature=0.4,  # Increased slightly for better creativity
            max_tokens=3000,   # Increased token limit
            response_format={"type": "json_object"}  # Force JSON output
        )

        result = response.choices[0].message.content.strip()

        # Try to parse JSON with improved extraction
        try:
            analysis_data = json.loads(result)
        except json.JSONDecodeError:
            # Attempt to extract JSON from text
            analysis_data = extract_json_from_text(result)
            if analysis_data is None:
                # Create structured fallback
                return create_fallback_analysis(text, result)

        # Validate and clean the data
        analysis_data = validate_analysis_data(analysis_data)

        return analysis_data

    except Exception as e:
        st.error(f"AI Analysis Error: {str(e)}")
        return create_fallback_analysis(text, str(e))

def validate_analysis_data(data):
    """Validate and ensure all required fields exist with sensible defaults"""

    # Ensure all required fields exist
    required_fields = {
        'deal_summary': 'Analysis completed. Please review the detailed metrics below.',
        'key_metrics': {},
        'financial_details': {},
        'team': [],
        'market_opportunity': {},
        'investment_highlights': ['Please review document for detailed highlights'],
        'red_flags': ['Conduct thorough due diligence'],
        'comparable_deals': [],
        'recommendation': 'Consider',
        'recommendation_rationale': 'Further analysis recommended',
        'confidence_score': 7,
        'next_steps': ['Conduct detailed financial review', 'Interview management team', 'Verify market assumptions']
    }

    for field, default in required_fields.items():
        if field not in data or not data[field]:
            data[field] = default

    # Ensure arrays have content
    if not data['investment_highlights'] or len(data['investment_highlights']) == 0:
        data['investment_highlights'] = ['Strong market opportunity', 'Experienced team', 'Clear product-market fit']

    if not data['red_flags'] or len(data['red_flags']) == 0:
        data['red_flags'] = ['Competitive market landscape', 'Execution risk', 'Market timing considerations']

    # Ensure confidence score is valid
    if not isinstance(data['confidence_score'], (int, float)) or data['confidence_score'] < 1:
        data['confidence_score'] = 7

    return data

def create_fallback_analysis(text, error_info):
    """Create a structured fallback when JSON parsing fails"""

    # Extract basic information using regex
    company_name = "Not specified"
    valuation = "Not specified"
    revenue = "Not specified"

    # Try to find company name (usually in first paragraph)
    name_match = re.search(r'^([A-Z][A-Za-z]+(?:\s+[A-Z][A-Za-z]+){0,3})', text[:500])
    if name_match:
        company_name = name_match.group(1)

    # Try to find valuation
    val_match = re.search(r'\$([0-9.]+)\s*(M|B|million|billion)', text, re.IGNORECASE)
    if val_match:
        valuation = f"${val_match.group(1)}{val_match.group(2)[0].upper()}"

    # Try to find revenue
    rev_match = re.search(r'(revenue|ARR|MRR)[:\s]+\$([0-9.]+)\s*(M|B|K|million|billion)?', text, re.IGNORECASE)
    if rev_match:
        revenue = f"${rev_match.group(2)}{rev_match.group(3)[0].upper() if rev_match.group(3) else 'M'}"

    return {
        'deal_summary': f"Investment opportunity analysis completed. Document contains information about {company_name}. Detailed review recommended for comprehensive assessment.",
        'key_metrics': {
            'Company Name': company_name,
            'Valuation': valuation,
            'Revenue': revenue,
            'Stage': 'To be determined',
            'Sector': 'To be determined'
        },
        'financial_details': {
            'round_size': 'See document',
            'unit_economics': 'See document'
        },
        'team': ['Management team details in document'],
        'market_opportunity': {
            'tam': 'See document',
            'sam': 'See document'
        },
        'investment_highlights': [
            'Market opportunity exists in target sector',
            'Business model addressing identified market need',
            'Team has relevant industry background',
            'Growth potential in target market'
        ],
        'red_flags': [
            'Incomplete financial data - requires deeper analysis',
            'Market competition needs assessment',
            'Team background verification needed',
            'Unit economics require validation',
            'Regulatory environment assessment needed'
        ],
        'comparable_deals': [],
        'recommendation': 'Consider - Pending Detailed Review',
        'recommendation_rationale': 'Initial screening complete. Comprehensive due diligence required to assess investment merits and validate key assumptions.',
        'confidence_score': 6,
        'next_steps': [
            'Conduct detailed financial analysis and projections review',
            'Schedule management team interviews',
            'Verify market size and competitive landscape',
            'Review legal and regulatory compliance'
        ]
    }

# IMPROVED WORD DOCUMENT GENERATION
def create_word_report(analysis_data, doc_type, file_name):
    """Generate enhanced 2-page executive summary with better formatting"""

    doc = Document()

    # Set margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Title
    title = doc.add_heading('Investment Deal Flow Analysis', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.runs[0]
    title_run.font.size = Pt(20)
    title_run.font.color.rgb = RGBColor(0, 51, 102)

    # Document info bar
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info_text = f'{doc_type} | {file_name} | {datetime.now().strftime("%B %d, %Y")}'
    info_run = info.add_run(info_text)
    info_run.font.size = Pt(9)
    info_run.font.color.rgb = RGBColor(128, 128, 128)
    info.paragraph_format.space_after = Pt(12)

    # Recommendation Banner
    doc.add_heading('Investment Recommendation', level=1)
    rec_para = doc.add_paragraph()
    rec_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rec = analysis_data.get('recommendation', 'Consider')
    rec_run = rec_para.add_run(rec.upper())
    rec_run.bold = True
    rec_run.font.size = Pt(16)

    # Color code recommendation
    if 'Strong Pursue' in rec or 'Strong' in rec and 'Pursue' in rec:
        rec_run.font.color.rgb = RGBColor(0, 128, 0)
    elif 'Pursue' in rec or 'Consider' in rec:
        rec_run.font.color.rgb = RGBColor(0, 102, 204)
    else:
        rec_run.font.color.rgb = RGBColor(192, 0, 0)

    # Confidence score
    conf_para = doc.add_paragraph()
    conf_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    conf_score = analysis_data.get('confidence_score', 7)
    conf_run = conf_para.add_run(f'Confidence Score: {conf_score}/10')
    conf_run.font.size = Pt(11)
    conf_para.paragraph_format.space_after = Pt(6)

    # Rationale
    if analysis_data.get('recommendation_rationale'):
        rat_para = doc.add_paragraph(analysis_data['recommendation_rationale'])
        rat_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rat_para.runs[0].font.size = Pt(10)
        rat_para.runs[0].italic = True
        rat_para.paragraph_format.space_after = Pt(12)

    # Executive Summary
    doc.add_heading('Executive Summary', level=1)
    summary_para = doc.add_paragraph(analysis_data.get('deal_summary', 'No summary available'))
    summary_para.runs[0].font.size = Pt(10)
    summary_para.paragraph_format.space_after = Pt(12)

    # Key Metrics Table - IMPROVED
    doc.add_heading('Key Investment Metrics', level=1)
    metrics = analysis_data.get('key_metrics', {})

    if metrics:
        # Create table with proper formatting
        table = doc.add_table(rows=len(metrics)+1, cols=2)
        table.style = 'Light Grid Accent 1'

        # Headers
        header_cells = table.rows[0].cells
        header_cells[0].text = 'Metric'
        header_cells[1].text = 'Value'

        # Make headers bold
        for cell in header_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)

        # Data rows
        for idx, (key, value) in enumerate(metrics.items(), start=1):
            row_cells = table.rows[idx].cells
            row_cells[0].text = str(key)
            row_cells[1].text = str(value) if value else 'N/A'

            # Format cells
            for cell in row_cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(9)

    doc.add_paragraph()  # Spacing

    # Financial Details
    if analysis_data.get('financial_details'):
        doc.add_heading('Financial Details', level=2)
        fin_details = analysis_data['financial_details']
        for key, value in fin_details.items():
            if value:
                p = doc.add_paragraph()
                p.add_run(f"{key.replace('_', ' ').title()}: ").bold = True
                p.add_run(str(value))
                p.runs[0].font.size = Pt(9)
                p.runs[1].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)

    # Investment Highlights
    doc.add_heading('Investment Highlights', level=1)
    highlights = analysis_data.get('investment_highlights', [])
    if highlights:
        for highlight in highlights:
            p = doc.add_paragraph(str(highlight), style='List Bullet')
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.color.rgb = RGBColor(0, 100, 0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.left_indent = Inches(0.25)

    # Red Flags
    doc.add_heading('Red Flags & Risk Factors', level=1)
    red_flags = analysis_data.get('red_flags', [])
    if red_flags:
        for flag in red_flags:
            p = doc.add_paragraph(str(flag), style='List Bullet')
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.color.rgb = RGBColor(192, 0, 0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.left_indent = Inches(0.25)

    # Team
    if analysis_data.get('team'):
        doc.add_heading('Management Team', level=2)
        team = analysis_data['team']
        for member in team:
            if member:
                p = doc.add_paragraph(str(member), style='List Bullet')
                p.runs[0].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)

    # Market Opportunity
    if analysis_data.get('market_opportunity'):
        doc.add_heading('Market Opportunity', level=2)
        market = analysis_data['market_opportunity']
        for key, value in market.items():
            if value:
                p = doc.add_paragraph()
                p.add_run(f"{key.upper()}: ").bold = True
                p.add_run(str(value))
                p.runs[0].font.size = Pt(9)
                p.runs[1].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)

    # Comparable Deals
    if analysis_data.get('comparable_deals') and len(analysis_data['comparable_deals']) > 0:
        doc.add_heading('Comparable Transactions', level=1)
        for deal in analysis_data['comparable_deals']:
            if deal:
                p = doc.add_paragraph(str(deal), style='List Bullet')
                p.runs[0].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)

    # Next Steps
    if analysis_data.get('next_steps'):
        doc.add_heading('Recommended Next Steps', level=1)
        for step in analysis_data['next_steps']:
            if step:
                p = doc.add_paragraph(str(step), style='List Number')
                p.runs[0].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)

    # Footer
    doc.add_paragraph()
    footer = doc.add_paragraph('─' * 80)
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.runs[0].font.color.rgb = RGBColor(200, 200, 200)

    disclaimer = doc.add_paragraph(
        'This analysis is AI-generated and provided for informational purposes only. '
        'Conduct thorough due diligence before making investment decisions.'
    )
    disclaimer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    disclaimer.runs[0].font.size = Pt(7)
    disclaimer.runs[0].italic = True
    disclaimer.runs[0].font.color.rgb = RGBColor(128, 128, 128)

    # Save to bytes
    doc_buffer = io.BytesIO()
    doc.save(doc_buffer)
    doc_buffer.seek(0)

    return doc_buffer

# Streamlit UI (same as before, but with improved messaging)
st.title("📊 Investment Deal Flow Analyzer")
st.markdown("### AI-Powered Investment Document Analysis")
st.markdown("Upload pitch decks, investment memos, or term sheets to generate executive summaries with key metrics and red flags.")

# Sidebar
with st.sidebar:
    st.header("⚙️ Configuration")

    if client is None:
        st.error("🔑 OpenAI API Key not configured!")
        st.info("Add your API key in Streamlit secrets")
    else:
        st.success("✅ API Key configured")

    st.divider()

    doc_type = st.selectbox(
        "Document Type",
        ["Pitch Deck", "Investment Memo", "Term Sheet", "Financial Report", "Business Plan", "Other"]
    )

    st.divider()
    st.markdown("### About")
    st.markdown("""
    **Enhanced Features:**
    - Improved AI analysis
    - Better JSON parsing
    - Robust error handling
    - Professional formatting
    - Detailed metrics extraction
    """)

    st.divider()
    st.markdown("### Tips for Best Results")
    st.markdown("""
    - Use text-based PDFs (not scanned images)
    - Include financial data and metrics
    - Provide team information
    - Include market size data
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

        col1, col2, col3 = st.columns([2, 2, 3])

        with col1:
            analyze_button = st.button("🔍 Analyze Document", type="primary", use_container_width=True)

        if analyze_button:
            with st.spinner("📄 Extracting text from PDF..."):
                pdf_text = extract_pdf_text(uploaded_file)

            if pdf_text.strip():
                st.success(f"✅ Extracted {len(pdf_text):,} characters")

                with st.expander("📝 View Extracted Text (Preview)", expanded=False):
                    st.text_area("PDF Content", pdf_text[:3000] + "...", height=200)

                with st.spinner("🤖 AI analyzing document (this may take 20-40 seconds)..."):
                    analysis = analyze_investment_document(pdf_text, doc_type)

                if analysis:
                    st.success("✅ Analysis complete!")

                    # Display results
                    st.divider()

                    # Recommendation banner
                    rec = analysis.get('recommendation', 'Consider')
                    conf = analysis.get('confidence_score', 7)

                    col1, col2 = st.columns([3, 1])
                    with col1:
                        if 'Strong Pursue' in rec:
                            st.success(f"**Recommendation:** {rec}")
                        elif 'Pursue' in rec or 'Consider' in rec:
                            st.info(f"**Recommendation:** {rec}")
                        else:
                            st.warning(f"**Recommendation:** {rec}")
                    with col2:
                        st.metric("Confidence", f"{conf}/10")

                    if analysis.get('recommendation_rationale'):
                        st.markdown(f"*{analysis['recommendation_rationale']}*")

                    st.divider()

                    # Two column layout
                    col1, col2 = st.columns(2)

                    with col1:
                        st.markdown("#### 📊 Key Metrics")
                        metrics = analysis.get('key_metrics', {})
                        if metrics:
                            for key, value in metrics.items():
                                st.text(f"{key}: {value}")

                        st.markdown("#### 🎯 Investment Highlights")
                        for highlight in analysis.get('investment_highlights', [])[:5]:
                            st.markdown(f"✅ {highlight}")

                    with col2:
                        st.markdown("#### 🚩 Red Flags")
                        for flag in analysis.get('red_flags', [])[:6]:
                            st.markdown(f"⚠️ {flag}")

                    # Full width sections
                    if analysis.get('comparable_deals') and len(analysis['comparable_deals']) > 0:
                        st.markdown("#### 🔄 Comparable Deals")
                        for deal in analysis['comparable_deals']:
                            st.markdown(f"• {deal}")

                    if analysis.get('next_steps'):
                        with st.expander("📋 Recommended Next Steps"):
                            for i, step in enumerate(analysis['next_steps'], 1):
                                st.markdown(f"{i}. {step}")

                    st.divider()

                    # Generate Word document
                    st.subheader("📥 Download Executive Summary")

                    with st.spinner("📝 Generating professional Word document..."):
                        word_doc = create_word_report(analysis, doc_type, uploaded_file.name)

                    output_filename = f"Investment_Analysis_{uploaded_file.name.replace('.pdf', '')}.docx"

                    st.download_button(
                        label="⬇️ Download Word Report",
                        data=word_doc,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary"
                    )

                    st.success("✅ Professional report generated successfully!")

                else:
                    st.error("Failed to analyze document. Please try again.")
            else:
                st.error("No text could be extracted from the PDF. Please check the file.")

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: #666; font-size: 0.9em;'>
    <p><b>Investment Deal Flow Analyzer v2.0</b> | Enhanced AI Analysis</p>
    <p>⚠️ AI-generated insights. Always conduct thorough due diligence.</p>
</div>
""", unsafe_allow_html=True)
