import streamlit as st
import pdfplumber
from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import json
import re
from datetime import datetime
from typing import Dict, List, Optional, Tuple
import numpy as np

# Page configuration
st.set_page_config(
    page_title="Investment Deal Flow Analyzer Pro",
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

# ============================================================================
# FINANCIAL COMPUTATION ENGINE - Bain-level analytical capabilities
# ============================================================================

class FinancialAnalyzer:
    """
    Comprehensive financial analysis engine with computation and validation capabilities.
    Mimics the analytical rigor of top-tier consulting firms like Bain & Co.
    """

    def __init__(self, extracted_data: Dict):
        self.data = extracted_data
        self.computed_metrics = {}
        self.validation_flags = []

    def parse_currency_value(self, value_str: str) -> Optional[float]:
        """Convert currency strings to float (e.g., '$2.8M' -> 2.8, '$24M' -> 24)"""
        if not value_str or value_str == "N/A":
            return None

        try:
            # Remove currency symbols and spaces
            clean = str(value_str).replace('$', '').replace(',', '').replace(' ', '').upper()

            # Handle billions
            if 'B' in clean:
                return float(clean.replace('B', '')) * 1000  # Convert to millions
            # Handle millions
            elif 'M' in clean:
                return float(clean.replace('M', ''))
            # Handle thousands
            elif 'K' in clean:
                return float(clean.replace('K', '')) / 1000  # Convert to millions
            else:
                # Assume it's already in millions or a plain number
                num = float(clean)
                # If number is very large, likely already in dollars
                if num > 10000:
                    return num / 1_000_000  # Convert to millions
                return num
        except:
            return None

    def parse_percentage(self, value_str: str) -> Optional[float]:
        """Convert percentage strings to float (e.g., '240%' -> 240.0, '24%' -> 24.0)"""
        if not value_str:
            return None
        try:
            clean = str(value_str).replace('%', '').replace(',', '').strip()
            return float(clean)
        except:
            return None

    def parse_multiple(self, value_str: str) -> Optional[float]:
        """Convert multiple strings to float (e.g., '20x' -> 20.0, '5.5x' -> 5.5)"""
        if not value_str:
            return None
        try:
            clean = str(value_str).replace('x', '').replace('X', '').replace(',', '').strip()
            return float(clean)
        except:
            return None

    def compute_all_metrics(self) -> Dict:
        """
        Compute all derived metrics that investment bankers calculate.
        Returns dictionary of computed metrics with explanations.
        """

        # Extract base metrics
        revenue = self.parse_currency_value(self.data.get('revenue'))
        valuation = self.parse_currency_value(self.data.get('valuation'))
        ebitda = self.parse_currency_value(self.data.get('ebitda'))
        revenue_growth = self.parse_percentage(self.data.get('revenue_growth_rate'))

        # Additional metrics from financial details
        round_size = self.parse_currency_value(self.data.get('round_size'))
        burn_rate = self.parse_currency_value(self.data.get('burn_rate'))
        customers = self.parse_currency_value(self.data.get('customers'))
        cac = self.parse_currency_value(self.data.get('cac'))
        ltv = self.parse_currency_value(self.data.get('ltv'))

        # Get previous year revenue if available
        prev_revenue = self.parse_currency_value(self.data.get('previous_revenue'))

        # ======= VALUATION METRICS =======

        # 1. Revenue Multiple (EV/Revenue)
        if valuation and revenue and revenue > 0:
            rev_multiple = valuation / revenue
            self.computed_metrics['revenue_multiple'] = {
                'value': round(rev_multiple, 2),
                'display': f"{rev_multiple:.1f}x",
                'calculation': f"${valuation:.1f}M valuation / ${revenue:.1f}M revenue",
                'benchmark': 'SaaS average: 5-15x depending on growth'
            }

        # 2. EBITDA Multiple (EV/EBITDA)
        if valuation and ebitda and ebitda > 0:
            ebitda_multiple = valuation / ebitda
            self.computed_metrics['ebitda_multiple'] = {
                'value': round(ebitda_multiple, 2),
                'display': f"{ebitda_multiple:.1f}x",
                'calculation': f"${valuation:.1f}M valuation / ${ebitda:.1f}M EBITDA",
                'benchmark': 'Private equity average: 10-20x'
            }
        elif valuation and ebitda and ebitda < 0:
            self.computed_metrics['ebitda_multiple'] = {
                'value': None,
                'display': 'N/A (Negative EBITDA)',
                'calculation': 'Company is not yet profitable',
                'benchmark': 'Focus on revenue growth and path to profitability'
            }

        # ======= PROFITABILITY METRICS =======

        # 3. EBITDA Margin
        if revenue and ebitda and revenue > 0:
            ebitda_margin = (ebitda / revenue) * 100
            self.computed_metrics['ebitda_margin'] = {
                'value': round(ebitda_margin, 1),
                'display': f"{ebitda_margin:.1f}%",
                'calculation': f"${ebitda:.1f}M / ${revenue:.1f}M revenue",
                'benchmark': 'SaaS target: 20-30% at scale'
            }

            # Flag if margin is negative or very low
            if ebitda_margin < -50:
                self.validation_flags.append(f"⚠️ High burn: EBITDA margin of {ebitda_margin:.0f}% indicates aggressive cash consumption")
            elif ebitda_margin < 0:
                self.validation_flags.append(f"Company is not yet profitable (EBITDA margin: {ebitda_margin:.1f}%)")

        # ======= GROWTH METRICS =======

        # 4. Calculated Revenue Growth (if we have current and previous revenue)
        if revenue and prev_revenue and prev_revenue > 0:
            calc_growth = ((revenue - prev_revenue) / prev_revenue) * 100
            self.computed_metrics['calculated_revenue_growth'] = {
                'value': round(calc_growth, 1),
                'display': f"{calc_growth:.0f}%",
                'calculation': f"(${revenue:.1f}M - ${prev_revenue:.1f}M) / ${prev_revenue:.1f}M",
                'benchmark': 'High-growth SaaS: >100% YoY'
            }

            # Cross-validate with stated growth rate
            if revenue_growth and abs(calc_growth - revenue_growth) > 10:
                self.validation_flags.append(
                    f"⚠️ Growth rate discrepancy: Stated {revenue_growth:.0f}% vs calculated {calc_growth:.0f}%"
                )

        # 5. Rule of 40 Score (Growth Rate + EBITDA Margin)
        if revenue_growth is not None and ebitda and revenue and revenue > 0:
            ebitda_margin = (ebitda / revenue) * 100
            rule_of_40 = revenue_growth + ebitda_margin

            self.computed_metrics['rule_of_40'] = {
                'value': round(rule_of_40, 1),
                'display': f"{rule_of_40:.0f}",
                'calculation': f"{revenue_growth:.0f}% growth + {ebitda_margin:.1f}% EBITDA margin",
                'benchmark': 'Target: >40 for healthy SaaS companies'
            }

            # Flag if below 40
            if rule_of_40 < 40:
                self.validation_flags.append(
                    f"⚠️ Rule of 40 score of {rule_of_40:.0f} below target (40+). Company may be growing too slowly or burning too much."
                )

        # ======= EFFICIENCY METRICS =======

        # 6. LTV:CAC Ratio
        if ltv and cac and cac > 0:
            ltv_cac_ratio = ltv / cac
            self.computed_metrics['ltv_cac_ratio'] = {
                'value': round(ltv_cac_ratio, 2),
                'display': f"{ltv_cac_ratio:.1f}x",
                'calculation': f"${ltv:.0f}k LTV / ${cac:.0f}k CAC",
                'benchmark': 'Target: >3x (healthy unit economics)'
            }

            if ltv_cac_ratio < 3:
                self.validation_flags.append(
                    f"⚠️ Unit economics concern: LTV:CAC ratio of {ltv_cac_ratio:.1f}x below 3x target"
                )

        # 7. CAC Payback Period (if we have gross margin)
        gross_margin = self.parse_percentage(self.data.get('gross_margin', '80'))  # Assume 80% if not stated
        if cac and revenue and customers and customers > 0 and gross_margin:
            arpa = revenue / customers  # Annual revenue per account
            monthly_margin_revenue = (arpa * (gross_margin/100)) / 12
            if monthly_margin_revenue > 0:
                payback_months = cac / monthly_margin_revenue
                self.computed_metrics['cac_payback'] = {
                    'value': round(payback_months, 1),
                    'display': f"{payback_months:.0f} months",
                    'calculation': f"${cac:.0f}k CAC / (${arpa:.0f}k ARPA × {gross_margin:.0f}% margin / 12)",
                    'benchmark': 'Target: <12 months'
                }

                if payback_months > 18:
                    self.validation_flags.append(
                        f"⚠️ Long CAC payback: {payback_months:.0f} months exceeds 18-month threshold"
                    )

        # 8. Revenue per Employee (if employee count available)
        employees = self.parse_currency_value(self.data.get('employees'))
        if revenue and employees and employees > 0:
            rev_per_employee = revenue / employees
            self.computed_metrics['revenue_per_employee'] = {
                'value': round(rev_per_employee, 2),
                'display': f"${rev_per_employee:.0f}k",
                'calculation': f"${revenue:.1f}M / {employees:.0f} employees",
                'benchmark': 'SaaS target: >$150k per employee'
            }

            if rev_per_employee < 100:
                self.validation_flags.append(
                    f"⚠️ Low productivity: ${rev_per_employee:.0f}k revenue/employee below $150k target"
                )

        # ======= CAPITAL EFFICIENCY =======

        # 9. Burn Multiple (Cash burned / Net new ARR)
        if burn_rate and revenue_growth and prev_revenue:
            net_new_arr = revenue - prev_revenue
            if net_new_arr > 0:
                burn_multiple = (burn_rate * 12) / net_new_arr  # Annual burn / net new ARR
                self.computed_metrics['burn_multiple'] = {
                    'value': round(burn_multiple, 2),
                    'display': f"{burn_multiple:.1f}x",
                    'calculation': f"${burn_rate:.1f}M monthly burn × 12 / ${net_new_arr:.1f}M net new ARR",
                    'benchmark': 'Target: <1.5x (capital efficient)'
                }

                if burn_multiple > 2:
                    self.validation_flags.append(
                        f"⚠️ Capital inefficiency: Burn multiple of {burn_multiple:.1f}x indicates high cost to acquire revenue"
                    )

        # 10. Runway Analysis
        if burn_rate and burn_rate > 0:
            # Try to find cash balance
            cash = self.parse_currency_value(self.data.get('cash_balance'))
            if cash:
                runway_months = cash / burn_rate
                self.computed_metrics['runway'] = {
                    'value': round(runway_months, 1),
                    'display': f"{runway_months:.0f} months",
                    'calculation': f"${cash:.1f}M cash / ${burn_rate:.1f}M monthly burn",
                    'benchmark': 'Minimum: 12-18 months'
                }

                if runway_months < 12:
                    self.validation_flags.append(
                        f"🚨 Critical: Only {runway_months:.0f} months runway. Immediate funding required."
                    )
                elif runway_months < 18:
                    self.validation_flags.append(
                        f"⚠️ Limited runway: {runway_months:.0f} months cash remaining"
                    )

        # ======= VALUATION ANALYSIS =======

        # 11. Implied Post-Money Valuation
        if valuation and round_size:
            post_money = valuation + round_size
            self.computed_metrics['post_money_valuation'] = {
                'value': round(post_money, 1),
                'display': f"${post_money:.1f}M",
                'calculation': f"${valuation:.1f}M pre-money + ${round_size:.1f}M raise",
                'benchmark': 'N/A'
            }

        # 12. Dilution
        if valuation and round_size:
            post_money = valuation + round_size
            dilution = (round_size / post_money) * 100
            self.computed_metrics['dilution'] = {
                'value': round(dilution, 1),
                'display': f"{dilution:.1f}%",
                'calculation': f"${round_size:.1f}M / ${post_money:.1f}M post-money",
                'benchmark': 'Typical Series A: 15-25%'
            }

        # 13. Magic Number (Net New ARR / Sales & Marketing Spend)
        sales_marketing = self.parse_currency_value(self.data.get('sales_marketing_spend'))
        if sales_marketing and revenue and prev_revenue and sales_marketing > 0:
            net_new_arr = revenue - prev_revenue
            magic_number = net_new_arr / sales_marketing
            self.computed_metrics['magic_number'] = {
                'value': round(magic_number, 2),
                'display': f"{magic_number:.2f}",
                'calculation': f"${net_new_arr:.1f}M net new ARR / ${sales_marketing:.1f}M S&M spend",
                'benchmark': 'Target: >0.75 (efficient go-to-market)'
            }

            if magic_number < 0.5:
                self.validation_flags.append(
                    f"⚠️ Sales inefficiency: Magic number of {magic_number:.2f} indicates high customer acquisition cost"
                )

        # ======= CROSS-VALIDATION CHECKS =======

        # 14. Valuation reasonableness vs comparables
        if valuation and revenue and revenue > 0:
            implied_multiple = valuation / revenue
            # Check if multiple is extreme
            if implied_multiple > 30:
                self.validation_flags.append(
                    f"⚠️ High valuation: {implied_multiple:.1f}x revenue multiple above typical SaaS range (5-15x)"
                )
            elif implied_multiple < 2:
                self.validation_flags.append(
                    f"⚠️ Low valuation: {implied_multiple:.1f}x revenue multiple below typical SaaS range"
                )

        # 15. Growth vs stage alignment
        if revenue_growth:
            if revenue and revenue < 5 and revenue_growth < 100:
                self.validation_flags.append(
                    f"⚠️ Growth concern: {revenue_growth:.0f}% growth rate may be insufficient for early-stage company (<$5M ARR)"
                )

        return self.computed_metrics

    def generate_financial_summary(self) -> str:
        """Generate executive financial commentary"""

        commentary = []

        # Valuation perspective
        if 'revenue_multiple' in self.computed_metrics:
            multiple = self.computed_metrics['revenue_multiple']
            commentary.append(
                f"Valuation implies {multiple['display']} revenue multiple. {multiple['benchmark']}"
            )

        # Profitability perspective
        if 'ebitda_margin' in self.computed_metrics:
            margin = self.computed_metrics['ebitda_margin']
            if margin['value'] < 0:
                commentary.append(
                    f"Company is currently unprofitable with {margin['display']} EBITDA margin, typical for high-growth stage."
                )
            else:
                commentary.append(
                    f"Company demonstrates profitability with {margin['display']} EBITDA margin."
                )

        # Growth & efficiency
        if 'rule_of_40' in self.computed_metrics:
            r40 = self.computed_metrics['rule_of_40']
            if r40['value'] >= 40:
                commentary.append(
                    f"Strong performance with Rule of 40 score of {r40['display']}, indicating healthy balance of growth and profitability."
                )
            else:
                commentary.append(
                    f"Rule of 40 score of {r40['display']} suggests need to either accelerate growth or improve margins."
                )

        # Unit economics
        if 'ltv_cac_ratio' in self.computed_metrics:
            ratio = self.computed_metrics['ltv_cac_ratio']
            if ratio['value'] >= 3:
                commentary.append(
                    f"Healthy unit economics with {ratio['display']} LTV:CAC ratio."
                )
            else:
                commentary.append(
                    f"Unit economics concern with {ratio['display']} LTV:CAC ratio below 3x threshold."
                )

        # Capital efficiency
        if 'burn_multiple' in self.computed_metrics:
            burn = self.computed_metrics['burn_multiple']
            if burn['value'] < 1.5:
                commentary.append(
                    f"Capital efficient with {burn['display']} burn multiple."
                )
            else:
                commentary.append(
                    f"High burn multiple of {burn['display']} indicates capital intensity in growth strategy."
                )

        return " ".join(commentary) if commentary else "Insufficient data for comprehensive financial analysis."

# ============================================================================
# END OF FINANCIAL COMPUTATION ENGINE
# ============================================================================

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

def extract_json_from_text(text):
    """Extract JSON from text that might contain markdown code blocks or extra text"""
    json_match = re.search(r'```(?:json)?\s*({.*?})\s*```', text, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group(1))
        except:
            pass

    json_match = re.search(r'{[^{}]*(?:{[^{}]*}[^{}]*)*}', text, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group(0))
        except:
            pass

    try:
        return json.loads(text)
    except:
        pass

    return None

# ENHANCED ANALYSIS WITH TWO-STAGE APPROACH
def analyze_investment_document(text, doc_type):
    """
    Two-stage analysis:
    1. Extract all raw financial data using AI
    2. Compute derived metrics using FinancialAnalyzer
    """

    # Truncate text smartly
    max_chars = 25000
    if len(text) > max_chars:
        split_point = int(max_chars * 0.6)
        text = text[:split_point] + "\n\n[... middle section truncated ...]\n\n" + text[-(max_chars-split_point):]

    # STAGE 1: Extract ALL raw numbers and data points
    extraction_prompt = f"""You are a financial analyst extracting data from a {doc_type}. Extract ALL financial data points, even if you need to calculate some values from tables or charts.

DOCUMENT TEXT:
{text}

Extract the following data points. For ANY numerical values you find (even in tables), extract them. If multiple years are shown, extract all years.

Return ONLY valid JSON:

{{
  "company_name": "Exact company name",
  "sector": "Industry",
  "stage": "Investment stage",

  "financial_metrics": {{
    "valuation_pre_money": "Pre-money valuation with $ and M/B",
    "round_size": "Total raise amount",
    "revenue_current": "Current year revenue (ARR/MRR)",
    "revenue_previous": "Previous year revenue if shown",
    "revenue_projected": "Next year revenue if shown",
    "ebitda_current": "Current EBITDA (use negative sign if loss)",
    "ebitda_projected": "Projected EBITDA if shown",
    "gross_margin_pct": "Gross margin percentage",
    "revenue_growth_rate": "Stated growth rate percentage",
    "customers_current": "Current customer count",
    "customers_previous": "Previous customer count if shown",
    "employees": "Employee headcount"
  }},

  "unit_economics": {{
    "cac": "Customer Acquisition Cost in $",
    "ltv": "Lifetime Value in $",
    "ltv_cac_stated": "LTV:CAC ratio if explicitly stated",
    "payback_period": "CAC payback period in months",
    "arpa_arr": "Annual Revenue Per Account",
    "mrr_churn": "Monthly churn rate percentage"
  }},

  "cash_metrics": {{
    "burn_rate_monthly": "Monthly cash burn",
    "cash_balance": "Current cash balance",
    "runway_months": "Stated runway in months"
  }},

  "spending": {{
    "sales_marketing_spend": "S&M spend annual",
    "rd_spend": "R&D spend annual",
    "total_opex": "Total operating expenses"
  }},

  "traction": "3-4 sentence summary of current traction and metrics",

  "team_summary": [
    "CEO and background",
    "Other key executives"
  ],

  "market_size": {{
    "tam": "TAM",
    "sam": "SAM",
    "som": "SOM"
  }},

  "comparable_companies": [
    "List ANY companies mentioned as competitors or comparables with their metrics if shown"
  ],

  "risks_mentioned": [
    "Any risks or challenges explicitly mentioned in the document"
  ],

  "use_of_funds": "How they plan to use the raised capital"
}}

CRITICAL: Extract ACTUAL NUMBERS even if you need to read them from tables. If a value is not in the document, use "Not Available" not "Not Found".
"""

    try:
        # Extract raw data
        response = client.chat.completions.create(
            model="gpt-4o",  # Use GPT-4 for better data extraction
            messages=[
                {
                    "role": "system",
                    "content": "You are a meticulous financial analyst. Extract ALL numerical data from documents, including values in tables and charts. Return valid JSON only."
                },
                {
                    "role": "user",
                    "content": extraction_prompt
                }
            ],
            temperature=0.2,  # Low temperature for accurate extraction
            max_tokens=3500,
            response_format={"type": "json_object"}
        )

        raw_data_text = response.choices[0].message.content.strip()
        raw_data = json.loads(raw_data_text)

        # Flatten financial metrics for analyzer
        flattened_data = {
            'company_name': raw_data.get('company_name'),
            'sector': raw_data.get('sector'),
            'stage': raw_data.get('stage'),
            'valuation': raw_data.get('financial_metrics', {}).get('valuation_pre_money'),
            'round_size': raw_data.get('financial_metrics', {}).get('round_size'),
            'revenue': raw_data.get('financial_metrics', {}).get('revenue_current'),
            'previous_revenue': raw_data.get('financial_metrics', {}).get('revenue_previous'),
            'ebitda': raw_data.get('financial_metrics', {}).get('ebitda_current'),
            'revenue_growth_rate': raw_data.get('financial_metrics', {}).get('revenue_growth_rate'),
            'gross_margin': raw_data.get('financial_metrics', {}).get('gross_margin_pct'),
            'customers': raw_data.get('financial_metrics', {}).get('customers_current'),
            'employees': raw_data.get('financial_metrics', {}).get('employees'),
            'cac': raw_data.get('unit_economics', {}).get('cac'),
            'ltv': raw_data.get('unit_economics', {}).get('ltv'),
            'burn_rate': raw_data.get('cash_metrics', {}).get('burn_rate_monthly'),
            'cash_balance': raw_data.get('cash_metrics', {}).get('cash_balance'),
            'sales_marketing_spend': raw_data.get('spending', {}).get('sales_marketing_spend'),
        }

        # STAGE 2: Compute derived metrics
        analyzer = FinancialAnalyzer(flattened_data)
        computed_metrics = analyzer.compute_all_metrics()
        financial_summary = analyzer.generate_financial_summary()
        validation_flags = analyzer.validation_flags

        # STAGE 3: Generate investment insights with computed data
        insights_prompt = f"""You are a senior investment analyst at Bain & Company. Provide investment recommendation based on the extracted data and computed financial metrics.

EXTRACTED DATA:
{json.dumps(raw_data, indent=2)}

COMPUTED FINANCIAL METRICS:
{json.dumps(computed_metrics, indent=2)}

FINANCIAL ANALYSIS SUMMARY:
{financial_summary}

VALIDATION FLAGS:
{json.dumps(validation_flags, indent=2)}

Provide comprehensive investment analysis in JSON format:

{{
  "executive_summary": "4-5 sentence summary incorporating the computed financial metrics and their implications",

  "investment_highlights": [
    "List 5-7 specific highlights. Reference computed metrics (e.g., 'Strong unit economics with 7.0x LTV:CAC ratio')"
  ],

  "red_flags": [
    "List 6-8 red flags. Include those from validation_flags plus any additional concerns"
  ],

  "comparable_analysis": [
    "Analyze valuation vs comparables mentioned. Reference revenue multiples computed."
  ],

  "recommendation": "Choose: Strong Pursue | Pursue | Consider | Pass | Strong Pass",

  "recommendation_rationale": "3-4 sentences explaining recommendation, explicitly referencing computed financial metrics and validation flags",

  "key_questions_for_dd": [
    "List 4-5 critical due diligence questions based on computed metrics and gaps identified"
  ],

  "confidence_score": 8
}}

Return ONLY valid JSON.
"""

        insights_response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are a Bain & Company investment analyst. Provide data-driven insights."},
                {"role": "user", "content": insights_prompt}
            ],
            temperature=0.4,
            max_tokens=3000,
            response_format={"type": "json_object"}
        )

        insights = json.loads(insights_response.choices[0].message.content)

        # Combine everything into final analysis
        final_analysis = {
            'deal_summary': insights.get('executive_summary'),
            'company_name': raw_data.get('company_name'),
            'sector': raw_data.get('sector'),
            'stage': raw_data.get('stage'),
            'raw_metrics': raw_data.get('financial_metrics', {}),
            'computed_metrics': computed_metrics,
            'financial_summary': financial_summary,
            'validation_flags': validation_flags,
            'investment_highlights': insights.get('investment_highlights', []),
            'red_flags': insights.get('red_flags', []),
            'comparable_analysis': insights.get('comparable_analysis', []),
            'team': raw_data.get('team_summary', []),
            'market_opportunity': raw_data.get('market_size', {}),
            'recommendation': insights.get('recommendation'),
            'recommendation_rationale': insights.get('recommendation_rationale'),
            'next_steps': insights.get('key_questions_for_dd', []),
            'confidence_score': insights.get('confidence_score', 7),
            'traction': raw_data.get('traction'),
            'use_of_funds': raw_data.get('use_of_funds')
        }

        return final_analysis

    except Exception as e:
        st.error(f"Analysis Error: {str(e)}")
        import traceback
        st.error(traceback.format_exc())
        return None

# [REST OF THE CODE CONTINUES IN NEXT PART DUE TO LENGTH...]

# ENHANCED WORD DOCUMENT GENERATION WITH COMPUTED METRICS
def create_word_report(analysis_data, doc_type, file_name):
    """Generate Bain-quality executive summary with computed financial analysis"""

    doc = Document()

    # Set margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    # Helper function for horizontal lines
    def add_horizontal_line():
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        pPr.insert_element_before(pBdr, 'w:shd', 'w:tabs', 'w:suppressAutoHyphens')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'CCCCCC')
        pBdr.append(bottom)

    # Title
    title = doc.add_heading('Investment Analysis Report', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.runs[0]
    title_run.font.size = Pt(20)
    title_run.font.color.rgb = RGBColor(0, 51, 102)
    title_run.font.name = 'Calibri'

    # Company name subtitle
    if analysis_data.get('company_name'):
        subtitle = doc.add_paragraph(analysis_data['company_name'])
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_run = subtitle.runs[0]
        subtitle_run.font.size = Pt(16)
        subtitle_run.bold = True
        subtitle_run.font.color.rgb = RGBColor(0, 102, 204)
        subtitle.paragraph_format.space_after = Pt(6)

    # Document info
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info_text = f'{doc_type} | {datetime.now().strftime("%B %d, %Y")} | Confidential'
    info_run = info.add_run(info_text)
    info_run.font.size = Pt(9)
    info_run.font.color.rgb = RGBColor(128, 128, 128)
    info.paragraph_format.space_after = Pt(10)

    add_horizontal_line()

    # RECOMMENDATION BANNER
    doc.add_heading('Investment Recommendation', level=1)
    rec_para = doc.add_paragraph()
    rec_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rec = analysis_data.get('recommendation', 'Consider')
    rec_run = rec_para.add_run(rec.upper())
    rec_run.bold = True
    rec_run.font.size = Pt(18)

    if 'Strong Pursue' in rec:
        rec_run.font.color.rgb = RGBColor(0, 128, 0)
    elif 'Pursue' in rec or 'Consider' in rec:
        rec_run.font.color.rgb = RGBColor(0, 102, 204)
    else:
        rec_run.font.color.rgb = RGBColor(192, 0, 0)

    # Confidence
    conf_para = doc.add_paragraph()
    conf_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    conf_score = analysis_data.get('confidence_score', 7)
    conf_run = conf_para.add_run(f'Confidence Level: {conf_score}/10')
    conf_run.font.size = Pt(11)
    conf_para.paragraph_format.space_after = Pt(8)

    # Rationale
    if analysis_data.get('recommendation_rationale'):
        rat_para = doc.add_paragraph(analysis_data['recommendation_rationale'])
        rat_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rat_para.runs[0].font.size = Pt(10)
        rat_para.runs[0].italic = True
        rat_para.paragraph_format.space_after = Pt(12)

    add_horizontal_line()

    # EXECUTIVE SUMMARY
    doc.add_heading('Executive Summary', level=1)
    summary_para = doc.add_paragraph(analysis_data.get('deal_summary', 'Analysis completed.'))
    summary_para.runs[0].font.size = Pt(10)
    summary_para.paragraph_format.space_after = Pt(10)

    # Financial Summary Commentary
    if analysis_data.get('financial_summary'):
        fin_sum_para = doc.add_paragraph(analysis_data['financial_summary'])
        fin_sum_para.runs[0].font.size = Pt(10)
        fin_sum_para.runs[0].italic = True
        fin_sum_para.paragraph_format.space_after = Pt(12)

    add_horizontal_line()

    # FINANCIAL METRICS - Split into Raw and Computed
    doc.add_heading('Financial Metrics Overview', level=1)

    # Raw Metrics
    doc.add_heading('Reported Metrics', level=2)
    raw_metrics = analysis_data.get('raw_metrics', {})
    if raw_metrics:
        table = doc.add_table(rows=len([k for k,v in raw_metrics.items() if v and v != "Not Available"])+1, cols=2)
        table.style = 'Light List Accent 1'

        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Metric'
        hdr_cells[1].text = 'Value'

        for cell in hdr_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)

        row_idx = 1
        for key, value in raw_metrics.items():
            if value and value != "Not Available":
                row_cells = table.rows[row_idx].cells
                row_cells[0].text = key.replace('_', ' ').title()
                row_cells[1].text = str(value)

                for cell in row_cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.size = Pt(9)

                row_idx += 1

    doc.add_paragraph()  # Spacing

    # COMPUTED METRICS - Show calculations
    if analysis_data.get('computed_metrics'):
        doc.add_heading('Computed Financial Analysis', level=2)
        computed = analysis_data['computed_metrics']

        for metric_name, metric_data in computed.items():
            if isinstance(metric_data, dict):
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(6)
                p.paragraph_format.left_indent = Inches(0.2)

                # Metric name and value
                name_run = p.add_run(f"{metric_name.replace('_', ' ').title()}: ")
                name_run.bold = True
                name_run.font.size = Pt(9)

                value_run = p.add_run(metric_data.get('display', 'N/A'))
                value_run.font.size = Pt(9)
                value_run.font.color.rgb = RGBColor(0, 102, 204)

                # Calculation shown
                if metric_data.get('calculation'):
                    p.add_run(f"\n   Calculation: {metric_data['calculation']}").font.size = Pt(8)
                    p.runs[-1].font.color.rgb = RGBColor(96, 96, 96)
                    p.runs[-1].italic = True

                # Benchmark
                if metric_data.get('benchmark'):
                    p.add_run(f"\n   Benchmark: {metric_data['benchmark']}").font.size = Pt(8)
                    p.runs[-1].font.color.rgb = RGBColor(128, 128, 128)

    doc.add_paragraph()
    add_horizontal_line()

    # VALIDATION FLAGS - Critical Section
    if analysis_data.get('validation_flags') and len(analysis_data['validation_flags']) > 0:
        doc.add_heading('Financial Validation Flags', level=1)
        flags_para = doc.add_paragraph()
        flags_para.add_run("Automated checks identified the following concerns:").font.size = Pt(9)
        flags_para.runs[0].italic = True
        flags_para.paragraph_format.space_after = Pt(6)

        for flag in analysis_data['validation_flags']:
            p = doc.add_paragraph(str(flag), style='List Bullet')
            p.runs[0].font.size = Pt(9)
            if '🚨' in str(flag):
                p.runs[0].font.color.rgb = RGBColor(200, 0, 0)
                p.runs[0].bold = True
            elif '⚠️' in str(flag):
                p.runs[0].font.color.rgb = RGBColor(200, 100, 0)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.left_indent = Inches(0.25)

        doc.add_paragraph()
        add_horizontal_line()

    # INVESTMENT HIGHLIGHTS
    doc.add_heading('Investment Highlights', level=1)
    highlights = analysis_data.get('investment_highlights', [])
    if highlights:
        for highlight in highlights:
            p = doc.add_paragraph(str(highlight), style='List Bullet')
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.color.rgb = RGBColor(0, 120, 0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.left_indent = Inches(0.25)

    doc.add_paragraph()
    add_horizontal_line()

    # RED FLAGS & RISKS
    doc.add_heading('Red Flags & Risk Factors', level=1)
    red_flags = analysis_data.get('red_flags', [])
    if red_flags:
        for flag in red_flags:
            p = doc.add_paragraph(str(flag), style='List Bullet')
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.color.rgb = RGBColor(192, 0, 0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.left_indent = Inches(0.25)

    # COMPARABLE ANALYSIS
    if analysis_data.get('comparable_analysis') and len(analysis_data['comparable_analysis']) > 0:
        doc.add_paragraph()
        add_horizontal_line()
        doc.add_heading('Valuation vs Comparables', level=1)
        for comp in analysis_data['comparable_analysis']:
            p = doc.add_paragraph(str(comp))
            p.runs[0].font.size = Pt(9)
            p.paragraph_format.space_after = Pt(4)

    # TEAM
    if analysis_data.get('team') and len(analysis_data['team']) > 0:
        doc.add_paragraph()
        add_horizontal_line()
        doc.add_heading('Management Team', level=2)
        for member in analysis_data['team']:
            if member:
                p = doc.add_paragraph(str(member), style='List Bullet')
                p.runs[0].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(3)

    # MARKET OPPORTUNITY
    if analysis_data.get('market_opportunity'):
        doc.add_paragraph()
        doc.add_heading('Market Opportunity', level=2)
        market = analysis_data['market_opportunity']
        for key, value in market.items():
            if value and value != "Not Available":
                p = doc.add_paragraph()
                p.add_run(f"{key.upper()}: ").bold = True
                p.add_run(str(value))
                p.runs[0].font.size = Pt(9)
                p.runs[1].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(3)

    # NEXT STEPS / DUE DILIGENCE
    if analysis_data.get('next_steps'):
        doc.add_paragraph()
        add_horizontal_line()
        doc.add_heading('Critical Due Diligence Questions', level=1)
        for i, step in enumerate(analysis_data['next_steps'], 1):
            if step:
                p = doc.add_paragraph(f"{i}. {step}")
                p.runs[0].font.size = Pt(9)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.left_indent = Inches(0.2)

    # FOOTER
    doc.add_paragraph()
    add_horizontal_line()

    footer = doc.add_paragraph(
        'This analysis combines AI-powered data extraction with quantitative financial modeling. '
        'All computed metrics use standard investment banking methodologies. '
        'Conduct comprehensive due diligence before making investment decisions.'
    )
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.runs[0].font.size = Pt(7)
    footer.runs[0].italic = True
    footer.runs[0].font.color.rgb = RGBColor(128, 128, 128)

    # Save
    doc_buffer = io.BytesIO()
    doc.save(doc_buffer)
    doc_buffer.seek(0)

    return doc_buffer

# STREAMLIT UI
st.title("📊 Investment Deal Flow Analyzer Pro v3.0")
st.markdown("### AI-Powered Financial Analysis with Computational Engine")
st.markdown("**NEW:** Computes derived metrics (multiples, margins, efficiency ratios) + validates data consistency")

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
        ["Pitch Deck", "Investment Memo", "Term Sheet", "Financial Report", "Business Plan"]
    )

    st.divider()
    st.markdown("### v3.0 Features")
    st.markdown("""
    **Computational Analysis:**
    - ✓ Revenue & EBITDA multiples
    - ✓ Rule of 40 scoring
    - ✓ Unit economics (LTV:CAC)
    - ✓ CAC payback analysis
    - ✓ Burn multiple calculation
    - ✓ Magic number (S&M efficiency)
    - ✓ Runway projections
    - ✓ Cross-validation checks

    **Uses GPT-4 for better extraction**
    """)

    st.divider()
    st.markdown("### Analysis Methodology")
    st.markdown("""
    1. **Extract** all raw financial data
    2. **Compute** derived metrics
    3. **Validate** data consistency
    4. **Generate** investment insights

    Mimics Bain-level analytical rigor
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
        help="Upload pitch deck, investment memo, or term sheet"
    )

    if uploaded_file is not None:
        st.success(f"✅ File uploaded: {uploaded_file.name}")

        analyze_button = st.button("🔍 Analyze with Computational Engine", type="primary", use_container_width=True)

        if analyze_button:
            with st.spinner("📄 Extracting text from PDF..."):
                pdf_text = extract_pdf_text(uploaded_file)

            if pdf_text.strip():
                st.success(f"✅ Extracted {len(pdf_text):,} characters")

                with st.expander("📝 View Extracted Text (Preview)", expanded=False):
                    st.text_area("PDF Content", pdf_text[:3000] + "...", height=150)

                # Analysis with progress
                progress_bar = st.progress(0)
                status_text = st.empty()

                status_text.text("Stage 1/3: Extracting raw financial data with GPT-4...")
                progress_bar.progress(20)

                with st.spinner("🤖 AI analyzing document (30-60 seconds with computation)..."):
                    analysis = analyze_investment_document(pdf_text, doc_type)
                    progress_bar.progress(100)

                if analysis:
                    st.success("✅ Computational analysis complete!")
                    status_text.empty()
                    progress_bar.empty()

                    st.divider()

                    # Recommendation
                    rec = analysis.get('recommendation', 'Consider')
                    conf = analysis.get('confidence_score', 7)

                    col1, col2, col3 = st.columns([2, 2, 1])
                    with col1:
                        if 'Strong Pursue' in rec:
                            st.success(f"**Recommendation:** {rec}")
                        elif 'Pursue' in rec or 'Consider' in rec:
                            st.info(f"**Recommendation:** {rec}")
                        else:
                            st.warning(f"**Recommendation:** {rec}")
                    with col2:
                        if analysis.get('recommendation_rationale'):
                            st.caption(analysis['recommendation_rationale'])
                    with col3:
                        st.metric("Confidence", f"{conf}/10")

                    st.divider()

                    # Computed Metrics Section - Highlight this!
                    if analysis.get('computed_metrics'):
                        st.subheader("📐 Computed Financial Metrics")
                        st.caption("Derived using quantitative analysis (not just extracted from document)")

                        computed = analysis['computed_metrics']

                        # Display in columns
                        col1, col2 = st.columns(2)

                        metrics_col1 = list(computed.items())[:len(computed)//2]
                        metrics_col2 = list(computed.items())[len(computed)//2:]

                        with col1:
                            for metric_name, metric_data in metrics_col1:
                                if isinstance(metric_data, dict):
                                    with st.container():
                                        st.markdown(f"**{metric_name.replace('_', ' ').title()}**")
                                        st.metric(
                                            label="",
                                            value=metric_data.get('display', 'N/A'),
                                            help=metric_data.get('calculation', '')
                                        )
                                        if metric_data.get('benchmark'):
                                            st.caption(f"📊 {metric_data['benchmark']}")
                                        st.markdown("---")

                        with col2:
                            for metric_name, metric_data in metrics_col2:
                                if isinstance(metric_data, dict):
                                    with st.container():
                                        st.markdown(f"**{metric_name.replace('_', ' ').title()}**")
                                        st.metric(
                                            label="",
                                            value=metric_data.get('display', 'N/A'),
                                            help=metric_data.get('calculation', '')
                                        )
                                        if metric_data.get('benchmark'):
                                            st.caption(f"📊 {metric_data['benchmark']}")
                                        st.markdown("---")

                    # Validation Flags - Critical!
                    if analysis.get('validation_flags') and len(analysis['validation_flags']) > 0:
                        st.subheader("⚠️ Data Validation Flags")
                        st.caption("Automated consistency checks and red flags")
                        for flag in analysis['validation_flags']:
                            if '🚨' in str(flag):
                                st.error(flag)
                            elif '⚠️' in str(flag):
                                st.warning(flag)
                            else:
                                st.info(flag)

                    st.divider()

                    # Traditional sections
                    col1, col2 = st.columns(2)

                    with col1:
                        st.markdown("#### 🎯 Investment Highlights")
                        for highlight in analysis.get('investment_highlights', [])[:6]:
                            st.markdown(f"✅ {highlight}")

                    with col2:
                        st.markdown("#### 🚩 Red Flags")
                        for flag in analysis.get('red_flags', [])[:6]:
                            st.markdown(f"⚠️ {flag}")

                    # Expandable sections
                    with st.expander("📋 Critical Due Diligence Questions"):
                        for i, step in enumerate(analysis.get('next_steps', []), 1):
                            st.markdown(f"{i}. {step}")

                    if analysis.get('comparable_analysis'):
                        with st.expander("🔄 Comparable Company Analysis"):
                            for comp in analysis['comparable_analysis']:
                                st.markdown(f"• {comp}")

                    st.divider()

                    # Download
                    st.subheader("📥 Download Professional Report")
                    st.caption("Includes all computed metrics, calculations, and validation checks")

                    with st.spinner("📝 Generating Bain-quality report..."):
                        word_doc = create_word_report(analysis, doc_type, uploaded_file.name)

                    output_filename = f"Investment_Analysis_{uploaded_file.name.replace('.pdf', '')}_v3.docx"

                    st.download_button(
                        label="⬇️ Download Complete Analysis Report",
                        data=word_doc,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary"
                    )

                    st.success("✅ Comprehensive financial analysis complete!")

                else:
                    st.error("Analysis failed. Please try again.")
            else:
                st.error("No text extracted from PDF.")

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: #666; font-size: 0.9em;'>
    <p><b>Investment Deal Flow Analyzer Pro v3.0</b> | Computational Financial Analysis</p>
    <p>Powered by GPT-4 + Quantitative Modeling Engine</p>
    <p>⚠️ Conduct thorough due diligence before investment decisions</p>
</div>
""", unsafe_allow_html=True)
