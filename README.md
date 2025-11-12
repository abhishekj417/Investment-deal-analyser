# Investment Deal Flow Analyzer 📊

AI-powered tool that analyzes pitch decks, investment memos, and term sheets to generate executive summaries with key metrics and red flag detection.

## 🎯 Features

- **PDF Upload**: Process pitch decks, investment memos, and term sheets
- **AI Analysis**: Extract key metrics (valuation, EBITDA multiples, revenue growth)
- **Red Flag Detection**: Automatically identify risks based on investment patterns
- **Executive Summaries**: Generate 2-page Word documents
- **Comparable Deals**: Surface similar transactions when available

## 📋 What It Extracts

- Company name and sector
- Valuation and financial metrics
- Revenue and growth rates
- EBITDA and multiples
- Investment stage/round
- Red flags and risk factors
- Investment highlights
- Comparable transactions

## 🚀 Quick Start

### 1. Clone Repository
```bash
git clone <your-repo-url>
cd investment-deal-flow-analyzer
```

### 2. Install Dependencies
```bash
pip install -r requirements.txt
```

### 3. Configure API Key

Create `.streamlit/secrets.toml` in your project root:

```toml
OPENAI_API_KEY = "sk-your-openai-api-key-here"
```

**Get your OpenAI API key:** https://platform.openai.com/api-keys

### 4. Run Locally
```bash
streamlit run app.py
```

## 🌐 Deploy to Streamlit Cloud

### Step 1: Push to GitHub
```bash
git add .
git commit -m "Initial commit"
git push origin main
```

### Step 2: Deploy on Streamlit
1. Go to [share.streamlit.io](https://share.streamlit.io)
2. Click "New app"
3. Select your repository
4. Set main file: `app.py`
5. Click "Advanced settings"
6. Add your secrets:
   ```toml
   OPENAI_API_KEY = "sk-your-key-here"
   ```
7. Click "Deploy"

## 📁 Project Structure

```
investment-deal-flow-analyzer/
├── app.py                  # Main Streamlit application
├── requirements.txt        # Python dependencies
├── README.md              # This file
└── .streamlit/
    └── secrets.toml       # API keys (local only, not committed)
```

## 💡 Usage Guide

1. **Upload Document**: Click "Upload Investment Document" and select a PDF
2. **Select Type**: Choose document type (Pitch Deck, Investment Memo, Term Sheet)
3. **Analyze**: Click "Analyze Document" button
4. **Review Results**: View extracted metrics and red flags on screen
5. **Download**: Click "Download Word Report" to get 2-page executive summary

## 🔒 Security Notes

- Never commit `secrets.toml` to GitHub (it's in `.gitignore`)
- Use Streamlit Cloud secrets for deployment
- API keys are encrypted in Streamlit Cloud

## 📊 Sample Output

The Word document includes:
- Executive summary
- Investment recommendation
- Key metrics table
- Investment highlights
- Red flags (highlighted in red)
- Comparable deals
- Confidence score

## ⚙️ Customization

### Modify AI Prompt
Edit the `analyze_investment_document()` function in `app.py` to customize:
- Metrics extracted
- Red flag criteria
- Analysis depth

### Change AI Model
Update line in `app.py`:
```python
model="gpt-4o-mini"  # Change to "gpt-4o" for better analysis
```

### Adjust Document Format
Modify `create_word_report()` to customize:
- Layout and styling
- Sections included
- Color schemes

## 🐛 Troubleshooting

### "OpenAI API Key not configured"
- Ensure `secrets.toml` exists in `.streamlit/` folder
- Check API key format starts with `sk-`

### "No text extracted from PDF"
- PDF may be image-based (requires OCR)
- Try converting PDF to text-based format

### "API Rate Limit Error"
- Wait a few minutes between requests
- Upgrade OpenAI plan for higher limits

## 💰 Costs

**OpenAI API Usage:**
- ~$0.01-0.05 per analysis (using gpt-4o-mini)
- ~$0.10-0.30 per analysis (using gpt-4o)

**Streamlit Hosting:**
- Free tier available
- Unlimited for public apps

## 🎓 Learn More

- [Streamlit Documentation](https://docs.streamlit.io)
- [OpenAI API Reference](https://platform.openai.com/docs)
- [python-docx Documentation](https://python-docx.readthedocs.io)

## 📝 License

MIT License - feel free to modify and use for your projects

## 🤝 Contributing

Suggestions and improvements welcome! Open an issue or submit a pull request.

---

**Built for finance professionals** | Powered by AI 🚀
