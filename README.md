# AI-Powered Business Intelligence Platform

Hybrid project: universal CSV/Excel analysis + retail/business decision support.

## Features in this starter upgrade
- Multiple CSV/Excel uploads and multi-sheet selection
- Append and join/merge workflows
- Data profiling and quality score
- Cleaning preview with explicit approval
- Interactive KPI dashboard and filters
- AI Business Analyst using the OpenAI Responses API
- Numeric distribution, correlation, anomaly flags and baseline monthly forecast
- CSV and formatted Excel export

## Local setup (Windows PowerShell)
```powershell
cd path\to\AI_Business_Intelligence_Hybrid
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Create `.streamlit/secrets.toml` by copying `.streamlit/secrets.toml.example`, then add your OpenAI API key. Keep the real secrets file private.

Run:
```powershell
streamlit run app.py
```

## OpenAI setup
Create an API key in the OpenAI API platform. Add it to `.streamlit/secrets.toml` locally or to Streamlit Community Cloud app Secrets. API usage may incur separate charges. The AI page sends a compact data profile, aggregate statistics and a small sample of rows; it does not upload the entire workbook.

The app uses the OpenAI Responses API. The model is configured as `gpt-5.5` in `pages/ai_analyst.py`; change it to a model enabled for your API project if necessary.

## Deploy to Streamlit Community Cloud
1. Create a GitHub repository and upload the project files.
2. Open https://share.streamlit.io/ and sign in with GitHub.
3. Choose **Create app**, select your repository, branch `main`, and entrypoint `app.py`.
4. Open **Advanced settings** and choose Python 3.12.
5. Add this in the Secrets field:
   ```toml
   OPENAI_API_KEY = "your-openai-api-key"
   ```
6. Deploy and test the public app URL.

## Important limitations
- Forecasting is a transparent linear-trend baseline, not a production forecasting model.
- Anomaly flags are statistical review prompts, not proof of fraud or data errors.
- Column auto-detection is only a suggestion. Confirm the mappings before relying on KPIs.
- For sensitive business data, obtain permission before using the AI feature. Do not upload personal or confidential data unless your data policy permits it.

## Project structure
```text
AI_Business_Intelligence_Hybrid/
├── app.py
├── core.py
├── requirements.txt
├── README.md
├── pages/
│   ├── __init__.py
│   ├── data_management.py
│   ├── dashboard.py
│   ├── ai_analyst.py
│   ├── advanced_analytics.py
│   └── reports.py
└── .streamlit/
    ├── config.toml
    └── secrets.toml.example
```
