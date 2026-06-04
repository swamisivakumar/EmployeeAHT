# Employee Utilization Analytics (AHT)

A Streamlit-powered HR analytics web application that ingests employee timesheet data, calculates utilization metrics, forecasts deficit pathways, and provides AI-powered chat for data insights.

## Features

- **Upload & Analyze** — Upload `Raw File.xlsx` and instantly get utilization breakdowns
- **Multi-Employee Comparison** — Side-by-side utilization trends, deficit forecasts, and leave patterns
- **Interactive Charts** — Plotly-powered line charts, bar charts with 90% target overlay
- **Deficit Forecasting** — Calculates required monthly utilization to reach 90% target
- **AI Chat** — Ask natural language questions about the data (GitHub Copilot or OpenAI)
- **Excel Export** — Download formatted analysis reports per employee

## Quick Start

```bash
# Install dependencies
pip install -r requirements.txt

# Run the web app
python -m streamlit run app.py
```

Open http://localhost:8501 in your browser.

## AI Chat Configuration

Choose between two providers in the sidebar:

| Provider | Setup |
|----------|-------|
| **GitHub Copilot** (default) | Requires `github-copilot-sdk` + Copilot CLI + active subscription |
| **OpenAI** | Set `OPENAI_API_KEY` in `.env` file |

## Project Structure

```
├── app.py                  # Streamlit web application
├── analysis_engine.py      # Core analysis logic (utilization, forecasting)
├── llm_agent.py            # AI chat (Copilot SDK / OpenAI)
├── generate_analysis.py    # CLI version (standalone script)
├── create_demo_data.py     # Generate demo data with 6 employee patterns
├── Raw File.xlsx           # Sample input data
├── requirements.txt        # Python dependencies
├── .env                    # API keys (not committed)
└── README.md
```

## Baseline Assumptions

- Standard Daily Hours: 8h
- Standard Weekly Hours: 40h
- Target Utilization: 90%
- Utilization % = (Billable Hours / Expected Hours) × 100

## Demo Data

Run `python create_demo_data.py` to generate sample data with 6 employees showing different patterns:
- Consistent high performer
- Improving trend
- Declining trend
- Overtime/burnout risk
- Heavy leave taker
- Borderline (fluctuating around target)
