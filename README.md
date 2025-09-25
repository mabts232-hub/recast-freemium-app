# Recast Freemium Usage → Sales Deck App

A Streamlit app that takes a freemium usage Excel export and produces:
1) A Gamma-ready outline you can paste into gamma.app to generate slides.
2) An optional PowerPoint (.pptx) deck using python-pptx.

## Run locally

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Expected columns

- Account Name or Email
- Name (operator)
- CSM_Action_Aggregate (action group)
- Message (action name)
- Count of Rows (count)
- Received_Year~~~Received_Month~~~Received_Day (e.g., "2025 - 07 - 17")

## Gamma workflow
1. Upload the Excel file in the app.
2. Copy the Gamma Outline from the app.
3. Paste into gamma.app → Start from outline.
4. Pick your theme and generate.
