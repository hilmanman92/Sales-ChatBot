# IT Sales Assistant Chatbot (Streamlit + Google Gemini)

An AI copilot for sales reps who sell servers, storage, networking, and related IT solutions. The app:

- Guides discovery with clarifying questions
- Recommends options with pros/cons and rough pricing
- Proposes bundles and add-ons (support, backup/DR, security)
- Drafts quotes and follow-up emails on request
- Uses a local sample catalog (`data/products.json`) for grounded suggestions

## Quickstart

1) Install dependencies:

```
pip install -r requirements.txt
```

2) Set your Google AI key (any one):

- Environment variable `GOOGLE_API_KEY`
- Streamlit secrets: add to `.streamlit/secrets.toml`:
  ```toml
  [api]
  google = "YOUR_KEY"
  ```
- Sidebar input field in the app

3) Run the app:

```
streamlit run Sales Chatbot App/streamlit_sales_chatbot.py
```

### Upload documents to add resources/products

- In the app, open "Upload product docs" expander.
- Drop PDF/DOCX/PPTX to add reference text into `data/resources.json`.
- Drop XLSX/CSV to either:
  - Add/update product rows in `data/products.json` (recommended), or
  - Treat as general resource text and append to `data/resources.json`.

Expected spreadsheet columns (case-insensitive):
`name, vendor, category, base_price, cpu, ram, storage, network, tags, use_cases`.

## Data Catalog

Update `data/products.json` with your real products, vendors, base prices, and tags. The app performs a simple keyword retrieval to provide context to the LLM.

Fields used (examples):

- name, vendor, category (Servers|Storage|Networking|...)
- cpu, ram, storage, network
- use_cases (list)
- tags (list)
- base_price (number)

## Docker

Build and run:

```
docker build -t sales-chatbot "Sales Chatbot App"
docker run -p 8501:8501 -e GOOGLE_API_KEY=YOUR_KEY sales-chatbot
```

## Notes

- The app uses Google Gemini (`gemini-2.5-flash`) via `google-genai`.
- The system prompt enforces: concise bullets, clarification, pricing with margin, and no hallucinations.
- Retrieval is naive by design (keyword search); consider a vector DB for production.
