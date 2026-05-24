# DocuForge 🔮

**AI-powered document generator that uses your company Word template**

Give DocuForge a topic or a rough draft — it uses Gemini AI to generate professional content and outputs a fully formatted `.docx` file using your exact company template (headers, footers, approval tables, branding).

---

## What it does

```
Topic / Draft
      ↓
  Gemini AI
  (generates & structures content)
      ↓
  Company Template
  (headers, footers, approval table preserved)
      ↓
  Download .docx
```

---

## Two modes

| Mode | Input | Output |
|------|-------|--------|
| **From Topic** | A title or description | AI writes the full report |
| **From Draft** | A rough Word/text file | AI restructures and improves it |

---

## Tech stack

| Layer | Technology |
|-------|-----------|
| AI | Google Gemini 2.5 Flash |
| Document engine | python-docx |
| API | FastAPI |
| Frontend | React + Vite |

---

## Project structure

```
DocuForge/
├── generator/
│   └── engine.py         # AI generation + template filling
├── api/
│   └── main.py           # FastAPI endpoints
├── frontend/
│   └── src/App.jsx       # React UI
├── templates/
│   └── company_template.docx  # your Word template
├── outputs/              # generated documents (auto-created)
├── uploads/              # uploaded drafts (auto-created)
├── .env
└── requirements.txt
```

---

## Setup

### 1. Clone and install

```bash
git clone https://github.com/yourusername/docuforge.git
cd docuforge
python -m venv .venv
.venv\Scripts\activate      # Windows
pip install -r requirements.txt
```

### 2. Configure environment

```
GOOGLE_API_KEY=your_google_ai_studio_key
```

### 3. Add your template

Place your company `.docx` template at:
```
templates/company_template.docx
```

---

## Usage

### Run the API

```bash
uvicorn api.main:app --reload
```

API at `http://localhost:8000` · Docs at `http://localhost:8000/docs`

### Run the frontend

```bash
cd frontend
npm install
npm run dev
```

UI at `http://localhost:5173`

### CLI (quick test)

```bash
python generator/engine.py "Q1 2025 IT Infrastructure Performance Review"
```

---

## API reference

### `POST /generate/topic`

```bash
curl -X POST http://localhost:8000/generate/topic \
  -H "Content-Type: application/json" \
  -d '{"topic": "Annual Security Audit Report 2025"}'
```

### `POST /generate/draft`

```bash
curl -X POST http://localhost:8000/generate/draft \
  -F "file=@my_rough_draft.docx"
```

### `GET /download/{filename}`

```bash
curl -O http://localhost:8000/download/DocuForge_Annual_Security_....docx
```

---

## Customizing for your template

The engine reads these placeholders from your template:

| Placeholder | Replaced with |
|-------------|--------------|
| `TITLE` | AI-generated report title |
| `DATE` | Today's date |
| `Prepared By` row | Author name |
| `Approved By` row | Approver name |
| Body content | AI-generated sections |

To use a different template, replace `templates/company_template.docx` and update the placeholder names in `generator/engine.py` if needed.

---

## Roadmap

- [ ] Support for multiple templates (selectable per request)
- [ ] PDF export option
- [ ] Custom section structure per document type
- [ ] Batch generation from a list of topics
- [ ] Authentication + document history

---

*Built with Gemini, python-docx, FastAPI, and React.*