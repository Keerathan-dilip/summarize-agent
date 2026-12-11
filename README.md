# Document Summary Agent

A web app that accepts PDF, legacy DOC, DOCX, and XLSX files, extracts their text, generates an AI summary, displays it, and offers a plain-text download.

## Run locally

Requires Python 3.12 and LibreOffice Writer for legacy `.doc` files.

```sh
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
export OPENAI_API_KEY="your-api-key"
uvicorn app:app --reload
```

Open <http://localhost:8000>. Set `OPENAI_MODEL` to override the default `gpt-4o-mini`.

## Run with Docker

```sh
docker build -t document-summary-agent .
docker run --rm -p 8000:8000 \
  -e OPENAI_API_KEY="your-api-key" \
  document-summary-agent
```

The API key must be configured as a secret/environment variable in the hosting platform; do not commit it. The app does not persist uploaded files. Extracted document text is sent to OpenAI to generate the summary and is subject to the provider's data-handling terms. Uploads are limited to 20 MB, Office archives to 100 MB expanded, and extracted text to 120,000 characters. Scanned PDFs without an embedded text layer are not OCR-processed.

## API

`POST /api/summarize` accepts a multipart `file` and returns JSON containing `filename` and `summary`. Supported extensions are `.pdf`, `.doc`, `.docx`, and `.xlsx`.
