# Marginalia

Marginalia is a document question-answering app built with Streamlit and Groq. Upload your documents, ask questions in plain language, and get answers grounded in relevant passages with citations.

## Features

- Ask questions about uploaded documents and view cited source passages
- Explore and search document text directly
- Generate summaries, key terms, quizzes, flashcards, and study plans
- Choose between document-only answers and answers that can also use general knowledge
- Upload PDF, Word (`.docx`), plain text (`.txt`), Markdown (`.md`), and CSV files
- Optionally add semantic search

## Requirements

- Python 3.10 or newer
- A Groq API key

## Setup

Clone the repository and open its folder:

```bash
git clone https://github.com/Aravind-Krishnan-15/rag.git
cd rag
```

Create and activate a virtual environment.

**Windows PowerShell:**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

Install the dependencies:

```bash
pip install streamlit groq pypdf python-docx
```

To enable optional semantic search:

```bash
pip install sentence-transformers numpy
```

## Configure your API key

Set your Groq API key in PowerShell:

```powershell
$env:GROQ_API_KEY="your_groq_api_key"
```

Alternatively, enter the key in the app’s sidebar when it starts. The key is used to connect to Groq.

## Run the app

```bash
streamlit run app.py
```

Streamlit will show a local URL in the terminal. Open that URL in your browser.

## How to use

1. Add one
