# README.md

# Universal Excel Agent

This project is an AI agent built with LangChain and LangGraph that can intelligently interact with and modify Excel files based on natural language commands.

## Features

- Read and inspect Excel files.
- Answer questions about the file's content.
- Add, update, and delete rows.
- Intelligently handle both structured and unstructured sheets.
- Apply conditional formatting (styling) based on cell values.
- Automatically create backups before every modification.

## Setup

1. Clone the repository.
2. Create a Python virtual environment: `python -m venv venv`
3. Activate it: `source venv/bin/activate` (or `venv\Scripts\activate` on Windows)
4. Install the dependencies: `pip install -r requirements.txt`
5. Create a `.env` file and add your `OPENROUTER_API_KEY`.

## How to Run

```bash
python main.py