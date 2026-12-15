# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this folder is

This is not a software project (no git, no build/test tooling). It is the working folder for a **group project of the "AI Data Modeling" course** (PG in Applied AI & ML, 7th edition, 2026/27, lecturer Jorge Caiado). The course programme is in `PUC_AI Data Modeling_2026_7Edio.pdf`; course materials are in Portuguese and English.

The project (100% of the grade, groups of 4–6) must, in Python: load a dataset; do data representation, cleaning, visualization, integration and transformation (incl. feature scaling); apply exploratory data analysis (EDA); justify every step. Deliverables: an **Executive Summary (max 3 pages)** and a **report in PPT format (max 15 slides, excl. appendices)**, presented in 15 min + ~5 min Q&A. Grading: methodological clarity/rigor & reproducibility 25%, depth 25%, visualizations & communication 30%, originality/relevance 20%.

## Hard constraints from the user

- **Keep it SIMPLE.** The author started programming ~2 months ago. Use basic pandas (`read_csv`, `isna`, `groupby`, `merge`, `crosstab`), simple matplotlib/seaborn charts and short commented code. No regression, clustering, custom geo/density functions or heavy helper functions.
- **Use only `Listings.csv` and `Reviews.csv`.** No external data (FX rates, coordinates, etc.) and no hand-typed reference tables.
- **Code is in English** (variable, function and column names, code comments); **everything a reader sees is in European Portuguese (pt-PT)**: notebook markdown, chart titles/labels/legends, printed messages, displayed table headers, the PPT and the executive summary.

## Structure

- `Analise_Airbnb.ipynb` — the analysis (sections: objetivo → bibliotecas → importação → conhecer os dados → limpeza → integração → transformação/escalonamento → EDA for 4 questions P1–P4 → conclusões). It writes the 18 PNGs in `graficos/` and `tabelas/resumo_cidades.csv`. The markdown "O que vemos" texts quote numbers from the outputs: if the code changes, re-check them.
- `scripts_entregaveis/gerar_apresentacao.py` (python-pptx) and `gerar_sumario.py` (python-docx) build `entregaveis/Relatorio_Airbnb.pptx` and `entregaveis/Sumario_Executivo_Airbnb.docx` from `graficos/` and `tabelas/`; their numbers are typed in the scripts and must match the notebook outputs.
- Git repo, remote `https://github.com/Guimaraes277/Ai_Modeling` (public), branch `main`. `Listings.csv`/`Reviews.csv` exceed GitHub's 100 MB limit, so they are git-ignored and committed as `dados/Listings.zip`/`dados/Reviews.zip` (re-zip if the CSVs change). Other groups' PDFs and the course programme PDF are git-ignored (third-party documents). Git is at `C:\Program Files\Git\cmd\git.exe`; pushing needs the user's GitHub login (Git Credential Manager opens a browser), so the user runs `git push` from their own terminal.
- `README.md` (pt-PT) explains the repo, how to unzip the data and run the notebook.
- Placeholders still to be filled by the group: `Grupo [n.º]`, `[nomes dos elementos do grupo]`, `[data da apresentação]`.
- `Grupo *.pdf`, `GrupoN_HH_MM_<topic>.pdf`: previous groups' decks — examples of scope and format, not data.

## Commands (PowerShell, from the project root)

```powershell
# run the notebook in place (~30 s)
.\.venv\Scripts\jupyter.exe nbconvert --to notebook --execute --inplace Analise_Airbnb.ipynb
# rebuild the deliverables, then export to PDF with LibreOffice
.\.venv\Scripts\python.exe scripts_entregaveis\gerar_apresentacao.py
.\.venv\Scripts\python.exe scripts_entregaveis\gerar_sumario.py
& "$env:LOCALAPPDATA\Programs\LibreOffice\program\soffice.exe" --headless --convert-to pdf --outdir entregaveis entregaveis\Relatorio_Airbnb.pptx
```

## Data quirks

- `Listings.csv` is UTF-8 with mojibake in text columns (`mÂ²`, `CÅ“ur`) and a few invalid bytes (read with `encoding_errors="replace"`; the Mexico City neighbourhood "Álvaro Obregón" is fixed in the notebook).
- Booleans are `t`/`f` strings; `amenities` is a JSON list stored as text (`json.loads`).
- `price` is in the **local currency of each city**: compare cities only through relative price (price ÷ city median × 100).
- `district` exists only for New York; host response fields are often empty; review scores are missing for listings without reviews (keep them missing).
- `review_scores_rating` is 20–100; the other `review_scores_*` are 2–10.
- `Reviews.csv` has 160 duplicated `review_id`s; reviews run from 2008-11 to 2021-03 (Feb–Mar 2021 incomplete).

## Environment

- Windows, PowerShell, project venv in `.venv` (Python 3.15 with pandas, matplotlib, seaborn, scikit-learn, jupyter, python-pptx, python-docx, pymupdf). LibreOffice (no admin install) is at `%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe`, used for PPTX/DOCX → PDF. No poppler: render PDFs with `pymupdf`.
- Edit text files with the editor tools, not PowerShell `Get-Content`/`Set-Content` (they corrupt UTF-8).
