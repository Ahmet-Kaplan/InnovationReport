# Project Evaluation System

AI-assisted evaluation of student project submissions written in **TÜBİTAK 2209** format for an Innovation and Entrepreneurship course. It scores every group out of 100, produces a per-criterion breakdown with evidence-based feedback, and writes a summary spreadsheet you can import into your grade book.

## Grading weights

The final 100 points are the sum of four components (editable in `rubric.json` → `components`):

| Component | Weight | Source |
|---|---:|---|
| 2209 compliance | 40 | AI scoring against the official 2209-A 2026 structure, supported by the automated section check |
| Report content | 30 | Criteria C01–C15 (sum 100) scaled to 30 |
| Web page content | 20 | AI scoring of the verified live web application |
| Purchased domain | 10 | Binary: custom domain = 10, free hosting subdomain (`render.com`, `vercel.com`, `netlify.app`, `github.io`, …) = 0 |

Website evidence is produced by `check_websites.py` into `results/web_data.json`; `evaluate.py` reads it automatically (override with `--web-data`). Run the website check before the evaluation so the web-content component has evidence.

## Contents

| File | Purpose |
|---|---|
| `evaluate.py` | Main evaluation script |
| `check_websites.py` | Verifies that submitted web apps are actually online |
| `rubric.json` | Editable 100-point scoring criteria, components and grade bands |
| `format_2209a.json` | Official 2026 2209-A section structure used for the format check and AI prompt |
| `TUBITAK_2209-A_2026_Basvuru_Icerigi_Bilgi_Notu.pdf` | Public official TÜBİTAK guide the format spec was transcribed from |
| `EVALUATION_CRITERIA.md` | Human-readable rubric you can share with students |
| `config.example.json` | Template for AI provider settings |
| `config.json` | Your private config (create from example; gitignored) |
| `requirements.txt` | Python dependencies |
| `sample_submissions.csv` | Synthetic example input for testing text mode |
| `results/` | Generated reports, raw responses and summary spreadsheet (gitignored) |

## 1. Setup

```bash
cd ProjectEvaluation
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp config.example.json config.json
```

Set your API key as an environment variable named in `config.json` (keep `config.json` and the key private):

```bash
export OPENAI_API_KEY="sk-..."
```

### Supported AI providers

Set `provider` in `config.json`:

| Provider | Notes |
|---|---|
| `openai` | Default. `model`, e.g. `gpt-4o-mini`. |
| `openai-compatible` | OpenAI-compatible endpoint (OpenRouter, Azure, local Ollama); set `base_url` and `model`. |
| `anthropic` | `model`, e.g. `claude-3-5-haiku-latest`. |
| `gemini` | `model`, e.g. `gemini-1.5-flash`. |

Other config fields: `temperature` (0.2), `max_tokens`, `timeout`, `max_retries`, `json_mode`, and `feedback_language` (`English` by default; set `Turkish` if you want Turkish feedback).

## 2. Input formats

The input is a form export (`.xlsx`, `.csv` or `.tsv`) with one row per response. Two modes are supported:

- **PDF mode** — pass `--pdf-dir` pointing to a folder of uploaded project PDFs. The script matches PDFs to form rows by filename and evaluates **one PDF per group**: when a group has several uploads, the most recently submitted file is used and the others are reported as "Duplicates ignored". Keep the original filenames so matching works.
- **Text mode** — omit `--pdf-dir`. Each answer is a text column; use `--id-column`, `--text-columns` and `--exclude-columns` to control which fields are scored.

A form export with many repeated group names is handled automatically: variant spellings are merged into a single group, with duplicate uploads collapsed.

Inspect the detected columns with:

```bash
python evaluate.py --input answers.xlsx --list-columns
```

## 3. Verify the web applications

Run the website check first. It writes `results/web_data.json` (per-group evidence: reachability, working URL, page title, detected features and visible page text) plus CSV/Markdown summaries, and appends the verification to each report:

```bash
python check_websites.py --input answers.xlsx --output-dir results
```

Use `--no-append` to skip modifying reports and `--timeout` to adjust the per-site timeout.

## 4. Evaluate

Test the whole pipeline without spending API calls:

```bash
python evaluate.py --input answers.xlsx --pdf-dir submissions_pdf --mock
```

Run the real evaluation (one report per group, duplicates merged):

```bash
python evaluate.py --input answers.xlsx --pdf-dir submissions_pdf
```

Useful options:

```bash
python evaluate.py --input answers.xlsx --pdf-dir submissions_pdf --force   # ignore cached AI responses
python evaluate.py --input answers.xlsx --pdf-dir submissions_pdf --limit 1 # evaluate only the first group
python evaluate.py --input sample_submissions.csv --mock                   # text mode with synthetic data
```

Full option list: `python evaluate.py --help`.

## 5. Outputs

`results/` contains:

- `evaluation_summary.csv` / `.xlsx` — one row per group: every component and criterion score, total, grade, feedback, strengths and improvements.
- `reports/<group>.md` — a detailed readable report for each group, including which PDF was evaluated, the weighted grade composition and the website verification.
- `raw/<group>.json` — cached AI response. Re-runs reuse it, so you do not pay twice; `--force` overwrites.

Review the generated feedback before assigning final grades, especially for borderline cases.

## 6. Customising the rubric

Edit `rubric.json` to change criteria, descriptions, `max_score` values, anchors, grade bands or the four component weights. Keep the sum of the report-content `max_score` values equal to `total_points` (100). The code reads it at runtime, so no code changes are needed.

## 7. Academic integrity note

AI scores are assistance, not a final verdict. Students should be informed that an AI tool supports the evaluation, in line with your institution's AI-use disclosure policy. The `raw/` files preserve exactly what the model produced for auditability.
