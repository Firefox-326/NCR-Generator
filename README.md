# NCR Report Generator

Automated English **NCR (Non-Conformance Report) generator** for quality management. It turns a tally Excel ledger + defect photo folders into a ready-to-send, professionally formatted 3-page Word report — powered by two AI models for translation and photo recognition.

Built for a real production workflow: inspection data (Excel) and defect photos (folders) are parsed, matched, translated and laid out automatically, then reviewed by a human before generation. The whole tool runs as a local web app with a guided 7-step sidebar — no programming knowledge needed for the end user.

## Features

| Category | Details |
|---|---|
| **Excel parsing** | Dedicated tally-ledger parser (defects, quantities, product info); raw-sheet extraction fed to AI for non-standard formats |
| **Photo matching** | Three strategies: **folder-name matching** (default, rule-based) · **AI vision** (Qwen-VL classifies each photo) · **smart hybrid** (rules first, AI for leftovers) — plus count-based fallback and manual assignment |
| **Dual AI** | **DeepSeek** — defect-name translation, report polishing, semantic Excel mapping · **Alibaba Qwen-VL** — vision: photo → defect classification |
| **Report generation** | Template-driven Word engine (python-docx): balanced image grids (≤6 defects on one row; 8 → 4+4; 9 → 5+4), legacy-template auto-compatibility, generic `{{placeholder}}` mode |
| **Terminology library** | 61 curated Chinese↔English terms (Excel/JSON import). Lookup-first: zero AI cost, consistent wording; AI only translates new terms, which can then be added to the library |
| **Quality control** | Human-in-the-loop crop confirmation UI (drag / center / skip / manual re-pick), 5 regression & E2E test suites |

## How it works

```
Excel ledger ────► excel_reader ──────┐
Photo folders ───► folder_scanner ────┤
                                      ├──► ai_mapper ──► template_engine ──► report_generator ──► .docx
DeepSeek API ◄──── deepseek_client ───┘
Qwen-VL API  ◄──── vision_client ─────┘
```

1. **Parse** — `excel_reader` extracts defects (name, quantity), product info and metadata from the tally Excel.
2. **Scan** — `folder_scanner` walks the photo root directory (one defect per subfolder, names like `10072大气泡+效期模糊可识别13199件` = batch + defect + count).
3. **Match** — `ai_mapper` pairs each defect with its photos: strip batch prefix & count suffix → defect-name match → component match → count fallback → AI vision for the rest.
4. **Translate** — `terminology` looks up curated terms first; `deepseek_client` translates new terms and polishes report text.
5. **Render** — `template_engine` fills `{{placeholders}}`, inserts photo grids with a balanced layout: page 1 product info + rejected items, page 2 accepted items, page 3 manufacturer reply form (left blank for the factory).
6. **Review** — the UI asks a human to confirm every crop box before the document is generated (human-in-the-loop).

## Project structure

| File | Role |
|---|---|
| `app.py` | Streamlit UI — guided 7-step sidebar workflow |
| `excel_reader.py` | Excel raw reader + tally-ledger parser |
| `folder_scanner.py` | Recursive photo folder scanning |
| `ai_mapper.py` | All AI mapping & translation calls, centralized |
| `deepseek_client.py` | DeepSeek API client (OpenAI-compatible, lazy init) |
| `vision_client.py` | Qwen-VL vision client (base64 data URLs, graceful degradation) |
| `terminology.py` | Terminology DB (Excel/JSON, lookup-first) |
| `product_db.py` | Product code → English name / manufacturer lookup |
| `template_engine.py` | Word template parsing & filling (python-docx) |
| `report_generator.py` | CLI entry — generic `{{placeholder}}` mode + tally mode |
| `config.py` | Environment loading & constants |
| `run.py` | Console entry point — launches the Streamlit app |
| `pyproject.toml` | Packaging metadata & the `ncr-generator` command |
| `requirements.txt` | Pinned dependencies for reproducible installs |
| `test_*.py` | Regression & E2E tests (matching, layout, leftover images, templates) |

## Tech stack

Python 3.10+ · Streamlit · python-docx · openpyxl · Pillow · DeepSeek API (text) · Alibaba DashScope Qwen-VL (vision, OpenAI-compatible)

## Quick start

1. Install **Python 3.12+** from [python.org](https://www.python.org/downloads/) — tick **"Add Python to PATH"**.
2. Install the package — dependencies are pulled in automatically and a `ncr-generator` launch command is created:

   ```bash
   pip install -e .
   ```

   (In mainland China, append `-i https://pypi.tuna.tsinghua.edu.cn/simple` for a faster mirror. Prefer an isolated environment? Run `python -m venv venv`, activate it, then install as above. No install at all? Use `pip install -r requirements.txt` and launch with `streamlit run app.py`.)

3. Copy [`.env.example`](.env.example) to `.env` and fill in your API keys:
   - `DEEPSEEK_API_KEY` — required for translation / polishing / non-standard Excel parsing. Get one at [platform.deepseek.com](https://platform.deepseek.com/).
   - `DASHSCOPE_API_KEY` — optional; needed only for AI vision matching. Get one at [dashscope.console.aliyun.com](https://dashscope.console.aliyun.com/).
4. Launch the app:

   ```bash
   ncr-generator
   ```

   The UI opens at http://localhost:8501.

> Folder-name matching works without any API key — only AI features need them.

## Usage

The sidebar walks through 7 steps: upload a Word template (pin it for reuse) + tally Excel (+ optional product / terminology tables) → choose the photo root and matching mode → auto parse & match → confirm crop boxes photo by photo (drag / center / skip / manual pick) → generate → download the Word file.

## Screenshots

**1. Upload & configuration** — the 7-step sidebar guides the whole workflow

![Upload page (part 1)](docs/screenshots/01-upload.jpg)
![Upload page (part 2)](docs/screenshots/01-upload-2.jpg)

**2. Crop confirmation** — human-in-the-loop review of every photo before generation

![Crop confirmation](docs/screenshots/02-crop-confirm.jpg)

**3. Generated report** — three-page English Word output (page 1: product info + rejected items)

![Generated report](docs/screenshots/03-report.png)

## License

MIT — see [LICENSE](LICENSE).
