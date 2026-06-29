# AI Digest

A Python application that runs weekly to gather AI news across three categories, shortlists items using deterministic logic, summarizes them with a local LLM, and writes results to a persistent Excel workbook with full audit trail.

## Features

- **Multi-source news aggregation**: RSS feeds + Tavily API search
- **Three curated categories**:
  - Enterprise AI Governance (regulation, compliance, risk, policy)
  - AI Tools and Developer Technologies (models, dev tools, frameworks)
  - Industry-Specific AI Platforms/Leaders (vertical AI products with industry taxonomy)
- **Industry taxonomy**: Sumitomo Corporation Europe business groups for focused industry retrieval
- **Deterministic shortlisting**: Pure logic scoring (recency + authority + keywords)
- **Local LLM summarization**: Uses Ollama for "why this matters" summaries
- **Case study enrichment**: Automatically finds related case studies for shortlisted items
- **Persistent Excel workbook**: Accumulates items across runs with deduplication
- **Full audit trail**: Run History sheet logs every execution
- **Dry-run mode**: Preview without modifications
- **Graceful failure handling**: Continues if individual sources fail
- **Automatic schema migration**: Existing workbooks auto-migrate to new schema on next run

## Architecture

```
ai-digest/
├── config.py          # All config + category definitions + industry taxonomy, loaded from .env
├── fetch.py           # Source retrieval → normalized items (with business group tagging)
├── shortlist.py       # Deterministic scoring + selection + industry group matching
├── summarize.py       # Local LLM summarization via Ollama
├── casestudy.py       # Case study sourcing from pages + Tavily fallback
├── workbook.py        # Excel read/append/dedupe/write + run history + schema migration
├── weekly_digest.py   # Orchestrator entrypoint
├── test_ai_digest.py  # Unit tests
├── requirements.txt
├── .env.example
└── README.md
```

## Setup

### Prerequisites

- Python 3.11 or higher
- Ollama installed and running (for local LLM summarization)
- Tavily API key (for search-based news retrieval)

### Installation

1. Clone or download this repository:
```bash
cd ai-digest
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

3. Install and start Ollama:
```bash
# Download Ollama from https://ollama.com/
# Pull the model (default is llama3.1)
ollama pull llama3.1

# Start Ollama server (usually runs automatically)
# Verify it's running:
curl http://localhost:11434/api/generate -d '{"model":"llama3.1","prompt":"test"}'
```

4. Configure environment variables:
```bash
# Copy the example env file
cp .env.example .env

# Edit .env and fill in your Tavily API key
# Get your key from https://tavily.com/
```

### Required Environment Variables

Edit `.env` and set at minimum:

```env
TAVILY_API_KEY=your_actual_api_key_here
```

Optional variables (see `.env.example` for full list):
- `OLLAMA_HOST`: Ollama server URL (default: `http://localhost:11434`)
- `OLLAMA_MODEL`: Model to use (default: `llama3.1`)
- `ITEMS_PER_CATEGORY`: Items to shortlist per category (default: `5`)
- `WORKBOOK_PATH`: Excel workbook path (default: `ai_digest.xlsx`)

## Usage

### Run the digest

```bash
python weekly_digest.py
```

This will:
1. Fetch news from RSS feeds and Tavily API
2. Shortlist top N items per category using deterministic scoring
3. Summarize each item with Ollama
4. Append new items to the Excel workbook (skipping duplicates)
5. Log the run in the Run History sheet

### Dry-run mode

Preview what would happen without modifying files:

```bash
python weekly_digest.py --dry-run
```

Dry-run reports:
- How many items would be added
- How many duplicates would be skipped
- What the Run History row would contain
- Does NOT modify the workbook or append history

## Workbook Structure

The Excel workbook (`ai_digest.xlsx` by default) contains two sheets:

### "All Items" Sheet

Accumulates all news items across runs, sorted by `Date Added` (newest first).

Columns:
- **Date Added**: When the item was first added to the workbook
- **Category**: One of the three category names
- **Business Group**: Matched industry business group (for industry category only, blank otherwise)
- **Title**: News item title
- **Source**: Source domain (e.g., theregister.com)
- **Published Date**: Original publication date
- **Summary**: Ollama-generated "why this matters" summary
- **Case Study**: Related case study description (clickable hyperlink if found)
- **URL**: Clickable hyperlink to the original article
- **Score**: Deterministic score (0-1) from shortlisting logic

Features:
- Freeze header row
- Auto-filter enabled
- Sensible column widths
- Deduplication by URL and near-identical title (85% similarity threshold)
- Automatic schema migration for older workbooks

### "This Week" Sheet

Contains only the current run's items, refreshed on each run. Same columns as "All Items".

### "Run History" Sheet

Audit trail of every run execution, sorted by timestamp (newest first).

Columns:
- **Run Timestamp**: ISO 8601 timestamp when run started
- **Items Fetched**: Total items retrieved from all sources
- **Items Shortlisted**: Total items after deterministic scoring
- **New Items Added**: Items actually added to workbook (after dedup)
- **Duplicates Skipped**: Items skipped due to being duplicates
- **Status**: `SUCCESS`, `PARTIAL`, or `FAILED`
- **Notes**: Free-text notes (e.g., which sources errored, Ollama unavailable)

Features:
- Freeze header row
- Auto-filter enabled
- Even failed/partial runs are logged for full audit trail
- Dry-run does NOT append to this sheet

## Tuning Scoring

The deterministic scoring logic in `shortlist.py` combines three factors with configurable weights:

### Scoring Weights (in `config.py`)

```python
RECENCY_WEIGHT = 0.4          # Newer items score higher
AUTHORITY_WEIGHT = 0.3        # High-authority sources score higher
KEYWORD_RELEVANCE_WEIGHT = 0.3  # Keyword matches score higher
```

To tune:
1. Edit `config.py`
2. Adjust the weight values (must sum to 1.0 for consistent 0-1 range)
3. Run with `--dry-run` to see impact on shortlisting

### Source Authority (in `config.py`)

```python
SOURCE_AUTHORITY = {
    "theregister.com": 1.0,
    "arxiv.org": 0.95,
    "openai.com": 1.0,
    "default": 0.5
}
```

Add or modify source domains to adjust their authority weight.

### Category Keywords (in `config.py`)

Each category has a keyword list used for relevance scoring. Add or modify keywords in `CATEGORIES` to tune what gets prioritized.

### Industry Taxonomy (in `config.py`)

The industry-specific category uses a structured taxonomy based on Sumitomo Corporation Europe business groups:

```python
INDUSTRY_GROUPS = {
    "Steel": ["metal products", "tubular products", "offshore wind monopiles", ...],
    "Automotive": ["vehicle distribution", "retail", "finance", "leasing", ...],
    "Mineral Resources": ["carbon products", "non-ferrous metals", "precious metals", ...],
    "Chemical Solutions": ["petrochemicals", "plastics", "electronics", "agri business", ...],
    "Lifestyle": ["agricultural products", "processed foods", "supermarkets", ...],
    "Energy Transformation": ["gas & power trading", "renewable energy", "hydrogen", ...],
    "Cross Sector": ["commercial aviation", "aerospace", "defence", "ship", ...]
}
```

For the industry category:
- Tavily queries are generated per business group keyword (e.g., "AI offshore wind platform")
- Keyword relevance scoring matches against all industry group keywords
- Items are tagged with their matched business group in the workbook
- Add or modify keywords in `INDUSTRY_GROUPS` to tune industry retrieval focus

### Case Study Sourcing

The application automatically attempts to find related case studies for shortlisted items:

1. **Source page extraction**: First checks the item's source page for links containing case study keywords ("case study", "customer story", "success story", etc.)
2. **Tavily fallback**: If no case study found on the source page, performs a targeted Tavily search combining the item topic with "case study"
3. **Never fabricates**: If no credible case study is found, the cell is left blank
4. **Non-fatal**: Network failures or errors are logged but don't crash the pipeline

Case study URLs are clickable hyperlinks in the workbook when found.

## Running on a Schedule

### Linux/macOS (cron)

Add to crontab (`crontab -e`):

```bash
# Run every Monday at 9 AM
0 9 * * 1 cd /path/to/ai-digest && /usr/bin/python3 weekly_digest.py >> /path/to/ai-digest/cron.log 2>&1
```

### Windows (Task Scheduler)

1. Open Task Scheduler
2. Create Basic Task:
   - Name: "AI Weekly Digest"
   - Trigger: Weekly on Monday at 9:00 AM
   - Action: Start a program
     - Program: `python.exe`
     - Arguments: `C:\path\to\ai-digest\weekly_digest.py`
     - Start in: `C:\path\to\ai-digest`
3. Finish and enable the task

## Testing

Run the unit tests (no network or API access required):

```bash
python test_ai_digest.py
```

Tests cover:
- `shortlist.score()` against fixture data
- Deduplication logic (URL and near-identical title)
- Workbook append-and-dedupe with overlapping runs
- Run History appending behavior
- `--dry-run` end-to-end with mocked sources

All tests use mocks and pass without external dependencies.

## Troubleshooting

### Workbook locked error

If you see "Workbook is open in Excel. Please close it and try again":
- Close the Excel file if it's open
- The application will exit with non-zero status so the scheduler surfaces the failure

### Ollama unavailable

If Ollama is not running:
- The application will fall back to using raw snippets instead of summaries
- This will be noted in the Run History `Notes` column
- Status will be `PARTIAL` if other parts succeed

### RSS feed failures

If an RSS feed fails:
- The application logs the error and continues with other feeds
- Status will be `PARTIAL` if any feeds fail but the run completes
- Failed sources are noted in Run History `Notes`

### Tavily API errors

If Tavily API fails:
- The application logs the error and continues with RSS feeds only
- Status will be `PARTIAL` if RSS succeeds
- Check your `TAVILY_API_KEY` in `.env`

## Dependencies

- `feedparser`: RSS feed parsing
- `requests`: HTTP requests (Tavily API, Ollama)
- `python-dotenv`: Environment variable loading
- `openpyxl`: Excel workbook read/write
- `tavily-python`: Tavily API client

See `requirements.txt` for exact versions.

## License

This is a personal project for local use. Modify and adapt as needed.
