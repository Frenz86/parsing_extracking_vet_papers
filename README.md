# Dairy Cattle Time-Budget Data Extraction

A pipeline for extracting structured data from scientific papers about dairy cattle time-budget behavior (eating, ruminating, and lying times). The system converts PDFs to Markdown, then uses chain-of-thought reasoning with LLMs to extract data into a standardized Excel format.

## Recommended Markdown Editor

For viewing and editing Markdown files (including this README and the generated `.md` files), we recommend **MarkText** - a free, open-source Markdown editor.

**Download MarkText:** https://marktext.app/

### Installation
- **Windows:** Download the `.exe` installer from the website
- **macOS:** Download the `.dmg` file
- **Linux:** Download the `.AppImage` or `.deb` package

MarkText provides:
- Live preview of Markdown formatting
- Syntax highlighting
- Table editing support
- Clean, distraction-free interface

---

## Overview

The project consists of two main scripts that process scientific papers in sequence:

```
PDF Files (pdf/) → Markdown (md/) → Structured Data (results.xlsx)
    ↓                    ↓                    ↓
pdf_to_md.py         main.py            Excel Output
```

## Architecture

### Step 1: PDF to Markdown Conversion (`pdf_to_md.py`)

Converts scientific PDF papers into clean Markdown format for easier parsing.

**Process:**
1. Reads all PDF files from the `pdf/` directory
2. Sends each PDF to Gemini 3 Flash Preview via OpenRouter API
3. Uses a system prompt to ensure faithful conversion preserving:
   - All text content (no summarization)
   - Tables as proper Markdown tables
   - Headings, bold, italic formatting
   - Footnotes and references
4. Saves the Markdown output to the `md/` directory
5. Skips already-converted files (checks if `.md` exists)

**Key Features:**
- Base64 encoding for PDF transmission
- Automatic cleanup of markdown code blocks in response
- Error handling with continuation on failure

### Step 2: Data Extraction (`main.py`)

Extracts 33 structured fields from each Markdown paper using LangChain with a two-step LLM approach.

**Two-Step Extraction Process:**

1. **Chain-of-Thought Reasoning (Step 1)**
   - The LLM reads the paper and reasons through each field
   - Quotes exact passages from the paper as evidence
   - Explains why values are "ND" (No Data) when not found
   - Outputs detailed reasoning for all 33 fields

2. **Structured Extraction (Step 2)**
   - Takes the reasoning output and produces validated JSON
   - Uses Pydantic models for type validation
   - Maps field names to Excel column headers
   - Ensures consistency with the reasoning step

3. **Validation (Step 3 - Optional/Disabled)**
   - Compares reasoning against extracted data
   - Reports mismatches and missing evidence
   - Currently disabled for cost optimization

**Extracted Fields (33 total):**

| Category | Fields |
|----------|--------|
| **Metadata** | Article, Year, Article number, DOI, Region |
| **Study Design** | Period (years), Season, Length, Observations h*cow |
| **Animals** | N° of animals, Discriminant factor, Breed original, Categories, Body weight, Age (months), Parity, Disease |
| **Housing** | Stall (Free-stall/Tie-stall), Floor type, Milking type (CMP/AMS), Milking frequency |
| **Production** | Daily Milk yield, Days in milking (DIM), Dry Matter Intake (DMI) |
| **Environment** | THI (Temperature Humidity Index) |
| **Feeding** | Feeding type, Feeding frequency |
| **Time Budget** | Eating time %, Ruminating time %, Lying time % |
| **Labelling** | Eating Labelling, Ruminating Labelling, Lying Labelling (Explicit/Inferred/Ambiguous) |

**Special Extraction Rules:**
- Numeric fields with multiple groups: report overall MEAN as single number
- Time data: convert hours/minutes to percentage of 24h
- Region format: "REGION (Country)" with region first
- Disease: "No" if not mentioned (not "ND")
- Decimal separator: use dot (23.3 not 23,3)

## Setup

### Prerequisites

```bash
pip install python-dotenv openai langchain-openai langchain-core openpyxl
```

### Configuration

Create a `.env` file in the project root:

```env
OPENAI_API_KEY_OP=your_openrouter_api_key_here
```

### Directory Structure

```
Repo/
├── .env                  # API keys
├── pdf_to_md.py         # Step 1: PDF conversion
├── main.py              # Step 2: Data extraction
├── results.xlsx         # Output Excel file
├── pdf/                 # Input: PDF files to process
├── md/                  # Intermediate: Markdown files
├── logs/                # Extraction logs with reasoning
└── _done/               # Processed files (optional)
```

## Usage

### Step 1: Convert PDFs to Markdown

```bash
python pdf_to_md.py
```

This will:
- Process all PDFs in `pdf/`
- Create corresponding `.md` files in `md/`
- Skip files that already exist

### Step 2: Extract Data to Excel

```bash
python main.py
```

This will:
- Read all Markdown files from `md/`
- Extract data using chain-of-thought reasoning
- Write results to `results.xlsx`
- Create detailed logs in `logs/`

### Log Files

Each processed paper generates a log file in `logs/` containing:
- Step 1: Full chain-of-thought reasoning
- Step 2: Extracted data table
- Step 3: Validation report (if enabled)

## LLM Models Used

This pipeline leverages state-of-the-art Large Language Models through the OpenRouter API:

### Gemini 3 Flash Preview (`google/gemini-3-flash-preview`)

- **Purpose:** Primary model for both PDF-to-Markdown conversion and data extraction
- **Provider:** Google
- **Why chosen:**
  - **Excellent document understanding** - Strong capabilities in processing scientific papers with complex layouts
  - **Fast and cost-effective** - Flash variant provides quick responses with good quality
  - **Long context window** - Can handle full-length academic papers without truncation
  - **Strong reasoning** - Capable of chain-of-thought extraction for structured data

### Model Capabilities Utilized

| Capability | Application |
|------------|-------------|
| **Vision** | Reading PDF content via base64 encoding (Step 1) |
| **Long Context** | Processing full academic papers in Markdown format (Step 2) |
| **Chain-of-Thought** | Step-by-step reasoning with evidence for each extracted field |
| **Structured Output** | Generating validated JSON matching Pydantic schemas |

### API Provider: OpenRouter

OpenRouter is used as the API gateway, providing:
- Unified access to multiple LLM providers
- Standardized API format (OpenAI-compatible)
- Easy model switching without code changes

## Configuration

### Model Selection

Both scripts use `google/gemini-3-flash-preview` via OpenRouter by default. To change:

**In `pdf_to_md.py` (line 18):**
```python
MODEL = "google/gemini-3-flash-preview"
```

**In `main.py` (line 31):**
```python
MODEL = "google/gemini-3-flash-preview"
```

### API Endpoint

Both scripts use OpenRouter as the API provider:
```python
BASE_URL = "https://openrouter.ai/api/v1"
```

## Excel Output

The `results.xlsx` file contains 33 columns matching the extracted fields. The script:
- Finds the first empty row and appends new data
- Preserves existing data
- Uses "ND" (No Data) for missing values

## Example Output

See `logs/A1.md` for a complete example of the extraction process including reasoning, extracted data, and validation.

## Notes

- The system handles scientific papers with varying formats and structures
- Chain-of-thought reasoning improves extraction accuracy by requiring evidence
- Pydantic validation ensures structured output consistency
- Time budget conversions handle hours, minutes, and percentage formats
