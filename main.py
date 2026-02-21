"""
Read Markdown files from md/ folder, use LangChain with chain-of-thought
reasoning to extract dairy cattle time-budget data, and write results to Excel.

Two-step approach:
  Step 1 (CoT): The LLM reasons through the paper, quoting evidence for each field.
  Step 2 (Structured): A second call takes the reasoning and produces validated JSON.
"""

import os
import glob
from datetime import datetime
from typing import Optional
from dotenv import load_dotenv
from pydantic import BaseModel, Field
from langchain_openai import ChatOpenAI
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import StrOutputParser
from openpyxl import load_workbook

load_dotenv(override=True)

# --- Config ---
MD_DIR = os.path.join(os.path.dirname(__file__), "md")
LOG_DIR = os.path.join(os.path.dirname(__file__), "logs")
EXCEL_FILE = os.path.join(os.path.dirname(__file__), "results.xlsx")
API_KEY = os.getenv("OPENAI_API_KEY_OP")

BASE_URL = "https://openrouter.ai/api/v1"
#MODEL = "openai/gpt-5.2"
MODEL = "google/gemini-3-flash-preview"


# Excel columns in exact order
COLUMNS = [
    "Article",
    "Year",
    "Article number",
    "DOI",
    "Region",
    "Period (years)",
    "Season",
    "N° of animals",
    "Discriminant factor",
    "Breed original",
    "Categories (Discriminant factor)",
    "Stall",
    "Milking type (CMP/AMS)",
    "Milking frequency",
    "Daily Milk yield (Kg/d)",
    "Days in milking (DIM)",
    "Floor type (Slatted/Grooved)",
    "THI",
    "Feeding type",
    "Feeding frequency (N°/d)",
    "Body weight (BW)",
    "Dry Matter Intake (DMI)",
    "Age of animals (months)",
    "Parity",
    "Disease",
    "Lenght",
    "Observations, h*cow",
    "Dairy Cattle Eating time, %",
    "Dairy Cattle Ruminating time, %",
    "Dairy Cattle Lying time, %",
    "Eating Labelling",
    "Ruminating Labelling",
    "Lying Labelling",
]


# --- Pydantic schema for structured output ---
class PaperData(BaseModel):
    """Structured data extracted from a dairy cattle time-budget paper."""
    Article: str = Field(description="Study name (author + year), e.g. 'Alzahal et al., 2006'")
    Year: str = Field(description="Publication year")
    Article_number: str = Field(description="Internal identifier from filename, e.g. 'A1'")
    DOI: str = Field(description="Digital Object Identifier or 'ND'")
    Region: str = Field(description="Country/area UPPERCASE + country in parentheses, or 'ND'")
    Period_years: str = Field(description="Study duration in years or 'ND'")
    Season: str = Field(description="Season of experiment or 'ND'")
    N_animals: str = Field(description="Number of cattle or 'ND'")
    Discriminant_factor: str = Field(description="Main factor distinguishing groups or 'ND'")
    Breed_original: str = Field(description="Breed of cows or 'ND'")
    Categories_discriminant: str = Field(description="Categories of the discriminant factor or 'ND'")
    Stall: str = Field(description="'Free-stall' or 'Tie-stall' or 'ND'")
    Milking_type: str = Field(description="'CMP' or 'AMS' or 'ND'")
    Milking_frequency: str = Field(description="Milkings per day or 'ND'")
    Daily_Milk_yield: str = Field(description="Avg daily milk in kg/day or 'ND'")
    Days_in_milking: str = Field(description="DIM, may include ± SD, or 'ND'")
    Floor_type: str = Field(description="Floor type or 'ND'")
    THI: str = Field(description="Temperature Humidity Index or 'ND'")
    Feeding_type: str = Field(description="'TMR', 'Pasture', etc. or 'ND'")
    Feeding_frequency: str = Field(description="Feed distributions per day or 'ND'")
    Body_weight: str = Field(description="Avg body weight in kg or 'ND'")
    DMI: str = Field(description="Dry matter intake kg/day or 'ND'")
    Age_months: str = Field(description="Avg age in months or 'ND'")
    Parity: str = Field(description="Number of calvings or 'ND'")
    Disease: str = Field(description="'No' if none, otherwise specify")
    Lenght: str = Field(description="Experiment duration description or 'ND'")
    Observations_h_cow: str = Field(description="Hours of observation per cow or 'ND'")
    Eating_time_pct: str = Field(description="% of 24h spent eating (number) or 'ND'")
    Ruminating_time_pct: str = Field(description="% of 24h spent ruminating (number) or 'ND'")
    Lying_time_pct: str = Field(description="% of 24h spent lying (number) or 'ND'")
    Eating_Labelling: str = Field(description="'Explicit', 'Inferred', or 'Ambiguous'")
    Ruminating_Labelling: str = Field(description="'Explicit', 'Inferred', or 'Ambiguous'")
    Lying_Labelling: str = Field(description="'Explicit', 'Inferred', or 'Ambiguous'")

    def to_excel_dict(self) -> dict:
        """Map Pydantic fields back to Excel column names."""
        return {
            "Article": self.Article,
            "Year": self.Year,
            "Article number": self.Article_number,
            "DOI": self.DOI,
            "Region": self.Region,
            "Period (years)": self.Period_years,
            "Season": self.Season,
            "N° of animals": self.N_animals,
            "Discriminant factor": self.Discriminant_factor,
            "Breed original": self.Breed_original,
            "Categories (Discriminant factor)": self.Categories_discriminant,
            "Stall": self.Stall,
            "Milking type (CMP/AMS)": self.Milking_type,
            "Milking frequency": self.Milking_frequency,
            "Daily Milk yield (Kg/d)": self.Daily_Milk_yield,
            "Days in milking (DIM)": self.Days_in_milking,
            "Floor type (Slatted/Grooved)": self.Floor_type,
            "THI": self.THI,
            "Feeding type": self.Feeding_type,
            "Feeding frequency (N°/d)": self.Feeding_frequency,
            "Body weight (BW)": self.Body_weight,
            "Dry Matter Intake (DMI)": self.DMI,
            "Age of animals (months)": self.Age_months,
            "Parity": self.Parity,
            "Disease": self.Disease,
            "Lenght": self.Lenght,
            "Observations, h*cow": self.Observations_h_cow,
            "Dairy Cattle Eating time, %": self.Eating_time_pct,
            "Dairy Cattle Ruminating time, %": self.Ruminating_time_pct,
            "Dairy Cattle Lying time, %": self.Lying_time_pct,
            "Eating Labelling": self.Eating_Labelling,
            "Ruminating Labelling": self.Ruminating_Labelling,
            "Lying Labelling": self.Lying_Labelling,
        }


# --- LLM setup ---
def get_llm():
    return ChatOpenAI(
        model=MODEL,
        api_key=API_KEY,
        base_url=BASE_URL,
        temperature=0.1,
    )


# --- Step 1: Chain-of-Thought reasoning ---
COT_PROMPT = ChatPromptTemplate.from_messages([
    ("system", """\
You are an expert in dairy cattle science. You will analyze a scientific paper \
and reason step-by-step about each data field to extract.

For EACH field below, quote the relevant passage from the paper and explain \
your reasoning. If the data is not found, explain why you concluded "ND".

FIELDS TO REASON ABOUT:
1. Article (author + year)
2. Year (publication year)
3. Article number (from filename, e.g. "A1" from "A1.pdf")
4. DOI
5. Region — format: REGION (Country), e.g. "ONTARIO (Canada)", "CHAZY, NY (USA)"
6. Period (years) — study duration in years
7. Season
8. N° of animals — total number of animals IN THE STUDY (not per group)
9. Discriminant factor (main experimental factor)
10. Breed original
11. Categories (Discriminant factor) — list the experimental groups
12. Stall (Free-stall / Tie-stall)
13. Milking type (CMP = conventional milking parlor / AMS = automatic milking system)
14. Milking frequency
15. Daily Milk yield (Kg/d) — report the overall MEAN across all groups, as a single number
16. Days in milking (DIM) — may include ± SD
17. Floor type
18. THI
19. Feeding type (TMR / Pasture / etc.)
20. Feeding frequency (N°/d) — how many times feed is delivered per day
21. Body weight (BW)
22. Dry Matter Intake (DMI) — report the overall MEAN across all groups, as a single number
23. Age of animals (months)
24. Parity
25. Disease — if the paper does NOT mention any disease, write "No" (NOT "ND")
26. Lenght (experiment duration detail)
27. Observations, h*cow — hours of observation per cow (e.g. "24h")
28. Dairy Cattle Eating time, % — report the overall MEAN across groups as a single number. \
If in h or min, convert to % of 24h (1440 min)
29. Dairy Cattle Ruminating time, % — same rules as eating time
30. Dairy Cattle Lying time, % — same rules as eating time
31. Eating Labelling (Explicit if reported as %, Inferred if converted from h/min, Ambiguous if unclear)
32. Ruminating Labelling (same criteria)
33. Lying Labelling (same criteria)

CRITICAL RULES:
- Use decimal DOT (23.3 not 23,3)
- For NUMERIC fields with MULTIPLE experimental groups: always report the overall MEAN \
across all groups as a SINGLE number (not "X vs Y"). Compute the average if needed.
- Region format: always "REGION (Country)" — region/state first, country in parentheses
- Disease: "No" if no disease is mentioned in the paper
- For time budgets: if data is in hours/day or min/day, convert to % of 24h
- Quote the exact text passage that supports each value
- Be thorough: check tables, results, methods, and abstract

EXAMPLE — Here is a correctly filled row for reference (from Alzahal et al., 2006):
- Article: Alzahal et al., 2006
- Year: 2006
- Article number: A1
- DOI: https://doi.org/10.15232/S1080-7446(15)31064-0
- Region: ONTARIO (Canada)
- Period (years): ND
- Season: ND
- N° of animals: 12
- Discriminant factor: Feeding frequency
- Breed original: Holstein
- Categories (Discriminant factor): Feed x2/day; Feed x3/day
- Stall: Tie-stall
- Milking type (CMP/AMS): CMP
- Milking frequency: 2
- Daily Milk yield (Kg/d): 31
- Days in milking (DIM): 168 ± 19
- Floor type: Pasture mat
- THI: ND
- Feeding type: TMR
- Feeding frequency (N°/d): 2
- Body weight (BW): ND
- Dry Matter Intake (DMI): 20.3
- Age of animals (months): ND
- Parity: 1.9 ± 0.5
- Disease: No
- Lenght: 42 d (2 × 21-d periods; 13 d adaptation + 8 d data collection)
- Observations, h*cow: 24h
- Dairy Cattle Eating time, %: 23.65
- Dairy Cattle Ruminating time, %: 29.6
- Dairy Cattle Lying time, %: 47.65
- Eating Labelling: Explicit
- Ruminating Labelling: Explicit
- Lying Labelling: Explicit"""),
    ("human", "Filename: {filename}\n\n--- PAPER ---\n{paper}"),
])

# --- Step 2: Structured extraction from reasoning ---
EXTRACT_PROMPT = ChatPromptTemplate.from_messages([
    ("system", """\
You are a data extraction assistant. Given the chain-of-thought reasoning about \
a scientific paper, produce the final structured data.

CRITICAL RULES (must match the reasoning):
- Use "ND" for any field where the reasoning concluded the data is not available.
- Exception: For Disease field, use "No" if the reasoning says no disease was mentioned (NOT "ND").
- Use decimal DOT separator (23.3 not 23,3).
- For numeric fields with multiple groups: the reasoning should have computed the overall MEAN — use that single number.
- Region format: must be "REGION (Country)" with region/state first, country in parentheses.
- For time percentages, use the values calculated in the reasoning.
- For Labelling: "Explicit" if reported as %, "Inferred" if converted from h/min, "Ambiguous" if unclear.
- Article_number must be the filename without extension (e.g. "A1").
- All string fields. Numbers should be written as strings (e.g. "23.3", "2006").
- STRICTLY follow what the reasoning concluded — do not invent new values."""),
    ("human", "Filename: {filename}\n\n--- REASONING ---\n{reasoning}"),
])


VALIDATE_PROMPT = ChatPromptTemplate.from_messages([
    ("system", """\
You are a quality-control reviewer. You will receive:
1. The chain-of-thought REASONING an analyst wrote about a scientific paper
2. The final JSON DATA extracted from that reasoning

Your job: check each field in DATA against the REASONING.
For each field, report one of:
- OK — the value matches the reasoning
- MISMATCH — the value contradicts the reasoning (explain what the reasoning said vs what was extracted)
- MISSING_EVIDENCE — the reasoning found data but the extraction says "ND", or vice versa

Output format (one line per field):
FIELD_NAME: OK | MISMATCH (reasoning said X, extracted Y) | MISSING_EVIDENCE (detail)

At the end, add a summary line:
TOTAL: X/33 OK, Y mismatches, Z missing evidence"""),
    ("human", "--- REASONING ---\n{reasoning}\n\n--- EXTRACTED DATA ---\n{data_json}"),
])


def save_log(name_no_ext: str, reasoning: str, data: dict, validation: str):
    """Save reasoning, extracted data, and validation report to logs/."""
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, f"{name_no_ext}.md")

    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"# Extraction Log: {name_no_ext}\n")
        f.write(f"**Model:** {MODEL}\n")
        f.write(f"**Date:** {datetime.now().strftime('%Y-%m-%d %H:%M')}\n\n")

        f.write("---\n## Step 1: Chain-of-Thought Reasoning\n\n")
        f.write(reasoning)

        f.write("\n\n---\n## Step 2: Extracted Data\n\n")
        f.write("| Field | Value |\n|---|---|\n")
        for k, v in data.items():
            f.write(f"| {k} | {v} |\n")

        f.write("\n\n---\n## Step 3: Validation Report\n\n")
        f.write(validation)

    return log_path


def extract_paper_data(md_text: str, filename: str) -> dict:
    """Three-step extraction: CoT reasoning -> structured output -> validation."""
    name_no_ext = os.path.splitext(filename)[0]
    llm = get_llm()

    # Step 1: Chain-of-thought reasoning
    cot_chain = COT_PROMPT | llm | StrOutputParser()
    reasoning = cot_chain.invoke({
        "filename": filename,
        "paper": md_text[:60000],
    })
    print(f"  [CoT] {len(reasoning)} chars of reasoning")

    # Step 2: Structured extraction with Pydantic validation
    print("  Step 2: Structured extraction...")
    structured_llm = llm.with_structured_output(PaperData)
    extract_chain = EXTRACT_PROMPT | structured_llm
    result = extract_chain.invoke({
        "filename": filename,
        "reasoning": reasoning,
    })
    data = result.to_excel_dict()

    # # Step 3: Validate CoT vs extracted data (disabled — cost vs value)
    # print("  Step 3: Validating CoT vs JSON...")
    # validate_chain = VALIDATE_PROMPT | llm | StrOutputParser()
    # validation = validate_chain.invoke({
    #     "reasoning": reasoning,
    #     "data_json": json.dumps(data, indent=2, ensure_ascii=False),
    # })
    # mismatches = len(re.findall(r"MISMATCH", validation))
    # missing = len(re.findall(r"MISSING_EVIDENCE", validation))
    # if mismatches or missing:
    #     print(f"  [!] Validation: {mismatches} mismatches, {missing} missing evidence")
    # else:
    #     print(f"  [OK] Validation passed")

    # Save log (reasoning + data only)
    validation = ""
    log_path = save_log(name_no_ext, reasoning, data, validation)
    print(f"  [Log] {log_path}")

    return data


def write_to_excel(data: dict, row_num: int):
    """Write one row of data to the Excel file."""
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    for col_idx, col_name in enumerate(COLUMNS, start=1):
        value = data.get(col_name, "ND")
        if isinstance(value, (list, tuple)):
            value = "; ".join(str(v) for v in value)
        elif isinstance(value, dict):
            value = str(value)
        ws.cell(row=row_num, column=col_idx, value=value)

    wb.save(EXCEL_FILE)
    print(f"  -> Row {row_num} saved to Excel")


def main():
    if not API_KEY:
        print("ERROR: Set OPENAI_API_KEY_OP in the .env file")
        return

    md_files = sorted(glob.glob(os.path.join(MD_DIR, "*.md")))
    if not md_files:
        print(f"No Markdown files found in {MD_DIR}")
        return

    print(f"Found {len(md_files)} Markdown files to process\n")

    # Find the first empty row in Excel
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    start_row = ws.max_row + 1
    wb.close()

    for i, md_path in enumerate(md_files):
        filename = os.path.basename(md_path)
        name_no_ext = os.path.splitext(filename)[0]
        print(f"[{i+1}/{len(md_files)}] Processing: {filename}")

        with open(md_path, "r", encoding="utf-8") as f:
            md_text = f.read()

        if not md_text.strip():
            print(f"  X Empty file: {filename}, skipping.")
            continue

        print(f"  {len(md_text)} characters")

        # Three-step extraction: CoT + Structured + Validation
        print("  Step 1: Chain-of-thought reasoning...")
        try:
            data = extract_paper_data(md_text, f"{name_no_ext}.pdf")
        except Exception as e:
            print(f"  X Error: {e}")
            continue

        print("  Writing to Excel...")
        write_to_excel(data, start_row + i)

    print(f"\nDone! Results saved to {EXCEL_FILE}")


if __name__ == "__main__":
    main()
