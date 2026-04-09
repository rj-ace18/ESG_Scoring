***

# LLM-Powered Alternative Data Pipeline: ESG Risk Scoring


An automated Extract, Transform, Load (ETL) pipeline that processes unstructured, 70+ page corporate Environmental, Social, and Governance (ESG) reports and converts them into structured, quantitative risk signals using Large Language Models. 

This tool is designed to accelerate alternative data extraction for quantitative risk engineers. It parses complex corporate disclosures against a custom 2025 Environment Rubric and outputs a dynamic, fully auditable Excel scorecard designed for "human-in-the-loop" verification.

## 🏗️ Architecture
This pipeline follows a strict ETL design pattern to ensure data integrity, traceability, and enterprise security.

### 1. Extract: PyMuPDF (`fitz`)
* Parses heavy, unstructured corporate PDFs natively in C for maximum execution speed.
* Dynamically injects spatial text dividers (`--- PAGE {page_num} ---`) during extraction to preserve document structure, allowing the downstream model to bypass proximity bias and generate highly accurate source citations.

### 2. Transform: Claude 3.5 Sonnet & Regex Parsing
* Utilizes `claude-3-5-sonnet-20241022` to leverage an extended 8,192 output token limit, preventing JSON truncation on massive 6,000+ token payloads.
* Employs advanced Prompt Engineering with strict **negative constraints** (e.g., forcing a `0` score if quantitative absolute values are missing) to eliminate LLM hallucination and PR-speak bias.
* Implements a cascaded Regular Expression (Regex) extraction function to dynamically strip markdown code fences and safely parse the API's JSON payload, ensuring pipeline stability.

### 3. Load: `openpyxl` (Audit-Ready Format)
* Maps the multi-layered JSON dictionary into an intermediate lookup structure.
* Programmatically builds a formatted Excel scorecard utilizing standard financial modeling aesthetics.
* **Human-in-the-Loop Design:** Automatically generates adjacent "Justification" columns containing the verbatim AI quote and absolute PDF page number, allowing analysts to rapidly verify and audit the signal before incorporating it into downstream credit default risk models.
* Injects live Excel formulas (`=SUM()`) directly into the spreadsheet cells to preserve dynamic mathematical relationships.

## ⚙️ Tech Stack & Security
* **Language:** Python 3
* **LLM Integration:** Anthropic SDK
* **Security:** API keys are strictly managed via OS environment variables (`os.environ.get`) to prevent credential leakage.
* **Libraries:** `PyMuPDF` (Fitz), `json`, `re`, `openpyxl`

## 🚀 Usage

**1. Install Dependencies**
```bash
pip install anthropic pymupdf openpyxl
```

**2. Configure Environment Variable**
For security, this pipeline does not hardcode API keys. Export your Anthropic key to your terminal environment:
```bash
export ANTHROPIC_API_KEY="your_api_key_here"
```

**3. Run the Pipeline**
Execute the script via terminal, passing the target PDF as an argument.
```bash
python3 claude_main.py target_report.pdf
```
The script will prompt you for the specific reporting year to ensure historical implementation data is strictly filtered. Upon completion, an `ESG_Rubric_Scores_CLAUDE.xlsx` file will be generated in the working directory.

***
